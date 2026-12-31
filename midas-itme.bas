Attribute VB_Name = "MIDAS_ITME"
Option Explicit
' ============================================================================
'  MIDAS_ITME - pushover of one pier of the 9'6 workbook (second phase, DD1), in
'  MIDAS Civil NX over the MAPI. Fiber hinges in a nonlinear static time history,
'  as the abutment push (TKDY 2020 5.4 / 5.5 / 5C).
' ----------------------------------------------------------------------------
'  Plan and owner decisions: docs/plans/pier-push-macro-plan.md. VBA port of the Python reference
'  tools/staging/pier_push (cut_pier.py, push_tables.py); its tables are the test oracle.
'
'  Steps (window field Islem):
'    1 the open, solved DD1 bridge model of MIDAS_KOPRU: every table the cut needs is kept as one file in the pier folder
'      (ITME\P<n> beside the workbook), and mesnet.csv: dead load of the deck on every bearing node, kN down, from the
'      stiffness and movement of the bearing links (DC, DW x 1, LL_KUTLE x 0.2, EV x 1)
'    2 push model in a new file: the pier is the piece that stays connected without the bearing links; own axes (X along the
'      bridge, Y along the cap, origin at the cap centre). Column hinge = one fiber element of length Lp (Eq. 5.3) at the base;
'      several columns: two models, X (base) and Y (base and top, Lp with the half height). Piles on their springs with the
'      hinges of the kinematic run, or fixed base. Analysis, mode shapes kept in modlar_<model>.json (a PUT clears results)
'    3 push: nodal mass x governing mode shape, displacement control at the column top, ITME-G (dead load) then ITME-X / ITME-Y;
'      largest push = factor x target, target = 1_RAPOR O87 / R87, on a step of its own
'      Results are read right after each analysis, while the model is open (Civil NX deletes the result files of a model when
'      another one is opened): displacements from the .krnl files, forces of the hinge and pile head elements (kuvvet_*.csv),
'      push curve and hinge rotations into itme_<model>.csv
'    4 results again: reads the open push model once more (step 3 stopped while reading), else names the files step 3 kept
'  Steps 3 and 4 then fill 1_RAPOR (cells: tools/staging/pier_push/PAGES_9_6.md): capacity tables from the moment-curvature of the
'  push hinge (TKDY EK 5B), rotations at the target, forces at the mechanism or the last step, uij, push curves
'
'  Files read: KOLON_DONATI.csv (N-M window: bar centres), mafsal_<group>_P<n>.json (kinematic step 2: hinge zones of the piles
'  with their FIMP / FIBR records), concrete and steel values from M_DORTGEN (box, oval) / M_DAIRESEL (round).
'
'  Scripted entries (tests; no question box):
'    MIDAS_ITME_PAYLOAD(outDir, snapDir, pier, fixedBase, targetX, targetY, valueFile)  tables of step 2 (and of step 3 where
'                                          snapDir holds modlar_<model>.json), one JSON per table and model. mm; no Civil NX
'    MIDAS_ITME_RUN(reportFile, apiKey, step, fixedBase, dirs, nstep, factor, valueFile)   live steps 1-4
'    MIDAS_ITME_OKU(reportFile, snapDir, resBase, pier, fixedBase, targetX, targetY, valueFile)   step 4 from kept files, no Civil NX
'    MIDAS_ITME_SAYFA(reportFile, dir, pier, valueFile)   pages again from the itme_*.csv and KOLON_DONATI.csv of dir, no Civil NX
'
'  Needs MIDAS_CORE (key, HTTP, JSON, files) and PANEL (UiLog, UiProgress, UiIdx).
' ============================================================================

Private Const SCRIPT_ID As String = "midas-itme"
Private Const SCRIPT_VERSION As String = "2026-12-31b"
Private Const SCRIPT_CHANGELOG As String = "Oval and solid rectangular columns (OVAL, DIKDORTGEN), fiber cell = 1/20 of the smaller column side, page with the fiber section, push curve up to the largest shear, stiffness factors per element of the bridge model (step 1 must be run again for a pier read before), shear sheet of 9'6 under either name. Before: 2026-12-28b a model folder or file name with Turkish letters works (steps 2 to 4). 2026-12-28a steps 3 and 4 fill the pages of 9'6 (1_RAPOR): limits from the moment-curvature of the push hinge (EK 5B), rotations at the target, forces at the mechanism, ductility, push curves"
Private Const SCRIPT_NEEDS As String = "midas-core"
Private Const MSG_TITLE As String = "MIDAS_ITME"
'@TOOL 73|MIDAS modelleri|Orta ayak itme analizi|MIDAS_ITME_AC||Se\u00E7ili aya\u011F\u0131n itme analizi: 1 k\u00F6pr\u00FC modelini oku, 2 itme modelini kur ve modlar\u0131 bul, 3 it, 4 sonu\u00E7lar\u0131 oku.|islem~\u0130\u015Flem~c~1 K\u00F6pr\u00FC modelini oku/2 \u0130tme modelini kur + modlar/3 \u0130t/4 Sonu\u00E7lar\u0131 oku;temel~Temel (2)~c~Kaz\u0131klar + yaylar/Sabit;yon~\u0130tme y\u00F6n\u00FC (3)~c~X ve Y/X/Y~islem=3;adim~Ad\u0131m say\u0131s\u0131 (3)~n~40~islem=3;kat~En \u00E7ok itme (3), hedefin kat\u0131~n~4~islem=3

Private Const G0 As Double = 9.806
Private Const M_PI As Double = 3.14159265358979
Private Const ESTEEL As Double = 200000000#
Private Const NEWNO As Long = 900000            ' numbers of new nodes and elements
Private Const HSEC As Long = 500                ' added to a section number: the same section for the fiber elements, no stiffness factor
Private Const CHUNK As Long = 300
Private Const BR_ID As String = "midas-bridge-build"
Private Const SNAP_T As String = "UNIT,STYP,MATL,SECT,THIK,CO_S,CO_T,NODE,ELEM,GRUP,BNGR,CONS,NSPR,SKEW,RIGD,SECF,ESSF,ELNK,STLD,PRES,LTOM"
Private Const SNAP_OPT As String = ",THIK,CO_S,CO_T,CONS,NSPR,SKEW,RIGD,SECF,ESSF,PRES,LTOM,"       ' a model may have none of these
Private Const ORDER_M As String = "STYP,MATL,SECT,THIK,CO_S,CO_T,NODE,ELEM,GRUP,BNGR,CONS,NSPR,RIGD,SECF,ESSF,STLD,BODF,CNLD,PRES,NMAS,EIGV,FIMP,FIBR,IEHP,IEHG"
Private Const ORDER_P As String = "THGC-M1,CNLD,THFC,THIS-M1,THSL"
Private Const DECK_CASES As String = "DC,DW_1,DW_2,LL_KUTLE,EV"        ' earthquake combination of the bridge model
Private Const DECK_FACT As String = "1,1,1,0.2,1"
Private Const KUV_HEAD As String = "elem;part;step;N;Vy;Vz;T;My;Mz"
Private Const RES_HEAD As String = "dir;step;u_mm;item;N;V;M_I;M_J;rot_mrad;curv"

' ---- run ----
Private askUser As Boolean, warnText As String, stage As String, progStep As Long, progTotal As Long
Private m_pier As Long, m_fixed As Boolean, m_dir As String, m_val As String, m_nstep As Long, m_fac As Long, m_tx As Double, m_ty As Double, m_dirs As String
' ---- bridge model ----
Private m_bt As Object                          ' table -> Dictionary(number -> record text)
Private m_ix As Object, m_bx() As Double, m_by() As Double, m_bz() As Double, m_up() As Long
Private m_en As Object                          ' element -> nodes
Private m_grp As String                         ' text of GRUP
' ---- pier in its own axes ----
Private m_root As Long, m_el As Object, m_pt As Object, m_deg As Double, m_kol As Object, m_cap As Object, m_pil As Object, m_foot As Object
Private m_nc As Long, m_cx() As Double, m_cy() As Double, m_ch() As Double, m_cs() As Long, m_cm() As Long, m_cz() As Variant, m_cn() As Variant, m_cf() As String
' ---- section values and bars ----
Private s_fco As Double, s_ec As Double, s_fcc As Double, s_ecc As Double, s_ecu As Double, s_fy As Double, s_fu As Double, s_cov As Double, s_db As Double
Private m_nb As Long, m_bary() As Double, m_barz() As Double, m_barag As Double, m_barfck As Double
Private m_zn As Long, m_za() As Double, m_zb() As Double, m_zf() As String, m_pfimp As Object, m_pfibr As Object, m_hzf As String
' ---- limits of the column hinge ----
Private m_sec As String, q_ok As Boolean, q_n As Long, q_x() As Double, q_a() As Double, q_m() As Long, q_bp As Double, q_bn As Double, q_c As Double, q_r1 As Double, q_r2 As Double
Private l_n(1 To 14) As Double, l_fy(0 To 1, 1 To 14) As Double, l_fu(0 To 1, 1 To 14) As Double        ' axial force (compression +), effective yield and largest curvature 1/m
' ---- model of one direction ----
Private m_n As Object, m_e As Object, m_t As Object
Private m_hn As Long, m_he() As Long, m_hc() As Long, m_hw() As String, m_hl() As Double
Private m_seat As Object, m_top() As Long, m_mast As Long, m_deck As Double, m_hz As Object, m_head As Object, m_first As Object, m_ps As Long
Private m_info As String, m_hasEssf As Boolean

' ============================================================================
'  entries
' ============================================================================
Public Sub MIDAS_ITME_AC()
    Dim stp As Long, rep As String
    On Error GoTo Fail
    askUser = True
    stp = UiIdx("islem", 1): If stp < 1 Or stp > 4 Then stp = 1
    m_fixed = (UiIdx("temel", 1) = 2)
    m_dirs = Choose(IIf(UiIdx("yon", 1) < 1 Or UiIdx("yon", 1) > 3, 1, UiIdx("yon", 1)), "XY", "X", "Y")
    m_nstep = CLng(UiNum("adim", 40)): m_fac = CLng(UiNum("kat", 4)): m_val = ""
    rep = RunStep(stp)
    UiLog rep
    If InStr(1, rep, "FAIL", vbBinaryCompare) > 0 Or InStr(1, rep, "STOPPED", vbBinaryCompare) > 0 Then UiMsg rep, vbExclamation, MSG_TITLE
    Application.StatusBar = False
    Exit Sub
Fail:
    Application.StatusBar = False
    UiMsg "Stopped: " & Err.Description & " (" & stage & ")", vbCritical, MSG_TITLE
End Sub

Public Sub MIDAS_ITME_RUN(ByVal reportFile As String, ByVal apiKey As String, ByVal stp As Long, Optional ByVal fixedBase As Boolean = False, _
                          Optional ByVal dirs As String = "XY", Optional ByVal nstep As Long = 40, Optional ByVal factor As Long = 4, Optional ByVal valueFile As String = "")
    Dim em As String
    On Error GoTo Fail
    askUser = False: If apiKey <> "" Then McSetKey apiKey
    m_fixed = fixedBase: m_dirs = dirs: m_nstep = nstep: m_fac = factor: m_val = valueFile
    WriteText reportFile, RunStep(stp)
    Exit Sub
Fail:
    em = "FAIL: " & Err.Number & ": " & Err.Description & " (step: " & stage & ")"
    On Error Resume Next
    WriteText reportFile, em & vbCrLf & warnText
End Sub

Public Sub MIDAS_ITME_PAYLOAD(ByVal outDir As String, ByVal snapDir As String, ByVal pier As Long, Optional ByVal fixedBase As Boolean = False, _
                              Optional ByVal targetX As Double = 0, Optional ByVal targetY As Double = 0, Optional ByVal valueFile As String = "")
    Dim d As Variant, t As String, em As String, t0 As Single
    On Error GoTo Fail
    askUser = False: warnText = "": t0 = Timer
    m_pier = pier: m_fixed = fixedBase: m_dirs = "XY": m_nstep = 40: m_fac = 4: m_tx = targetX / 1000: m_ty = targetY / 1000: m_val = valueFile
    MakeDirs outDir
    Prepare snapDir
    WriteText outDir & "\kesit.csv", ValueText()
    For Each d In ModelDirs()
        BuildModel CStr(d), snapDir
        WriteTables outDir & "\" & d, ORDER_M
        t = t & ModelText() & vbCrLf
        If HasFile(snapDir & "\modlar_" & d & ".json") And (m_tx > 0 Or m_ty > 0) Then
            PushTables ReadUtf8(snapDir & "\modlar_" & d & ".json")
            WriteTables outDir & "\" & d & "\push", ORDER_P
            t = t & m_info
        End If
    Next d
    WriteText outDir & "\ozet.txt", t & warnText & "Time " & Format$(Timer - t0, "0.0") & " s" & vbCrLf
    Exit Sub
Fail:
    em = Err.Number & ": " & Err.Description & " (step: " & stage & ")"
    On Error Resume Next
    MakeDir outDir
    WriteText outDir & "\ERROR.txt", em
End Sub

' step 4 from kept files: resBase = path of the .mcb without its ending (several columns: without _X / _Y)
Public Sub MIDAS_ITME_OKU(ByVal reportFile As String, ByVal snapDir As String, ByVal resBase As String, ByVal pier As Long, Optional ByVal fixedBase As Boolean = False, _
                          Optional ByVal targetX As Double = 0, Optional ByVal targetY As Double = 0, Optional ByVal valueFile As String = "")
    Dim d As Variant, t As String, em As String, b As String
    On Error GoTo Fail
    askUser = False: warnText = ""
    m_pier = pier: m_fixed = fixedBase: m_dirs = "XY": m_nstep = 40: m_fac = 4: m_tx = targetX / 1000: m_ty = targetY / 1000: m_val = valueFile
    Prepare snapDir
    For Each d In ModelDirs()
        BuildModel CStr(d), snapDir
        b = NoMcb(resBase) & IIf(d = "XY", "", "_" & d)
        t = t & ModelText() & vbCrLf & ReadResults(snapDir, b, False, 0)
    Next d
    WriteText reportFile, t & IIf(warnText = "", "", "Warnings:" & vbCrLf & warnText) & "OK"
    Exit Sub
Fail:
    em = "FAIL: " & Err.Number & ": " & Err.Description & " (step: " & stage & ")"
    On Error Resume Next
    WriteText reportFile, t & em & vbCrLf & warnText
End Sub

' pages again from kept result files: dir holds itme_*.csv and KOLON_DONATI.csv; section, targets and pier from the sheet
Public Sub MIDAS_ITME_SAYFA(ByVal reportFile As String, ByVal dirName As String, ByVal pier As Long, Optional ByVal valueFile As String = "")
    Dim em As String, t As String
    On Error GoTo Fail
    askUser = False: warnText = "": m_pier = pier: m_val = valueFile
    m_sec = SheetSection(): q_ok = False
    ReadBars dirName
    ReadValues
    t = WritePages(dirName)
    WriteText reportFile, t & IIf(warnText = "", "", "Warnings:" & vbCrLf & warnText) & "OK"
    Exit Sub
Fail:
    em = "FAIL: " & Err.Number & ": " & Err.Description & " (step: " & stage & ")"
    On Error Resume Next
    WriteText reportFile, em & vbCrLf & warnText
End Sub

Private Function RunStep(ByVal stp As Long) As String
    Dim t As String
    warnText = "": stage = "RunStep"
    t = UCase$(CellTxt(NmRange(ThisWorkbook, "OA_SECIM").Cells(1, 1).Value))
    m_pier = CLng(Val(Mid$(t, 2)))
    If Left$(t, 1) <> "P" Or m_pier < 1 Then Err.Raise vbObjectError + 50, , "INPUT: the pier of OA_SECIM is '" & t & "', P<n> expected."
    Select Case stp
        Case 1: RunStep = StepBridge()
        Case 2: RunStep = StepModel()
        Case 3: RunStep = StepPush()
        Case 4: RunStep = StepResults()
    End Select
    If warnText <> "" Then RunStep = RunStep & vbCrLf & "Warnings:" & vbCrLf & warnText
End Function

Private Function PierDir() As String
    PierDir = ThisWorkbook.Path & "\ITME\P" & m_pier
End Function

' ============================================================================
'  step 1: tables of the bridge model, dead load on the bearings
' ============================================================================
Private Function StepBridge() As String
    Dim pj As String, nm As String, cm As String, resp As String, t As Variant, p As String, tot As Double, n As Long
    stage = "StepBridge"
    If Not GetKey() Then Err.Raise vbObjectError + 60, , "Cancelled: no MAPI key."
    McCloseHttp
    ProgReset 26
    Prog "PJCF"
    If Not Api("GET", "db/PJCF", "", pj) Then Err.Raise vbObjectError + 31, , "Civil NX does not answer (db/PJCF). " & Left$(pj, 200)
    nm = JsonStr(pj, "FILE_NAME"): cm = JsonStr(pj, "COMMENT")
    If nm = "" Then Err.Raise vbObjectError + 31, , "No model is open in Civil NX."
    If InStr(1, cm, BR_ID, vbTextCompare) = 0 Then Err.Raise vbObjectError + 31, , "The open model " & nm & " is not a bridge model of MIDAS_KOPRU."
    If InStr(1, cm, "DD1", vbTextCompare) = 0 Then Warn "The project comment of " & nm & " does not say DD1: " & Left$(cm, 160)
    If askUser Then
        If UiMsg(U("A\u00E7\u0131k model: ") & nm & vbCrLf & "P" & m_pier & U(" i\u00E7in okunsun mu?"), vbYesNo + vbQuestion, MSG_TITLE) <> vbYes Then StepBridge = "STOPPED: cancelled.": Exit Function
    End If
    p = PierDir(): MakeDirs p
    DropFile p & "\mesnet.csv"                  ' loads of an older model must not stay beside the new tables
    WriteUtf8NoBom p & "\PJCF.json", pj
    For Each t In Split(SNAP_T, ",")
        Prog CStr(t)
        If Not Api("GET", "db/" & t, "", resp) Then
            If InStr(1, SNAP_OPT, "," & t & ",", vbBinaryCompare) = 0 Then Err.Raise vbObjectError + 31, , "db/" & t & " could not be read. " & Left$(resp, 200)
            resp = "{""" & t & """:{}}"
        End If
        WriteUtf8NoBom p & "\" & t & ".json", Compact(resp)        ' the indents of the answer would cost time in every later step
    Next t
    Prog "pier"
    ReadBridge p
    FindPier
    PierAxes
    tot = BearingLoads(p, nm, n)
    StepBridge = "Bridge model " & nm & " read into " & p & ":" & vbCrLf & "P" & m_pier & ": " & m_nc & " column(s), turned by " & Format$(m_deg, "0.0000") & " degrees, " & n & _
        " bearings, dead load of the deck " & Format$(tot, "0") & " kN." & vbCrLf & "OK"
End Function

' dead load on every bearing node of the pier, kN down = axial stiffness of the vertical bearing link x (movement of the pier end less that of
' the deck end). The elastic link table of the manual (ELASTICLINK) has never answered in this project (notes 2026-11-30)
Private Function BearingLoads(ByVal p As String, ByVal nm As String, ByRef n As Long) As Double
    Dim k As Variant, a As Variant, cs As Variant, fc As Variant, i As Long, j As Long, ks As Object, w As Object, lk As Object, dz As Object, resp As String, v As Variant, r As Long, nr As Long, s As String, x As Double, y As Variant, stl As String, q As Variant, g As Variant
    stage = "BearingLoads"
    Set w = CreateObject("Scripting.Dictionary"): Set lk = CreateObject("Scripting.Dictionary"): Set ks = CreateObject("Scripting.Dictionary")
    For Each k In m_bt("ELNK").Keys
        a = NodesOf(m_bt("ELNK")(k))
        For i = 0 To 1
            If RootOf(m_ix(a(i))) = m_root Then
                j = 1 - i
                If Abs(m_bx(m_ix(a(0))) - m_bx(m_ix(a(1)))) > 0.001 Or Abs(m_by(m_ix(a(0))) - m_by(m_ix(a(1)))) > 0.001 Then Err.Raise vbObjectError + 52, , "Bearing link " & k & " is not vertical: its axial force is not the bearing force."
                If m_bz(m_ix(a(j))) <= m_bz(m_ix(a(i))) Then Err.Raise vbObjectError + 52, , "Bearing link " & k & ": the deck end is not above the pier end."
                q = ListOf(m_bt("ELNK")(k), "SDR"): g = ListOf(m_bt("ELNK")(k), "R_S")
                If Val(q(0)) <= 0 Or g(0) <> "false" Then Err.Raise vbObjectError + 52, , "Bearing link " & k & " has no axial stiffness to work out its force from."
                lk(k) = Array(a(i), a(j), Val(q(0))): w(a(i)) = 0#: ks(a(i)) = 1: ks(a(j)) = 1
                Exit For
            End If
        Next i
    Next k
    If lk.Count = 0 Then Err.Raise vbObjectError + 52, , "P" & m_pier & " has no bearing links in this model."
    n = lk.Count
    cs = Split(DECK_CASES, ","): fc = Split(DECK_FACT, ",")
    For Each y In m_bt("STLD").Items: stl = stl & "|" & JsonStr(CStr(y), "NAME") & "|": Next y
    For Each y In m_bt("LTOM").Items        ' the mass factors of the model, against the ones used here
        For i = 0 To UBound(cs)
            j = InStr(1, y, """LCNAME"":""" & cs(i) & """,""FACTOR"":", vbBinaryCompare)
            If j > 0 Then If Abs(NumAfter(CStr(y), j, """FACTOR"":") - Val(fc(i))) > 0.0001 Then Err.Raise vbObjectError + 52, , "The bridge model takes " & cs(i) & " x " & JN(NumAfter(CStr(y), j, """FACTOR"":")) & " as mass, the push x " & fc(i) & "."
        Next i
    Next y
    For i = 0 To UBound(cs)
        If InStr(1, stl, "|" & cs(i) & "|", vbBinaryCompare) > 0 Then
            Prog "bearings " & cs(i)
            If Not PostTable("{""Argument"":{""TABLE_NAME"":""T"",""TABLE_TYPE"":""DISPLACEMENTG"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""},""STYLES"":{""FORMAT"":""Scientific"",""PLACE"":12},""COMPONENTS"":[""Node"",""Load"",""DZ""],""NODE_ELEMS"":{""KEYS"":[" & _
                JoinKeys(ks) & "]},""LOAD_CASE_NAMES"":[" & QS(cs(i) & "(ST)") & "]}}", resp) Then Err.Raise vbObjectError + 45, , "Movements of the bearings, " & cs(i) & ": " & Left$(resp, 300)
            v = TableData(Compact(resp), Array("Node", "DZ"), nr)
            Set dz = CreateObject("Scripting.Dictionary")
            For r = 1 To nr
                If IsNumeric(v(r, 0)) Then dz(CLng(Val(v(r, 0)))) = Val(v(r, 1))
            Next r
            For Each k In lk.Keys
                a = lk(k)
                If Not dz.Exists(a(0)) Or Not dz.Exists(a(1)) Then Err.Raise vbObjectError + 45, , cs(i) & ": no movement of bearing link " & k & " (is the model solved?)."
                w(a(0)) = w(a(0)) + Val(fc(i)) * a(2) * (dz(a(0)) - dz(a(1)))
            Next k
        ElseIf i = 0 Then
            Err.Raise vbObjectError + 45, , "The model has no load case DC."
        End If
    Next i
    s = "# itme_mesnet=1; model=" & nm & "; pier=P" & m_pier & "; date=" & Format$(Now, "yyyy-mm-dd hh:nn:ss") & "; module=" & SCRIPT_ID & " " & SCRIPT_VERSION & vbLf & "node;kN" & vbLf
    For Each k In w.Keys
        x = w(k): BearingLoads = BearingLoads + x
        If x <= 0 Then Err.Raise vbObjectError + 52, , "The bearing at node " & k & " is not pressed by the dead load (" & JN(Round(x, 1)) & " kN)."
        s = s & k & ";" & JN(x) & vbLf
    Next k
    WriteUtf8NoBom p & "\mesnet.csv", s
End Function

' ============================================================================
'  steps 2 and 3: model, modes, push
' ============================================================================
Private Function ModelFile(ByVal d As String) As String
    Dim pj As String
    pj = ReadUtf8(PierDir() & "\PJCF.json")
    ModelFile = JsonStr(pj, "DIR")
    If ModelFile = "" Then ModelFile = PierDir()
    If Right$(ModelFile, 1) = "\" Then ModelFile = Left$(ModelFile, Len(ModelFile) - 1)
    ModelFile = ModelFile & "\" & JsonStr(pj, "FILE_NAME") & "_ITME_P" & m_pier & IIf(m_fixed, "_SABIT", "") & IIf(d = "XY", "", "_" & d) & ".mcb"
End Function

' inputs of the model, kept beside the mode shapes: steps 3 and 4 work only on the model that was built from the same ones
Private Function BuildKey(ByVal d As String) As String
    Dim k As Variant
    BuildKey = "model=" & d & "; fixed=" & m_fixed & "; nodes=" & m_n.Count & "; elements=" & m_e.Count & "; deck=" & JN(Round(m_deck, 2)) & "; bars=" & m_nb & "; factors=" & Replace(Replace(m_cf(1), ";", ","), "|", ",") & "; values=" & Replace(Replace(ValueText(), vbLf, "|"), ";", ",") & "; hinges="
    For k = 1 To m_hn: BuildKey = BuildKey & m_he(k) & "/" & JN(m_hl(k)) & ",": Next k
    BuildKey = BuildKey & m_hz.Count & " in piles (" & m_hzf & ")"
End Function

Private Function StepModel() As String
    Dim d As Variant, pj As String, nm As String, resp As String, lst As String, old As String, f As String, msg As String, n As Long, p As String, t0 As Single, bad As String, x As Variant
    stage = "StepModel": p = PierDir()
    Prepare p
    For Each d In ModelDirs()                   ' a wrong input stops here, before the open model is closed
        BuildModel CStr(d), p
        n = n + TableChunks(ORDER_M): f = ModelFile(CStr(d)): lst = lst & f & vbCrLf
        If HasFile(f) Then old = old & f & vbCrLf
    Next d
    stage = "StepModel"
    If Not GetKey() Then Err.Raise vbObjectError + 60, , "Cancelled: no MAPI key."
    McCloseHttp
    If Not Api("GET", "db/PJCF", "", pj) Then Err.Raise vbObjectError + 31, , "Civil NX does not answer (db/PJCF). " & Left$(pj, 200)
    nm = JsonStr(pj, "FILE_NAME")
    If Not askUser And old <> "" Then Err.Raise vbObjectError + 32, , "The file exists: " & old
    If askUser Then
        If UiMsg(U("A\u00E7\u0131k model (") & nm & U(") kapat\u0131lacak, kaydedilmemi\u015F de\u011Fi\u015Fiklikler ve ANAL\u0130Z SONU\u00C7LARI kaybolur (Civil NX siler).") & vbCrLf & U("\u0130tme modeli yeni dosyada kurulup \u00E7\u00F6z\u00FClecek:") & vbCrLf & lst & U("Devam edilsin mi?"), vbYesNo + vbExclamation, MSG_TITLE) <> vbYes Then StepModel = "STOPPED: cancelled.": Exit Function
        If old <> "" Then
            If UiMsg(U("Dosya var, \u00FCzerine yaz\u0131ls\u0131n m\u0131?") & vbCrLf & old, vbYesNo + vbQuestion, MSG_TITLE) <> vbYes Then StepModel = "STOPPED: cancelled.": Exit Function
        End If
    End If
    ProgReset n + 5 * (UBound(ModelDirs()) + 1)
    For Each d In ModelDirs()
        BuildModel CStr(d), p
        stage = "StepModel " & d
        For Each x In Array("modlar_" & d & ".json", "kurulum_" & d & ".txt", "itme_" & d & ".txt", "itme_" & d & ".csv", "kuvvet_" & d & "_ITME-G.csv", "kuvvet_" & d & "_ITME-X.csv", "kuvvet_" & d & "_ITME-Y.csv")
            DropFile p & "\" & x
        Next x
        Prog "new model " & d
        NewModel ModelFile(CStr(d))
        If Not Api("PUT", "db/UNIT", "{""Assign"":{""1"":{""FORCE"":""KN"",""DIST"":""M"",""HEAT"":""J"",""TEMPER"":""C""}}}", resp) Then Err.Raise vbObjectError + 39, , "db/UNIT: " & Left$(resp, 200)
        t0 = Timer
        SendTables ORDER_M
        msg = msg & ModelText() & vbCrLf & "  " & ModelFile(CStr(d)) & ", sent in " & Format$(Timer - t0, "0") & " s." & vbCrLf
        Prog "read back " & d
        bad = ReadBack(ORDER_M)
        msg = msg & "  " & bad
        If InStr(1, bad, "FAIL", vbBinaryCompare) > 0 Then StepModel = msg: Exit Function
        Prog "analysis " & d
        msg = msg & "  Analysis " & Format$(Analyse(), "0") & " s." & vbCrLf
        Prog "mode shapes " & d
        If Not PostTable("{""Argument"":{""TABLE_NAME"":""m"",""TABLE_TYPE"":""EIGENVALUEMODE"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""},""STYLES"":{""FORMAT"":""Scientific"",""PLACE"":6},""NODE_ELEMS"":{""KEYS"":[" & JoinKeys(m_n) & "]}}}", resp) Then Err.Raise vbObjectError + 45, , "Mode shapes: " & Left$(resp, 300)
        WriteUtf8NoBom p & "\modlar_" & d & ".json", resp
        WriteUtf8NoBom p & "\kurulum_" & d & ".txt", BuildKey(CStr(d))
    Next d
    StepModel = msg & "OK"
End Function

Private Sub SameInputs(ByVal d As String)
    Dim f As String
    f = PierDir() & "\kurulum_" & d & ".txt"
    If Not HasFile(f) Then Err.Raise vbObjectError + 38, , "Model " & d & " of P" & m_pier & " is not built: run step 2."
    If ReadUtf8(f) <> BuildKey(d) Then Err.Raise vbObjectError + 38, , "The inputs of model " & d & " changed since step 2: run step 2 again."
End Sub

' new empty model saved as f; the open model is closed. Civil NX must name the new file and hold no nodes before anything is written,
' else the tables would go into the model that is still open
Private Sub NewModel(ByVal f As String)
    Dim resp As String, nm As String
    If Not Api("POST", "doc/NEW", "{""Argument"":{}}", resp) Then Err.Raise vbObjectError + 32, , "doc/NEW: " & Left$(resp, 200)
    If Not Api("POST", "doc/SAVEAS", "{""Argument"":" & QS(f) & "}", resp) Then Err.Raise vbObjectError + 32, , "doc/SAVEAS " & f & ": " & Left$(resp, 200)
    If Not Api("GET", "db/PJCF", "", resp) Then Err.Raise vbObjectError + 32, , "db/PJCF: " & Left$(resp, 200)
    nm = Mid$(f, InStrRev(f, "\") + 1): nm = Left$(nm, Len(nm) - 4)
    If StrComp(JsonStr(resp, "FILE_NAME"), nm, vbTextCompare) <> 0 Then Err.Raise vbObjectError + 32, , "Civil NX does not show the new file " & nm & " as the open model. Nothing was written."
    If Not Api("GET", "db/NODE", "", resp) Then Err.Raise vbObjectError + 32, , "db/NODE of the new file could not be read: " & Left$(resp, 200) & ". Nothing was written."
    If RecsOf(resp).Count > 0 Then Err.Raise vbObjectError + 32, , "The new file " & nm & " is not empty. Nothing was written."
End Sub

' the model of step 2 is open, or is opened; it must be the one built from today's inputs
Private Sub NeedModel(ByVal d As String)
    Dim pj As String, resp As String, f As String, nm As String
    f = ModelFile(d)
    SameInputs d
    If Not Api("GET", "db/PJCF", "", pj) Then Err.Raise vbObjectError + 31, , "Civil NX does not answer (db/PJCF). " & Left$(pj, 200)
    nm = Mid$(f, InStrRev(f, "\") + 1): nm = Left$(nm, Len(nm) - 4)
    If JsonStr(pj, "FILE_NAME") = nm Then Exit Sub
    If askUser Then
        If UiMsg(U("A\u00E7\u0131k model (") & JsonStr(pj, "FILE_NAME") & U(") kapat\u0131l\u0131p itme modeli a\u00E7\u0131lacak, kaydedilmemi\u015F de\u011Fi\u015Fiklikler ve analiz sonu\u00E7lar\u0131 kaybolur:") & vbCrLf & f & vbCrLf & U("Devam edilsin mi?"), vbYesNo + vbExclamation, MSG_TITLE) <> vbYes Then Err.Raise vbObjectError + 60, , "cancelled."
    End If
    If Not Api("POST", "doc/OPEN", "{""Argument"":" & QS(f) & "}", resp) Then Err.Raise vbObjectError + 32, , "doc/OPEN: " & Left$(resp, 200)
    If Not Api("GET", "db/PJCF", "", pj) Then pj = ""
    If JsonStr(pj, "FILE_NAME") <> nm Then Err.Raise vbObjectError + 32, , "Civil NX did not open " & f & "."
End Sub

Private Function StepPush() As String
    Dim d As Variant, p As String, msg As String, bad As String, x As Variant
    stage = "StepPush": p = PierDir()
    ReadTargets
    Prepare p
    If Not GetKey() Then Err.Raise vbObjectError + 60, , "Cancelled: no MAPI key."
    McCloseHttp
    ProgReset 40 * (UBound(ModelDirs()) + 1)
    For Each d In ModelDirs()
        If d = "XY" Or InStr(1, m_dirs, d, vbBinaryCompare) > 0 Then
            BuildModel CStr(d), p
            stage = "StepPush " & d
            NeedModel CStr(d)
            If Not Api("GET", "db/THIS-M1", "", bad) Then Err.Raise vbObjectError + 31, , "db/THIS-M1: " & Left$(bad, 200)
            If RecsOf(bad).Count > 0 Then Err.Raise vbObjectError + 38, , "Model " & d & " has been pushed already: run step 2 again for another push."
            PushTables ReadUtf8(p & "\modlar_" & d & ".json")
            stage = "StepPush " & d
            For Each x In Array("itme_" & d & ".csv", "kuvvet_" & d & "_ITME-G.csv", "kuvvet_" & d & "_ITME-X.csv", "kuvvet_" & d & "_ITME-Y.csv")
                DropFile p & "\" & x
            Next x
            SendTables ORDER_P
            Prog "read back " & d
            bad = ReadBack(ORDER_P)
            msg = msg & ModelText() & vbCrLf & m_info & "  " & bad
            If InStr(1, bad, "FAIL", vbBinaryCompare) > 0 Then StepPush = msg: Exit Function
            ' written before the analysis: its time is the oldest a result file may have
            WriteUtf8NoBom p & "\itme_" & d & ".txt", "dirs=" & m_dirs & "; steps=" & m_nstep & "; factor=" & m_fac & "; targetX=" & JN(m_tx) & "; targetY=" & JN(m_ty)
            Prog "analysis " & d
            msg = msg & "  Analysis " & Format$(Analyse(), "0") & " s." & vbCrLf
            ' now, not in step 4: opening the next model deletes the result files of this one
            msg = msg & ReadResults(p, NoMcb(ModelFile(CStr(d))), True, FileTime(p & "\itme_" & d & ".txt"))
            stage = "StepPush"
        End If
    Next d
    StepPush = msg & TryPages(p)
End Function

Private Function StepResults() As String
    Dim d As Variant, p As String, msg As String, s As String, pj As String, b As String, c As String
    stage = "StepResults": p = PierDir()
    Prepare p
    If Not GetKey() Then Err.Raise vbObjectError + 60, , "Cancelled: no MAPI key."
    McCloseHttp
    ProgReset 80
    If Not Api("GET", "db/PJCF", "", pj) Then Err.Raise vbObjectError + 31, , "Civil NX does not answer (db/PJCF). " & Left$(pj, 200)
    For Each d In ModelDirs()
        If HasFile(p & "\itme_" & d & ".txt") Then
            s = "# " & ReadUtf8(p & "\itme_" & d & ".txt")
            m_dirs = Stamp(s, "dirs"): m_nstep = CLng(Val(Stamp(s, "steps"))): m_fac = CLng(Val(Stamp(s, "factor"))): m_tx = Val(Stamp(s, "targetX")): m_ty = Val(Stamp(s, "targetY"))
            BuildModel CStr(d), p
            SameInputs CStr(d)
            b = NoMcb(ModelFile(CStr(d))): c = p & "\itme_" & d & ".csv": stage = "StepResults " & d
            If StrComp(JsonStr(pj, "FILE_NAME"), Mid$(b, InStrRev(b, "\") + 1), vbTextCompare) = 0 And HasFile(b & "_Nonlinear Time History_ITME-G.krnl") Then
                msg = msg & ModelText() & vbCrLf & ReadResults(p, b, True, FileTime(p & "\itme_" & d & ".txt"))
            ElseIf HasFile(c) Then
                msg = msg & "Model " & d & ": " & c & ", read by step 3 on " & Format$(FileTime(c), "yyyy-mm-dd hh:nn") & "." & vbCrLf
            Else
                Err.Raise vbObjectError + 38, , "The results of model " & d & " were not read and its result files are gone (Civil NX deletes them when another model is opened): run steps 2 and 3 again."
            End If
        End If
    Next d
    If msg = "" Then Err.Raise vbObjectError + 38, , "P" & m_pier & " has not been pushed: run step 3."
    StepResults = msg & TryPages(p)
End Function

' targets of the sheet (mm): DD1 top displacement x CR
Private Sub ReadTargets()
    Dim w As Worksheet
    Set w = ThisWorkbook.Worksheets("1_RAPOR")
    m_tx = Num(McAnchor(w, "M_ITME_HEDEF_X", "O87").Value, "1_RAPOR M_ITME_HEDEF_X (target X, mm)") / 1000
    m_ty = Num(McAnchor(w, "M_ITME_HEDEF_Y", "R87").Value, "1_RAPOR M_ITME_HEDEF_Y (target Y, mm)") / 1000
End Sub

Private Sub SendTables(ByVal order As String)
    Dim t As Variant, k As Variant, b() As String, n As Long, i As Long, resp As String
    For Each t In Split(order, ",")
        If m_t.Exists(t) Then
            If t = "IEHP" Then FixFiberKeys
            n = 0: ReDim b(0 To CHUNK - 1): i = 0
            For Each k In m_t(t).Keys
                b(n) = """" & k & """:" & m_t(t)(k): n = n + 1: i = i + 1
                If n = CHUNK Or i = m_t(t).Count Then
                    ReDim Preserve b(0 To n - 1)
                    Prog "db/" & t
                    If Not Api("PUT", "db/" & t, "{""Assign"":{" & Join(b, ",") & "}}", resp) Then Err.Raise vbObjectError + 39, , "PUT db/" & t & ": " & Left$(resp, 300)
                    n = 0: ReDim b(0 To CHUNK - 1)
                End If
            Next k
        End If
    Next t
End Sub

Private Function TableChunks(ByVal order As String) As Long
    Dim t As Variant
    For Each t In Split(order, ",")
        If m_t.Exists(t) Then TableChunks = TableChunks + (m_t(t).Count - 1) \ CHUNK + 1
    Next t
End Function

' the fiber key of a hinge property is the number Civil NX gave the fiber section: read it back, correct the records before they go out
Private Sub FixFiberKeys()
    Dim resp As String, o As Object, k As Variant, d As Object, nm As String, r As String
    If Not Api("GET", "db/FIBR", "", resp) Then Err.Raise vbObjectError + 39, , "db/FIBR could not be read back. " & Left$(resp, 200)
    Set o = ParseJson(resp): Set d = CreateObject("Scripting.Dictionary")
    If o.Exists("FIBR") Then
        For Each k In o("FIBR").Keys: d(CStr(o("FIBR")(k)("NAME"))) = CStr(k): Next k
    End If
    For Each k In m_t("IEHP").Keys
        nm = JsonStr(m_t("FIBR")(k), "NAME"): r = m_t("IEHP")(k)
        If Not d.Exists(nm) Then Err.Raise vbObjectError + 39, , "Civil NX did not keep the fiber section " & nm & " (db/FIBR)."
        m_t("IEHP")(k) = Replace(r, """FIBER_KEY"":" & k & ",", """FIBER_KEY"":" & d(nm) & ",")
    Next k
End Sub

' fiber sections of the program under the numbers sent: it gives them numbers of its own (FixFiberKeys), the name stays
Private Function FiberByName(ByVal g As Object) As Object
    Dim d As Object, k As Variant, j As Variant
    Set d = CreateObject("Scripting.Dictionary")
    For Each k In m_t("FIBR").Keys
        For Each j In g.Keys
            If TxtOf(CStr(g(j)), "NAME") = TxtOf(CStr(m_t("FIBR")(k)), "NAME") Then d(CLng(k)) = g(j)
        Next j
    Next k
    Set FiberByName = d
End Function

' every number and text sent is in the model. Not compared: what the program renames or does not give back (STYP, GRUP, SECT, STLD, EIGV)
Private Function ReadBack(ByVal order As String) As String
    Dim t As Variant, resp As String, g As Object, w As Object, k As Variant, bad As String, s As String, n As Long, nt As Long
    If Not Api("GET", "db/UNIT", "", resp) Then resp = ""
    If JsonStr(resp, "FORCE") <> "KN" Or JsonStr(resp, "DIST") <> "M" Then bad = " UNIT is not KN, M;"
    If m_t.Exists("STYP") And order = ORDER_M Then
        ' a wrong mass setting or eigenvalue control gives no message, only missing modes
        If Not Api("GET", "db/STYP", "", resp) Then resp = ""
        For Each k In Array("SMASS", "GRAV")
            If NumOf(Compact(resp), CStr(k)) <> NumOf(m_t("STYP")(1&), CStr(k)) Then bad = bad & " STYP " & k & ";"
        Next k
        If Not Api("GET", "db/EIGV", "", resp) Then resp = ""
        If JsonStr(resp, "TYPE") <> "LANCZOS" Or NumOf(Compact(resp), "iFREQ") <> 30 Then bad = bad & " EIGV;"
    End If
    For Each t In Split(order, ",")
        If m_t.Exists(t) And InStr(1, ",STYP,GRUP,SECT,STLD,EIGV,", "," & t & ",", vbBinaryCompare) = 0 Then
            nt = nt + 1
            If Not Api("GET", "db/" & t, "", resp) Then
                bad = bad & " " & t & " (no answer: " & Left$(resp, 120) & ");"
            Else
                Set g = RecsOf(resp)
                If g.Count <> m_t(t).Count Then bad = bad & " " & t & " holds " & g.Count & " records, " & m_t(t).Count & " sent;"
                If t = "FIBR" Then Set g = FiberByName(g)
                For Each k In m_t(t).Keys
                    If Not g.Exists(CLng(k)) Then
                        s = "missing"
                    Else
                        Set w = ParseJson(m_t(t)(k)): s = JsonDiff(w, ParseJson(g(CLng(k))), "", n)
                    End If
                    If s <> "" Then
                        If Left$(t, 3) = "CO_" Then Warn "Colour " & t & " " & k & ": " & s & "." Else bad = bad & " " & t & " " & k & ": " & s & ";"
                        Exit For
                    End If
                Next k
            End If
        End If
    Next t
    If bad = "" Then ReadBack = "Read back: " & nt & " tables, " & n & " values as sent." & vbCrLf Else ReadBack = "FAIL: Civil NX did not keep what was sent:" & bad & vbCrLf
End Function

' ============================================================================
'  bridge model and pier (cut_pier.py)
' ============================================================================
' records of {"T":{"1":{..},"2":{..}}} (one table), number -> text of the record
Private Function RecsOf(ByVal s As String) As Object
    Dim d As Object, p As Long, a As Long, p0 As Long, id0 As Long, c As String
    Set d = CreateObject("Scripting.Dictionary")
    Set RecsOf = d
    s = RTrim$(Compact(s)): p = 1
    Do
        p = InStr(p, s, """:{", vbBinaryCompare)
        If p = 0 Then Exit Do
        a = p - 1
        Do While a > 0
            c = Mid$(s, a, 1)
            If c < "0" Or c > "9" Then Exit Do
            a = a - 1
        Loop
        If a < p - 1 And c = """" Then          ' only digits between the quotes: a record starts
            If p0 > 0 Then d(id0) = Mid$(s, p0, a - 1 - p0)
            id0 = CLng(Mid$(s, a + 1, p - a - 1)): p0 = p + 2
        End If
        p = p + 3
    Loop
    If p0 > 0 Then d(id0) = Mid$(s, p0, Len(s) - p0 - 1)
End Function

Private Function NodesOf(ByVal r As String) As Variant
    Dim p As Long, a As Variant, o() As Long, i As Long, n As Long
    p = InStr(1, r, """NODE"":[", vbBinaryCompare)
    If p = 0 Then Err.Raise vbObjectError + 51, , "A record has no nodes: " & Left$(r, 120)
    a = Split(Mid$(r, p + 8, InStr(p, r, "]", vbBinaryCompare) - p - 8), ",")
    ReDim o(0 To UBound(a))
    For i = 0 To UBound(a)
        If CLng(Val(a(i))) <> 0 Then o(n) = CLng(Val(a(i))): n = n + 1
    Next i
    ReDim Preserve o(0 To n - 1)
    NodesOf = o
End Function

Private Function TxtOf(ByVal r As String, ByVal key As String) As String
    Dim p As Long
    p = InStr(1, r, """" & key & """:""", vbBinaryCompare)
    If p > 0 Then p = p + Len(key) + 4: TxtOf = Mid$(r, p, InStr(p, r, """", vbBinaryCompare) - p)
End Function

Private Function NumOf(ByVal r As String, ByVal key As String) As Double
    NumOf = NumAfter(r, 1, """" & key & """:")
End Function

Private Function ListOf(ByVal r As String, ByVal key As String) As Variant
    Dim p As Long
    p = InStr(1, r, """" & key & """:[", vbBinaryCompare)
    If p = 0 Then Err.Raise vbObjectError + 51, , "A record has no " & key & ": " & Left$(r, 120)
    p = p + Len(key) + 4
    ListOf = Split(Mid$(r, p, InStr(p, r, "]", vbBinaryCompare) - p), ",")
End Function

' texts of the entries of "ITEMS":[{..},{..}]
Private Function ItemsOf(ByVal r As String) As Variant
    Dim p As Long, a As Variant, i As Long
    p = InStr(1, r, """ITEMS"":[{", vbBinaryCompare)
    If p = 0 Then ItemsOf = Array(): Exit Function
    a = Split(Mid$(r, p + 10, Len(r) - p - 12), "},{")
    For i = 0 To UBound(a): a(i) = "{" & a(i) & "}": Next i
    ItemsOf = a
End Function

Private Function PMod(ByVal a As Double, ByVal b As Double) As Double
    PMod = a - b * Int(a / b)
End Function

Private Function Atn2(ByVal y As Double, ByVal x As Double) As Double
    If x > 0 Then
        Atn2 = Atn(y / x)
    ElseIf x < 0 Then
        Atn2 = Atn(y / x) + IIf(y >= 0, M_PI, -M_PI)
    Else
        Atn2 = Sgn(y) * M_PI / 2
    End If
End Function

Private Sub SortL(a() As Long)
    Dim i As Long, j As Long, g As Long, x As Long
    g = (UBound(a) - LBound(a) + 1) \ 2
    Do While g > 0
        For i = LBound(a) + g To UBound(a)
            x = a(i): j = i
            Do While j - g >= LBound(a)
                If a(j - g) <= x Then Exit Do
                a(j) = a(j - g): j = j - g
            Loop
            a(j) = x
        Next i
        g = g \ 2
    Loop
End Sub

Private Function SortedKeys(ByVal d As Object) As Long()
    Dim a() As Long, k As Variant, n As Long
    If d.Count = 0 Then Err.Raise vbObjectError + 51, , "An empty list was to be sorted (" & stage & ")."
    ReDim a(0 To d.Count - 1)
    For Each k In d.Keys: a(n) = CLng(k): n = n + 1: Next k
    SortL a
    SortedKeys = a
End Function

Private Function JoinKeys(ByVal d As Object) As String
    Dim a() As Long, b() As String, i As Long
    If d.Count = 0 Then Exit Function
    a = SortedKeys(d): ReDim b(0 To UBound(a))
    For i = 0 To UBound(a): b(i) = CStr(a(i)): Next i
    JoinKeys = Join(b, ",")
End Function

Private Function RootOf(ByVal i As Long) As Long
    Do While m_up(i) <> i
        m_up(i) = m_up(m_up(i)): i = m_up(i)
    Loop
    RootOf = i
End Function

Private Function GroupSet(ByVal nm As String) As Object
    Dim v As Variant, i As Long, d As Object
    Set d = CreateObject("Scripting.Dictionary")
    v = GroupList(m_grp, nm, "E_LIST")
    If Not IsEmpty(v) Then
        For i = 0 To UBound(v): d(CLng(v(i))) = 1: Next i
    End If
    Set GroupSet = d
End Function

Private Sub ReadBridge(ByVal p As String)
    Dim t As Variant, k As Variant, n As Long, i As Long, a As Variant, r As String, x As Variant, f As String, j As Long
    stage = "ReadBridge"
    Set m_bt = CreateObject("Scripting.Dictionary")
    For Each t In Split(SNAP_T, ",")
        f = p & "\" & t & ".json"
        If Not HasFile(f) Then
            If InStr(1, SNAP_OPT, "," & t & ",", vbBinaryCompare) = 0 Then Err.Raise vbObjectError + 38, , "No bridge model in " & p & " (" & t & ".json): run step 1 with the solved DD1 bridge model open."
            Set m_bt(t) = CreateObject("Scripting.Dictionary")
        Else
            Set m_bt(t) = RecsOf(ReadUtf8(f))
        End If
    Next t
    m_hasEssf = HasFile(p & "\ESSF.json")
    m_grp = Compact(ReadUtf8(p & "\GRUP.json"))
    n = m_bt("NODE").Count
    If n = 0 Or m_bt("ELEM").Count = 0 Then Err.Raise vbObjectError + 38, , "The bridge model in " & p & " is empty."
    Set m_ix = CreateObject("Scripting.Dictionary")
    ReDim m_bx(1 To n): ReDim m_by(1 To n): ReDim m_bz(1 To n): ReDim m_up(1 To n)
    For Each k In m_bt("NODE").Keys
        i = i + 1: r = m_bt("NODE")(k): m_ix(k) = i: m_up(i) = i
        m_bx(i) = NumOf(r, "X"): m_by(i) = NumOf(r, "Y"): m_bz(i) = NumOf(r, "Z")
    Next k
    ' pieces over beams, plates and rigid links; bearing links are not followed
    Set m_en = CreateObject("Scripting.Dictionary")
    For Each k In m_bt("ELEM").Keys
        a = NodesOf(m_bt("ELEM")(k)): m_en(k) = a
        For j = 1 To UBound(a): m_up(RootOf(m_ix(a(j)))) = RootOf(m_ix(a(0))): Next j
    Next k
    For Each k In m_bt("RIGD").Keys
        For Each x In ItemsOf(m_bt("RIGD")(k))
            For Each t In ListOf(CStr(x), "S_NODE"): m_up(RootOf(m_ix(CLng(Val(t))))) = RootOf(m_ix(k)): Next t
        Next x
    Next k
End Sub

' the m_pier-th piece with columns, in the order of the column numbers; checked against SG_KAZIK_P<n>
Private Sub FindPier()
    Dim g As Object, a() As Long, i As Long, seen As Object, r As Long, k As Variant, kz As Object, tb As Object
    stage = "FindPier"
    Set g = GroupSet("SG_KOLON"): Set seen = CreateObject("Scripting.Dictionary")
    If g.Count = 0 Then Err.Raise vbObjectError + 50, , "The model has no group SG_KOLON: not a bridge model of MIDAS_KOPRU."
    a = SortedKeys(g)
    For i = 0 To UBound(a)
        r = RootOf(m_ix(m_en(a(i))(0)))
        If Not seen.Exists(r) Then seen(r) = seen.Count + 1
    Next i
    If m_pier > seen.Count Then Err.Raise vbObjectError + 50, , "P" & m_pier & " is not in the model (" & seen.Count & " piers)."
    For Each k In seen.Keys
        If seen(k) = m_pier Then m_root = k
    Next k
    Set m_el = CreateObject("Scripting.Dictionary"): Set m_kol = CreateObject("Scripting.Dictionary"): Set m_cap = CreateObject("Scripting.Dictionary"): Set m_pil = CreateObject("Scripting.Dictionary"): Set m_foot = CreateObject("Scripting.Dictionary")
    For Each k In m_en.Keys
        If RootOf(m_ix(m_en(k)(0))) = m_root Then m_el(k) = 0
    Next k
    Set tb = GroupSet("SG_TABLIYE")
    For Each k In m_el.Keys
        If tb.Exists(k) Then Err.Raise vbObjectError + 50, , "P" & m_pier & " is tied to the deck without a bearing link (element " & k & ")."
    Next k
    Set kz = GroupSet("SG_KAZIK_P" & m_pier)
    For Each k In kz.Keys
        If Not m_el.Exists(k) Then Err.Raise vbObjectError + 50, , "P" & m_pier & ": its piles (SG_KAZIK_P" & m_pier & ") are not tied to its column."
    Next k
    Sift "SG_KOLON", m_kol: Sift "SG_BASLIK", m_cap: Sift "SG_KAZIK", m_pil: Sift "SG_TEMEL", m_foot
    For Each k In m_el.Keys
        If m_el(k) <> 1 Then Err.Raise vbObjectError + 50, , "Element " & k & " of P" & m_pier & " is in " & m_el(k) & " of the groups SG_KOLON, SG_BASLIK, SG_KAZIK and SG_TEMEL; one expected."
    Next k
    If m_cap.Count = 0 Or m_kol.Count = 0 Then Err.Raise vbObjectError + 50, , "P" & m_pier & " has no cap or no column elements."
    If Not m_fixed And m_pil.Count = 0 Then Err.Raise vbObjectError + 50, , "P" & m_pier & " has no piles in this model: pick the fixed base."
End Sub

Private Sub Sift(ByVal nm As String, ByVal d As Object)
    Dim g As Object, k As Variant
    Set g = GroupSet(nm)
    For Each k In m_el.Keys
        If g.Exists(k) Then d(k) = 1: m_el(k) = m_el(k) + 1
    Next k
End Sub

' own axes: Y along the cap, origin at the cap centre; columns = vertical chains, by Y
Private Sub PierAxes()
    Dim nd As Object, a() As Long, i As Long, j As Long, k As Variant, L As Double, best As Double, p As Long, q As Long, ph As Double, x0 As Double, y0 As Double, c As Double, s As Double, dx As Double, dy As Double
    Dim ch As Object, key As String, r As String, t As Double, u As Variant, zs() As Double, ns() As Long, n As Long, z As Double, v As Variant, ky As Variant, kx() As Variant
    stage = "PierAxes"
    Set nd = CreateObject("Scripting.Dictionary")
    For Each k In m_cap.Keys
        For Each u In m_en(k): nd(u) = 1: Next u
    Next k
    a = SortedKeys(nd): best = -1
    For i = 0 To UBound(a)
        For j = i + 1 To UBound(a)
            L = (m_bx(m_ix(a(i))) - m_bx(m_ix(a(j)))) ^ 2 + (m_by(m_ix(a(i))) - m_by(m_ix(a(j)))) ^ 2
            If L > best Then best = L: p = m_ix(a(i)): q = m_ix(a(j))
        Next j
    Next i
    If m_by(q) < m_by(p) Then i = p: p = q: q = i
    ph = Atn2(-(m_bx(q) - m_bx(p)), m_by(q) - m_by(p)): x0 = (m_bx(p) + m_bx(q)) / 2: y0 = (m_by(p) + m_by(q)) / 2: c = Cos(ph): s = Sin(ph): m_deg = ph * 180 / M_PI
    Set m_pt = CreateObject("Scripting.Dictionary")
    For Each k In m_ix.Keys
        i = m_ix(k)
        If RootOf(i) = m_root Then
            dx = m_bx(i) - x0: dy = m_by(i) - y0
            m_pt(k) = Array(Round(dx * c + dy * s, 6), Round(-dx * s + dy * c, 6), m_bz(i))
        End If
    Next k
    Set ch = CreateObject("Scripting.Dictionary")
    a = SortedKeys(m_kol)
    For i = 0 To UBound(a)
        v = m_pt(m_en(a(i))(0)): key = JN(CDbl(v(1))) & "|" & JN(CDbl(v(0)))
        If Not ch.Exists(key) Then Set ch(key) = New Collection
        ch(key).Add a(i)
        t = PMod(NumOf(m_bt("ELEM")(a(i)), "ANGLE") + m_deg, 180)
        If t > 0.001 And 180 - t > 0.001 Then Err.Raise vbObjectError + 51, , "Column element " & a(i) & ": its axes are not along the cap (" & Format$(t, "0.000") & " degrees left)."
    Next i
    m_nc = ch.Count: ReDim m_cx(1 To m_nc): ReDim m_cy(1 To m_nc): ReDim m_ch(1 To m_nc): ReDim m_cs(1 To m_nc): ReDim m_cm(1 To m_nc): ReDim m_cz(1 To m_nc): ReDim m_cn(1 To m_nc): ReDim m_cf(1 To m_nc)
    kx = ch.Keys
    For i = 1 To UBound(kx)                     ' by Y
        ky = kx(i): j = i - 1
        Do While j >= 0
            If Val(Split(kx(j), "|")(0)) <= Val(Split(ky, "|")(0)) Then Exit Do
            kx(j + 1) = kx(j): j = j - 1
        Loop
        kx(j + 1) = ky
    Next i
    For i = 1 To m_nc
        key = kx(i - 1): Set nd = CreateObject("Scripting.Dictionary")
        For Each k In ch(key)
            For Each u In m_en(k): nd(u) = 1: Next u
        Next k
        n = nd.Count: ReDim zs(1 To n): ReDim ns(1 To n): n = 0
        For Each k In nd.Keys                   ' levels from the top down
            z = m_pt(k)(2): j = n
            Do While j > 0
                If zs(j) >= z Then Exit Do
                zs(j + 1) = zs(j): ns(j + 1) = ns(j): j = j - 1
            Loop
            zs(j + 1) = z: ns(j + 1) = k: n = n + 1
        Next k
        r = m_bt("ELEM")(ch(key)(1))
        m_cx(i) = Val(Split(key, "|")(1)): m_cy(i) = Val(Split(key, "|")(0)): m_cz(i) = zs: m_cn(i) = ns: m_ch(i) = zs(1) - zs(n)
        m_cs(i) = CLng(NumOf(r, "SECT")): m_cm(i) = CLng(NumOf(r, "MATL"))
        For Each k In ch(key)
            If CLng(NumOf(m_bt("ELEM")(k), "SECT")) <> m_cs(i) Then Err.Raise vbObjectError + 51, , "Column " & i & " of P" & m_pier & " has more than one section."
        Next k
        ColumnFactors i, ch(key)
    Next i
End Sub

Private Function ModelDirs() As Variant
    If m_nc = 1 Then ModelDirs = Array("XY") Else ModelDirs = Array("X", "Y")
End Function

' plastic hinge length, TKDY 5.4.3.6, Eq. 5.3. lk = height of a cantilever column, half the height of a column that is none (several columns,
' across the bridge); owner 2026-12-26
Private Function HingeLen(ByVal lk As Double) As Double
    Dim f As Double
    f = s_fy / 1000 * s_db
    HingeLen = 0.08 * lk + 0.022 * f
    If HingeLen < 0.044 * f Then HingeLen = 0.044 * f
End Function

Private Sub Prepare(ByVal p As String)
    ReadBridge p
    FindPier
    PierAxes
    ReadBars p
    m_sec = m_bt("SECT")(m_cs(1)): q_ok = False
    ReadValues
    m_zn = 0: m_hzf = ""
    If Not m_fixed Then ReadPileHinges p
End Sub

' ============================================================================
'  bars, section values, pile hinges
' ============================================================================
Private Sub ReadBars(ByVal p As String)
    Dim f As String, ln As Variant, i As Long, c As Variant, y As Variant, z As Variant, a As Double
    stage = "ReadBars"
    f = p & "\KOLON_DONATI.csv"
    If Not HasFile(f) Then f = ThisWorkbook.Path & "\KOLON_DONATI.csv"
    If Not HasFile(f) Then Err.Raise vbObjectError + 38, , "KOLON_DONATI.csv is neither in " & p & " nor beside the workbook: write it with the N-M window (8'7), it stands beside KOLON_RIJITLIK.csv."
    ln = Split(Replace(ReadUtf8(f), vbCr, ""), vbLf)
    If Left$(ln(0), 16) <> "# KOLON_DONATI=1" Then Err.Raise vbObjectError + 38, , f & ": unknown first line."
    If ln(1) <> "ayak;grup;tip;En;Boy;Ag;fck;fyk;cap;adet;y;z" Then Err.Raise vbObjectError + 38, , f & ": unknown header."
    m_nb = 0
    For i = 2 To UBound(ln)
        c = Split(ln(i), ";")
        If UBound(c) = 11 Then
            If c(0) = "P" & m_pier Then
                y = Split(c(10), " "): z = Split(c(11), " "): m_nb = CLng(Val(c(9)))
                If UBound(y) + 1 <> m_nb Or UBound(z) + 1 <> m_nb Or m_nb < 1 Then Err.Raise vbObjectError + 38, , f & ": P" & m_pier & " has not as many places as bars."
                Exit For
            End If
        End If
    Next i
    If m_nb = 0 Then Err.Raise vbObjectError + 38, , f & " has no bars for P" & m_pier & "."
    ReDim m_bary(1 To m_nb): ReDim m_barz(1 To m_nb)
    For i = 1 To m_nb: m_bary(i) = Val(y(i - 1)) / 1000: m_barz(i) = Val(z(i - 1)) / 1000: Next i
    s_db = Val(c(8)) / 1000: m_barag = Val(c(5)): m_barfck = Val(c(6))
    If s_db <= 0 Then Err.Raise vbObjectError + 38, , f & ": P" & m_pier & " has no bar size."
End Sub

' concrete, hoop and steel values of the section sheet of 9'6 (kN, m), or of a file fco;Ec;fcc;ecc;ecu;fy;fu;cover (tests)
Private Sub ReadValues()
    Dim c As Variant, r As String, v As Variant, sh As String, w As Worksheet, a As Double
    stage = "ReadValues"
    If m_val <> "" Then
        c = Split(Split(Replace(ReadUtf8(m_val), vbCr, ""), vbLf)(1), ";")
        s_fco = Val(c(0)): s_ec = Val(c(1)): s_fcc = Val(c(2)): s_ecc = Val(c(3)): s_ecu = Val(c(4)): s_fy = Val(c(5)): s_fu = Val(c(6)): s_cov = Val(c(7))
        Exit Sub
    End If
    r = m_sec: v = ListOf(r, "vSIZE"): sh = TxtOf(r, "SHAPE")
    If UCase$(CellTxt(NmRange(ThisWorkbook, "OA_SECIM").Value)) <> "P" & m_pier Then Err.Raise vbObjectError + 50, , "INPUT shows another pier than P" & m_pier & "."
    If sh = "SR" Then
        Set w = ThisWorkbook.Worksheets("M_DAIRESEL")
        s_fco = Num(McAnchor(w, "M_ITME_D_FCO", "M13").Value, "M_DAIRESEL M_ITME_D_FCO") * 1000
        s_ec = Num(McAnchor(w, "M_ITME_D_EC", "H27").Value, "M_DAIRESEL M_ITME_D_EC") * 1000
        s_fy = Num(McAnchor(w, "M_ITME_D_FY", "M14").Value, "M_DAIRESEL M_ITME_D_FY") * 1000
        s_fu = Num(McAnchor(w, "M_ITME_D_FU", "T102").Value, "M_DAIRESEL M_ITME_D_FU") * 1000
        s_fcc = Num(McAnchor(w, "M_ITME_D_FCC", "Q22").Value, "M_DAIRESEL M_ITME_D_FCC") * 1000
        s_ecc = Num(McAnchor(w, "M_ITME_D_ECC", "Q25").Value, "M_DAIRESEL M_ITME_D_ECC")
        s_ecu = Num(McAnchor(w, "M_ITME_D_ECU", "Q24").Value, "M_DAIRESEL M_ITME_D_ECU")
        s_cov = Num(McAnchor(w, "M_ITME_D_ETRIYE", "L18").Value, "M_DAIRESEL M_ITME_D_ETRIYE") / 2000 + Num(NmRange(ThisWorkbook, "OA_PASPAYI").Value, "OA_PASPAYI")
        SameSize "OA_EN", Val(v(0))
    Else
        ' one fiber section takes one confined curve: mean of the confining pressures of both directions (TKDY EK 5A (a), Eq. 5A.2 and 5A.4; owner
        ' 2026-12-26), largest strain = the smaller of the two. The oval and the solid rectangle take the same sheet with one core (owner 2026-12-29)
        Set w = ThisWorkbook.Worksheets("M_DORTGEN")
        s_fco = Num(McAnchor(w, "M_ITME_K_FCO", "L11").Value, "M_DORTGEN M_ITME_K_FCO") * 1000
        s_ec = Num(McAnchor(w, "M_ITME_K_EC", "S27").Value, "M_DORTGEN M_ITME_K_EC") * 1000
        s_fy = Num(McAnchor(w, "M_ITME_K_FY", "L12").Value, "M_DORTGEN M_ITME_K_FY") * 1000
        s_fu = Num(McAnchor(w, "M_ITME_K_FU", "T102").Value, "M_DORTGEN M_ITME_K_FU") * 1000
        a = Num(McAnchor(w, "M_ITME_K_FE1", "J33").Value, "M_DORTGEN M_ITME_K_FE1")
        a = (a + Num(McAnchor(w, "M_ITME_K_FE2", "Q33").Value, "M_DORTGEN M_ITME_K_FE2")) / 2 * 1000 / s_fco
        a = 2.254 * Sqr(1 + 7.94 * a) - 2 * a - 1.254
        s_fcc = a * s_fco: s_ecc = 0.002 * (1 + 5 * (a - 1))
        s_ecu = Num(McAnchor(w, "M_ITME_K_ECU1", "J39").Value, "M_DORTGEN M_ITME_K_ECU1")
        a = Num(McAnchor(w, "M_ITME_K_ECU2", "Q39").Value, "M_DORTGEN M_ITME_K_ECU2")
        If a < s_ecu Then s_ecu = a
        s_cov = Num(McAnchor(w, "M_ITME_K_ETRIYE", "F24").Value, "M_DORTGEN M_ITME_K_ETRIYE") / 2000 + Num(NmRange(ThisWorkbook, "OA_PASPAYI").Value, "OA_PASPAYI")
        SameSize "OA_EN", Val(v(1)): SameSize "OA_BOY", Val(v(0))
        If sh = "B" Then SameSize "OA_KALINLIK", Val(v(2))
    End If
    a = SectArea(r)
    If Abs(m_barag / a - 1) > 0.01 Then Err.Raise vbObjectError + 50, , "The bars of P" & m_pier & " belong to a section of " & JN(Round(m_barag, 3)) & " m2, the column of the model has " & JN(Round(a, 3)) & " m2: write KOLON_DONATI.csv again."
    If Abs(1300 * m_barfck / s_fco - 1) > 0.01 Then Err.Raise vbObjectError + 50, , "Concrete of the bar file C" & JN(Round(m_barfck, 1)) & ", of 9'6 fco = " & JN(s_fco / 1000) & " MPa (1.3 fck expected)."
End Sub

Private Sub SameSize(ByVal nm As String, ByVal x As Double)
    Dim v As Double
    v = Num(NmRange(ThisWorkbook, nm).Value, nm)
    If Abs(v - x) > 0.0011 Then Err.Raise vbObjectError + 50, , "Column of P" & m_pier & ": " & nm & " is " & JN(v) & " m, the bridge model has " & JN(x) & " m."
End Sub

Private Function ValueText() As String
    ValueText = "fco;Ec;fcc;ecc;ecu;fy;fu;cover" & vbLf & JN(s_fco) & ";" & JN(s_ec) & ";" & JN(s_fcc) & ";" & JN(s_ecc) & ";" & JN(s_ecu) & ";" & JN(s_fy) & ";" & JN(s_fu) & ";" & JN(s_cov)
End Function

' the hinge file of the pier: in the pier folder, else in a group folder of KKZE beside the workbook, where the kinematic run leaves it
Private Function HingeFile(ByVal p As String, ByRef n As Long) As String
    Dim fs As Object, d As Variant, f As Variant, l As Collection, w As String
    Set fs = CreateObject("Scripting.FileSystemObject"): Set l = New Collection: n = 0: w = "mafsal_*_p" & m_pier & ".json"
    For Each f In fs.GetFolder(p).Files
        If LCase$(f.Name) Like w Then l.Add f.Path
    Next f
    If l.Count = 0 And fs.FolderExists(ThisWorkbook.Path & "\KKZE") Then
        For Each d In fs.GetFolder(ThisWorkbook.Path & "\KKZE").SubFolders
            For Each f In d.Files
                If LCase$(f.Name) Like w Then l.Add f.Path
            Next f
        Next d
    End If
    For Each f In l: n = n + 1: HingeFile = HingeFile & IIf(n > 1, ", ", "") & f: Next f
End Function

' mafsal_<group>_P<n>.json: {"zones":[[from,to,"fiber section"],..] m below the pile head,"FIMP":{..},"FIBR":{..}}
Private Sub ReadPileHinges(ByVal p As String)
    Dim n As Long, f As String, s As String, a As Long, b As Long, c As Variant, i As Long, k As Variant, x As Variant
    stage = "ReadPileHinges"
    x = HingeFile(p, n)
    If n = 0 Then Err.Raise vbObjectError + 38, , "No pile hinges for P" & m_pier & " (mafsal_<group>_P" & m_pier & ".json in " & p & " or in a folder of " & ThisWorkbook.Path & "\KKZE): they come from step 2 of the kinematic run. Without that run pick the fixed base."
    If n > 1 Then Err.Raise vbObjectError + 38, , "More than one file mafsal_*_P" & m_pier & ".json: " & x & "."
    s = Compact(ReadUtf8(CStr(x))): f = Mid$(x, InStrRev(x, "\") + 1): m_hzf = f
    a = InStr(1, s, """zones"":[[", vbBinaryCompare): b = InStr(a + 1, s, "]]", vbBinaryCompare)
    If a = 0 Or b = 0 Then Err.Raise vbObjectError + 38, , f & " has no hinge zones."
    c = Split(Mid$(s, a + 10, b - a - 10), "],[")
    m_zn = UBound(c) + 1: ReDim m_za(1 To m_zn): ReDim m_zb(1 To m_zn): ReDim m_zf(1 To m_zn)
    For i = 1 To m_zn
        x = Split(c(i - 1), ","): m_za(i) = Val(x(0)): m_zb(i) = Val(x(1)): m_zf(i) = Replace(x(2), """", "")
        If m_zb(i) <= m_za(i) Then Err.Raise vbObjectError + 38, , f & ": zone " & i & " has no length."
    Next i
    a = InStr(1, s, """FIMP"":{", vbBinaryCompare): b = InStr(1, s, """FIBR"":{", vbBinaryCompare)
    If a = 0 Or b < a Then Err.Raise vbObjectError + 38, , f & " has no records FIMP and FIBR (in this order)."
    Set m_pfimp = RecsOf("{" & Mid$(s, a, b - a - 1) & "}")
    Set m_pfibr = RecsOf("{" & Mid$(s, b, Len(s) - b + 1))
    For Each k In m_pfimp.Keys
        ' a cover that drops to zero at 0.005 stops the push when many pile heads spall in one step (measured 2026-12-24)
        If Left$(TxtOf(m_pfimp(k), "NAME"), 5) = "COVER" And NumOf(m_pfimp(k), "EPSILON_CU") < 0.05 Then Err.Raise vbObjectError + 38, , f & ": the cover concrete ends at a strain of " & JN(NumOf(m_pfimp(k), "EPSILON_CU")) & "; the push needs the curve that fades out (0.08)."
    Next k
    For i = 1 To m_zn
        a = 0
        For Each k In m_pfibr.Keys
            If TxtOf(m_pfibr(k), "NAME") = m_zf(i) Then a = 1
        Next k
        If a = 0 Then Err.Raise vbObjectError + 38, , f & ": no fiber section " & m_zf(i) & "."
    Next i
End Sub

' ============================================================================
'  model of one direction (cut_pier.cut, push_tables.build)
' ============================================================================
Private Sub Put1(ByVal t As String, ByVal k As Long, ByVal r As String)
    If Not m_t.Exists(t) Then Set m_t(t) = CreateObject("Scripting.Dictionary")
    m_t(t)(k) = r
End Sub

Private Function ElemRec(v As Variant) As String
    If v(5) <> "" Then ElemRec = v(5): Exit Function
    ElemRec = "{""TYPE"":""BEAM"",""MATL"":" & v(1) & ",""SECT"":" & v(2) & ",""NODE"":[" & v(3)(0) & "," & v(3)(1) & ",0,0,0,0,0,0],""ANGLE"":" & JN(CDbl(v(4))) & ",""STYPE"":0}"
End Function

Private Sub KeepElem(ByVal k As Long)
    Dim r As String
    r = m_bt("ELEM")(k)
    m_e(k) = Array(TxtOf(r, "TYPE"), CLng(NumOf(r, "MATL")), CLng(NumOf(r, "SECT")), m_en(k), NumOf(r, "ANGLE"), r)
End Sub

Private Function Beam(ByVal mt As Long, ByVal sc As Long, ByVal n1 As Long, ByVal n2 As Long) As Variant
    Dim a(0 To 1) As Long
    a(0) = n1: a(1) = n2
    Beam = Array("BEAM", mt, sc, a, 0#, "")
End Function

Private Sub BuildModel(ByVal d As String, ByVal snapDir As String)
    Dim k As Variant, v As Variant, i As Long, j As Long, nn As Long, ne As Long, q As Double, L As Double, nz As Long, za(1 To 2) As Double, zb(1 To 2) As Double, zw(1 To 2) As String, lev() As Double, nl As Long, no() As Long, w As String
    Dim used As Object, x As Variant, r As String, s As String, n As Long, a As Variant, hit As Boolean, col As Object, tied As Object, c As Double, t As Double, it As String, y As Variant
    stage = "BuildModel " & d: m_dir = d: m_info = ""
    Set m_n = CreateObject("Scripting.Dictionary"): Set m_e = CreateObject("Scripting.Dictionary"): Set m_t = CreateObject("Scripting.Dictionary"): Set m_seat = CreateObject("Scripting.Dictionary")
    Set m_hz = CreateObject("Scripting.Dictionary"): Set m_head = CreateObject("Scripting.Dictionary"): Set m_first = CreateObject("Scripting.Dictionary"): Set used = CreateObject("Scripting.Dictionary"): Set col = CreateObject("Scripting.Dictionary"): Set tied = CreateObject("Scripting.Dictionary")
    m_hn = 0: ReDim m_he(1 To 2 * m_nc): ReDim m_hc(1 To 2 * m_nc): ReDim m_hw(1 To 2 * m_nc): ReDim m_hl(1 To 2 * m_nc): ReDim m_top(1 To m_nc): m_ps = 0
    For Each k In m_cap.Keys: KeepElem k: Next k
    If Not m_fixed Then
        For Each k In m_foot.Keys: KeepElem k: Next k
        For Each k In m_pil.Keys
            KeepElem k: v = m_e(k): t = PMod(v(4) + m_deg, 180)
            If t > 0.001 And 180 - t > 0.001 Then Err.Raise vbObjectError + 51, , "Pile element " & k & ": its axes are " & Format$(t, "0.000") & " degrees off the pier axes."
            v(4) = 0#: v(5) = "": m_e(k) = v
            If m_ps = 0 Then m_ps = v(2)
            If v(2) <> m_ps Then Err.Raise vbObjectError + 51, , "The piles of P" & m_pier & " have more than one section."
        Next k
    End If
    ' columns with their hinge pieces
    nn = NEWNO: ne = NEWNO
    For i = 1 To m_nc
        L = HingeLen(m_ch(i) / IIf(d = "Y", 2, 1)): n = UBound(m_cz(i)): nz = 1
        za(1) = m_cz(i)(n) + L: zb(1) = m_cz(i)(n): zw(1) = "base"
        If d = "Y" Then nz = 2: za(2) = m_cz(i)(1): zb(2) = m_cz(i)(1) - L: zw(2) = "top"
        If L * nz >= m_ch(i) Then Err.Raise vbObjectError + 51, , "Column " & i & ": hinges of " & Format$(L, "0.00") & " m do not fit " & Format$(m_ch(i), "0.00") & " m."
        ReDim lev(1 To n + 4): nl = 0
        For j = 1 To n
            q = m_cz(i)(j): hit = (zb(1) + 0.000001 < q And q < za(1) - 0.000001)
            If nz = 2 Then hit = hit Or (zb(2) + 0.000001 < q And q < za(2) - 0.000001)
            If Not hit Then nl = nl + 1: lev(nl) = q
        Next j
        For j = 1 To 2 * nz
            q = IIf(j Mod 2 = 1, za((j + 1) \ 2), zb((j + 1) \ 2)): hit = False
            For x = 1 To nl
                If Abs(q - lev(x)) < 0.000001 Then hit = True
            Next x
            If Not hit Then                     ' no slivers beside a hinge
                a = lev: x = nl: nl = 0
                For y = 1 To x
                    If Abs(a(y) - q) > 0.1 Or a(y) = m_cz(i)(1) Or a(y) = m_cz(i)(n) Then nl = nl + 1: lev(nl) = a(y)
                Next y
                nl = nl + 1: lev(nl) = q
            End If
        Next j
        For x = 2 To nl                         ' from the top down
            q = lev(x): j = x - 1
            Do While j > 0
                If lev(j) >= q Then Exit Do
                lev(j + 1) = lev(j): j = j - 1
            Loop
            lev(j + 1) = q
        Next x
        ReDim no(1 To nl)
        For x = 1 To nl
            For j = 1 To n
                If Abs(m_cz(i)(j) - lev(x)) < 0.000001 Then no(x) = m_cn(i)(j)
            Next j
            If no(x) = 0 Then nn = nn + 1: no(x) = nn: m_pt(nn) = Array(m_cx(i), m_cy(i), lev(x))
        Next x
        For x = 1 To nl - 1
            w = ""
            For j = 1 To nz
                If Abs(lev(x) - za(j)) < 0.000001 And Abs(lev(x + 1) - zb(j)) < 0.000001 Then w = zw(j)
            Next j
            ne = ne + 1: m_e(ne) = Beam(m_cm(i), m_cs(i) + IIf(w <> "", HSEC, 0), no(x), no(x + 1)): col(ne) = i
            If w <> "" Then m_hn = m_hn + 1: m_he(m_hn) = ne: m_hc(m_hn) = i: m_hw(m_hn) = w: m_hl(m_hn) = Round(lev(x) - lev(x + 1), 4)
        Next x
        m_top(i) = no(1)
        If m_fixed Then Put1 "CONS", no(nl), "{""ITEMS"":[{""ID"":1,""GROUP_NAME"":"""",""CONSTRAINT"":""1111110""}]}"
    Next i
    For Each k In m_e.Keys
        For Each x In m_e(k)(3): used(x) = 1: tied(x) = 1: Next x
    Next k
    ' bearing nodes of the pier
    For Each k In m_bt("ELNK").Keys
        For Each x In NodesOf(m_bt("ELNK")(k))
            If RootOf(m_ix(x)) = m_root Then m_seat(x) = 1: used(x) = 1
        Next x
    Next k
    For Each k In m_bt("RIGD").Keys
        If RootOf(m_ix(k)) = m_root And used.Exists(k) Then
            s = ""
            For Each x In ItemsOf(m_bt("RIGD")(k))
                it = ""
                For Each y In ListOf(CStr(x), "S_NODE")
                    If used.Exists(CLng(Val(y))) Then it = it & "," & CLng(Val(y)): tied(CLng(Val(y))) = 1
                Next y
                If it <> "" Then j = InStr(1, x, """S_NODE"":[", vbBinaryCompare) + 10: s = s & "," & Left$(x, j - 1) & Mid$(it, 2) & Mid$(x, InStr(j, x, "]", vbBinaryCompare))
            Next x
            If s <> "" Then Put1 "RIGD", CLng(k), "{""ITEMS"":[" & Mid$(s, 2) & "]}"
        End If
    Next k
    For Each k In m_seat.Keys
        If Not tied.Exists(k) Then Err.Raise vbObjectError + 52, , "Bearing node " & k & " has no tie to the cap."
    Next k
    For Each k In used.Keys: m_n(k) = m_pt(k): Next k
    If Not m_fixed Then
        For Each k In used.Keys
            If Not m_seat.Exists(k) Then
                If m_bt("NSPR").Exists(k) Then SpringOk CLng(k): Put1 "NSPR", CLng(k), m_bt("NSPR")(k)
                If m_bt("CONS").Exists(k) Then Put1 "CONS", CLng(k), m_bt("CONS")(k)
            End If
        Next k
        For Each k In m_e.Keys
            If m_bt("PRES").Exists(k) Then Put1 "PRES", CLng(k), m_bt("PRES")(k)
        Next k
        If m_zn > 0 Then SplitPiles
    End If
    LoadTables snapDir
    HingeTables
    SectionTables col
    For Each k In m_n.Keys: v = m_n(k): Put1 "NODE", CLng(k), "{""X"":" & JN(CDbl(v(0))) & ",""Y"":" & JN(CDbl(v(1))) & ",""Z"":" & JN(CDbl(v(2))) & "}": Next k
    For Each k In m_e.Keys: Put1 "ELEM", CLng(k), ElemRec(m_e(k)): Next k
    m_mast = m_top(1)
    For i = 2 To m_nc
        If Abs(m_n(m_top(i))(1)) < Abs(m_n(m_mast)(1)) Then m_mast = m_top(i)
    Next i
End Sub

' one linear spring per node; its axes may differ from the pier axes only when both sideways values are the same
Private Sub SpringOk(ByVal k As Long)
    Dim a As Variant, v As Variant, t As Double, az As Double
    a = ItemsOf(m_bt("NSPR")(k))
    If UBound(a) <> 0 Then Err.Raise vbObjectError + 51, , "Node " & k & " has " & UBound(a) + 1 & " spring items; the push takes one linear item per node."
    If TxtOf(CStr(a(0)), "TYPE") <> "LINEAR" Then Err.Raise vbObjectError + 51, , "The spring of node " & k & " is not linear (" & TxtOf(CStr(a(0)), "TYPE") & ")."
    v = ListOf(CStr(a(0)), "SDR")
    If m_bt("SKEW").Exists(k) Then az = NumOf(m_bt("SKEW")(k), "ANGLE_Z")
    t = PMod(az - m_deg, 180)
    If t > 0.001 And 180 - t > 0.001 And Round(Val(v(0)), 3) <> Round(Val(v(1)), 3) Then Err.Raise vbObjectError + 51, , "The spring axes of node " & k & " are " & Format$(t, "0.000") & " degrees off the pier axes."
End Sub

' cuts the pile elements at the hinge zones; new nodes and elements from the next free number
Private Sub SplitPiles()
    Dim nx As Object, isJ As Object, k As Variant, v As Variant, h As Variant, cs As Object, ct() As Double, nc As Long, i As Long, j As Long, id As Long, z0 As Double, a As Long, b As Long, e As Long, n As Long, da As Double, db As Double, pd() As Double, pn() As Long, nz As Long, sc As Long, mt As Long, first As Boolean, q As Double
    Set nx = CreateObject("Scripting.Dictionary"): Set isJ = CreateObject("Scripting.Dictionary"): Set cs = CreateObject("Scripting.Dictionary")
    For Each k In m_pil.Keys
        v = m_e(k)
        If m_n(v(3)(0))(2) < m_n(v(3)(1))(2) Then Err.Raise vbObjectError + 51, , "Pile element " & k & " runs upward."
        nx(v(3)(0)) = Array(k, v(3)(1)): isJ(v(3)(1)) = 1
    Next k
    For Each k In nx.Keys
        If Not isJ.Exists(k) Then m_head(k) = 1
    Next k
    ReDim ct(1 To 2 * m_zn)
    For i = 1 To 2 * m_zn
        q = IIf(i Mod 2 = 1, m_za((i + 1) \ 2), m_zb((i + 1) \ 2))
        If q > 0 And Not cs.Exists(q) Then
            cs(q) = 1: j = nc
            Do While j > 0
                If ct(j) <= q Then Exit Do
                ct(j + 1) = ct(j): j = j - 1
            Loop
            ct(j + 1) = q: nc = nc + 1
        End If
    Next i
    For Each k In m_n.Keys
        If k > id Then id = k
    Next k
    For Each k In m_e.Keys
        If k > id Then id = k
    Next k
    id = id + 1
    For Each h In SortedKeys(m_head)
        z0 = m_n(h)(2): a = h: first = True
        Do While nx.Exists(a)
            e = nx(a)(0): b = nx(a)(1): da = z0 - m_n(a)(2): db = z0 - m_n(b)(2): v = m_e(e): mt = v(1): sc = v(2)
            ReDim pd(0 To nc + 1): ReDim pn(0 To nc + 1): pd(0) = da: pn(0) = a: n = 0
            For i = 1 To nc
                If da + 0.0005 < ct(i) And ct(i) < db - 0.0005 Then
                    m_n(id) = Array(m_n(a)(0), m_n(a)(1), Round(z0 - ct(i), 6)): n = n + 1: pd(n) = ct(i): pn(n) = id: id = id + 1
                End If
            Next i
            n = n + 1: pd(n) = db: pn(n) = b
            For i = 0 To n - 1
                j = IIf(i = 0, e, pn(i)): q = (pd(i) + pd(i + 1)) / 2: nz = 0
                If i > 0 And m_e.Exists(j) Then Err.Raise vbObjectError + 51, , "Element number " & j & " is taken."
                For k = 1 To m_zn
                    If m_za(k) < q And q < m_zb(k) Then nz = k: Exit For
                Next k
                m_e(j) = Beam(mt, sc + IIf(nz > 0, HSEC, 0), pn(i), pn(i + 1))
                If nz > 0 Then m_hz(j) = nz
                If first Then m_first(h) = j: first = False
            Next i
            a = b
        Loop
    Next h
End Sub

Private Sub LoadTables(ByVal snapDir As String)
    Dim ln As Variant, i As Long, c As Variant, w As Object, k As Variant, r As String, f As String
    f = snapDir & "\mesnet.csv"
    If Not HasFile(f) Then Err.Raise vbObjectError + 38, , "No bearing loads (" & f & "): run step 1 with the solved DD1 bridge model open."
    ln = Split(Replace(ReadUtf8(f), vbCr, ""), vbLf): Set w = CreateObject("Scripting.Dictionary"): m_deck = 0
    For i = 0 To UBound(ln)
        c = Split(ln(i), ";")
        If UBound(c) = 1 Then If IsNumeric(c(0)) Then w(CLng(c(0))) = Val(c(1))
    Next i
    Put1 "STYP", 1, m_bt("STYP")(1&)
    For Each k In m_bt("BNGR").Keys: Put1 "BNGR", CLng(k), m_bt("BNGR")(k): Next k
    i = 0
    For Each c In Array(Array("DC", "D"), Array("DECK", "DC"), Array("EV", "EV"), Array("PUSH-X", "USER"), Array("PUSH-Y", "USER"))
        i = i + 1: Put1 "STLD", i, "{""NO"":" & i & ",""NAME"":""" & c(0) & """,""TYPE"":""" & c(1) & """,""DESC"":""""}"
    Next c
    Put1 "BODF", 1, "{""LCNAME"":""DC"",""GROUP_NAME"":"""",""FV"":[0,0,-1]}"
    For Each k In m_seat.Keys
        If Not w.Exists(k) Then Err.Raise vbObjectError + 52, , "mesnet.csv has no load for bearing node " & k & ": run step 1 again."
        If w(k) <= 0 Then Err.Raise vbObjectError + 52, , "The bearing at node " & k & " is not pressed by the dead load."
        m_deck = m_deck + w(k)
        Put1 "CNLD", CLng(k), "{""ITEMS"":[{""ID"":1,""LCNAME"":""DECK"",""GROUP_NAME"":"""",""FX"":0,""FY"":0,""FZ"":" & JN(-w(k)) & ",""MX"":0,""MY"":0,""MZ"":0}]}"
    Next k
    r = JN(m_deck / G0 / m_nc)
    For i = 1 To m_nc: Put1 "NMAS", m_top(i), "{""mX"":" & r & ",""mY"":" & r & ",""mZ"":0,""rmX"":0,""rmY"":0,""rmZ"":0}": Next i
    Put1 "EIGV", 1, "{""TYPE"":""LANCZOS"",""iFREQ"":30,""bMINMAX"":false,""bSTRUM"":false}"
End Sub

' concrete by a typed Mander curve (CONC_TYPE 1 with the values given), fc, strain at fc, last strain
Private Function ConcRec(ByVal nm As String, ByVal fc As Double, ByVal ec As Double, ByVal cy As Double, ByVal eu As Double) As String
    ConcRec = "{""NAME"":""" & nm & """,""MATL_TYPE"":""CONC"",""HYS_MODEL"":""MANDER"",""CONC"":{""MANDER"":{""CONC_TYPE"":1," & _
        """KE"":{""SC_REBAR_TYPE"":0,""OPT_ACC"":true,""ACC"":0,""OPT_AE"":true,""AE"":0,""OPT_KE"":true,""KE"":1,""OPT_FL"":true,""FL"":0.001}," & _
        """CCS"":{""OPT_FCC"":true,""FCC"":" & JN(fc) & ",""OPT_EPSILON_CC"":true,""EPSILON_CC"":" & JN(ec) & ",""OPT_EPSILON_CY"":false,""EPSILON_CY"":" & JN(cy) & ",""OPT_ENABLE_EPSILON_CU"":true,""USE_RHO_S"":false,""RHO_S"":0,""IDX_STEEL_MATERIAL"":0,""USE_EPSILON_CU"":true,""EPSILON_CU"":" & JN(eu) & "}," & _
        """UCD"":{""OPT_FCO"":true,""FCO"":" & JN(s_fco) & ",""OPT_EPSILON_CO"":true,""EPSILON_CO"":0.002,""OPT_EPSILON_CY"":true,""EPSILON_CY"":0.0014,""OPT_EPSILON_SP"":true,""EPSILON_SP"":0.005,""IDX_EC"":0,""EC"":" & JN(s_ec) & ",""IDX_FT"":2,""FT"":0,""EPSILON_T"":0}," & _
        """FIELD_2"":{""nRectSectAutoorUser"":1,""nCircSectAutoorUser"":1,""dXdirectionbc"":0,""dXdirectionwxi"":0,""nXdirectionn"":0,""dYdirectiondc"":0,""dYdirectionwyj"":0,""nYdirectionm"":0,""dds"":0,""nLongiRebarType"":0,""nLongiRebarNum"":0,""strLongiRebarSize"":"""",""dLongiRebarArea"":0,""bLongiRebarRatio"":false,""dLongiRebarRatio"":0" & _
        ",""nGeneralRebarType"":0,""strGeneralRebarSize"":"""",""dGeneralRebarArea"":0,""dHoopsSpaceS1"":0,""dClearHoopsSpaceS2"":0,""nGeneralRebarNumX"":0,""nGeneralRebarNumY"":0,""dGeneralAsx"":0,""dGeneralAsy"":0,""bRectStrengthfyh"":false,""dRectStrengthfyh"":0,""bGeneralAsx"":false,""bGeneralAsy"":false,""bRectRatiopx"":false,""dRectRatiopx"":0," & _
        """bRectRatiopy"":false,""dRectRatiopy"":0,""bRectStressflx"":false,""dRectStressflx"":0,""bRectStressfly"":false,""dRectStressfly"":0,""bCircularStrengthfyh"":false,""dCircularStrengthfyh"":0,""bGeneralRebarArea"":false,""bCircularRatiops"":false,""dCircularRatiops"":0}}}}"
End Function

Private Sub HingeTables()
    Dim i As Long, k As Variant, sc As Object, ks() As Long, nk As Long, nf As Long, n0 As Long, nm As String, key As Long, fk As Object, hs As Long, r As String, a As Double, b() As String, D As Double, x As Variant
    stage = "HingeTables " & m_dir
    ' the numbers inside ALL_PROP are program defaults; a fiber hinge does not use them
    Put1 "FIMP", 1, "{""NAME"":""ST_K"",""MATL_TYPE"":""STEEL"",""HYS_MODEL"":""PM"",""STEEL"":{""PARKMD"":{""FY"":" & JN(s_fy) & ",""FU"":" & JN(s_fu) & ",""ES"":" & JN(ESTEEL) & ",""EPSILON_SH"":0.008,""EPSILON_SU"":0.08}}}"
    Put1 "FIMP", 2, ConcRec("COVER_K", s_fco, 0.002, 0.002, 0.08)
    Put1 "FIMP", 3, ConcRec("CORE_K", s_fcc, s_ecc, s_ecc, s_ecu)
    Set sc = CreateObject("Scripting.Dictionary"): Set fk = CreateObject("Scripting.Dictionary")
    For i = 1 To m_hn: sc(m_e(m_he(i))(2)) = 1: Next i
    ks = SortedKeys(sc): nk = UBound(ks) + 1
    For i = 1 To nk
        nm = "KOLON" & IIf(nk = 1, "", "_" & ks(i - 1)): fk(ks(i - 1)) = nm
        Put1 "FIBR", i, "{""NAME"":""" & nm & """,""SECT_KEY"":" & ks(i - 1) & ",""ASSIGN_TYPE"":0,""FIMP_NAME"":[""ST_K"",""COVER_K"",""CORE_K"",""CORE_K"",""CORE_K"",""CORE_K""]," & _
            """FIMP_COLOR"":[{""R"":200,""G"":60,""B"":60},{""R"":200,""G"":200,""B"":200},{""R"":120,""G"":120,""B"":120},{""R"":200,""G"":60,""B"":60},{""R"":200,""G"":200,""B"":200},{""R"":120,""G"":120,""B"":120}]," & _
            """FIBR_BASE"":[" & ColumnFibers(m_bt("SECT")(ks(i - 1) - HSEC)) & "],""OPT_MONITORED_FIBER"":false,""MONITORED_FIBER"":[0,0,0,0,0,0,0,0]}"
        Put1 "IEHP", i, HingeProp("MAFSAL_" & nm, i, ks(i - 1))
    Next i
    For i = 1 To m_hn: nm = fk(m_e(m_he(i))(2)): Put1 "IEHG", m_he(i), "{""PROP_NAME"":""MAFSAL_" & nm & """,""FIBER_NAME"":""" & nm & """}": Next i
    If m_hz.Count = 0 Then Exit Sub
    ' pile hinges: records of the kinematic run as they are, on the hinge section of the pile
    hs = m_ps + HSEC: D = SectArea(m_bt("SECT")(m_ps)): nf = 3
    For Each k In m_pfimp.Keys: nf = nf + 1: Put1 "FIMP", nf, m_pfimp(k): Next k
    For Each k In m_pfibr.Keys
        r = m_pfibr(k): a = 0: b = Split(r, "{""FIBR_BASE_KEY"":")
        For i = 1 To UBound(b)
            If InStr(1, b(i), """OPT_IS_REBAR"":false", vbBinaryCompare) > 0 Then a = a + NumAfter(b(i), 1, """AREA"":")
        Next i
        If Abs(a / D - 1) > 0.000001 Then Err.Raise vbObjectError + 51, , "The pile fibers of " & m_hzf & " have " & JN(Round(a, 4)) & " m2, the piles of the model " & JN(Round(D, 4)) & " m2."
        n0 = nk + 1: Do While m_t("FIBR").Exists(n0): n0 = n0 + 1: Loop
        nm = TxtOf(r, "NAME")
        Put1 "FIBR", n0, Replace(r, """SECT_KEY"":" & JN(NumOf(r, "SECT_KEY")), """SECT_KEY"":" & hs)
        Put1 "IEHP", n0, HingeProp(Replace(nm, "PILE", "HINGE"), n0, hs)
    Next k
    For Each x In m_hz.Keys: nm = m_zf(m_hz(x)): Put1 "IEHG", CLng(x), "{""PROP_NAME"":""" & Replace(nm, "PILE", "HINGE") & """,""FIBER_NAME"":""" & nm & """}": Next x
End Sub

Private Function HingeProp(ByVal nm As String, ByVal fkey As Long, ByVal sect As Long) As String
    Dim pk As String, pr As String, q As Long
    pk = ",""YIELDSTRENGTHOPT"":0,""DEFORMDEFINETYPE"":1,""INITSTIFFNESS"":1,""PALPHADELTA"":0,""COMPONENTPROPS"":{""CRACKFORCE"":[0.5,0.5],""CRACKMOMENT"":[0.5,0.5],""YIELDFORCE"":[1,1],""YIELDMOMENT"":[1,1]," & _
         """ULTIMATEFORCE"":[1,1],""ULTIMATEMOMENT"":[1,1],""YIELDDISP1ST"":[0.1,0.1],""YIELDROTN1ST"":[0.1,0.1],""YIELDDISP2ND"":[0.2,0.2],""YIELDROTN2ND"":[0.2,0.2],""YIELDDISP3RD"":[0.3,0.3],""YIELDROTN3RD"":[0.3,0.3]," & _
         """STIFFRATIO1ST"":[0.5,0.5],""STIFFRATIO2ND"":[0.1,0.1],""DEFORMCAPACITY"":[[0.5,1,2,4,8],[0.5,1,2,4,8]]}}}"
    For q = 1 To 6: pr = pr & "{""KINEMA"":{""SYMMETRIC"":" & IIf(q <= 3, 1, 0) & pk & ",": Next q
    pr = pr & "{},{}"
    HingeProp = "{""NAME"":""" & nm & """,""DESC"":"""",""DEFINITION"":""FIBER"",""HINGE_TYPE"":""DIST"",""INTERACTION_TYPE"":""NONE"",""MATERIAL_TYPE"":""RC"",""LOCATION"":""I"",""USEIEHCLOCATION"":""AUTO"",""FIBER_AUTO_USER"":""USER"",""FIBER_KEY"":" & fkey & ",""SECT_KEY"":" & sect & _
        ",""USE_CONS_OUTPL"":0,""CONS_OUTPL"":false,""EXIST_IJ_PROP"":[false,false,false,false,false,false,false],""MULT_DATA"":[],""COMPONENT_DIR"":[true,false,false,false,true,true],""HYSTERESIS_MODEL"":[""KIN"",""KIN"",""KIN"",""KIN"",""KIN"",""KIN"","""","""",""""]," & _
        """SECTION_NUM"":[5,5,5,5,5,5],""ALL_PROP"":[" & pr & "],""ALL_SUBPROP"":[" & pr & "]}"
End Function

Private Function FiberRec(ByVal n As Long, ByVal bar As String, ByVal a As Double, ByVal y As Double, ByVal z As Double, ByVal m As Long, ByVal py As String, ByVal pz As String) As String
    FiberRec = "{""FIBR_BASE_KEY"":" & n & ",""REBAR_NAME"":""" & bar & """,""AREA"":" & JN(a) & ",""CENTER_Y"":" & JN(y) & ",""CENTER_Z"":" & JN(z) & ",""FIBER_MATL_ID"":" & m & _
               ",""AREA_CONSIDER_REBAR"":0,""OPT_IS_REBAR"":" & IIf(m = 0, "true", "false") & ",""POINT_Y"":[" & py & "],""POINT_Z"":[" & pz & "]}"
End Function

' fibers of the column: y along the cap (width), z along the bridge; the cover s_cov (to the hoop axis) stands on every face
Private Function ColumnFibers(ByVal sec As String) As String
    Dim sh As String, v As Variant, b() As String, n As Long, i As Long, j As Long, k As Long, m As Long, r0 As Double, r1 As Double, h As Double, c As Double, a0 As Double, a1 As Double, am As Double, py As String, pz As String
    Dim hy As Double, hz As Double, ty As Double, tz As Double, hole As Boolean, sz As Double, yy() As Double, zz() As Double, y As Double, z As Double, core As Boolean, rc As Double
    Dim cl(0 To 14) As Double, nr As Long, r As Long, q As Long
    sh = TxtOf(sec, "SHAPE"): v = ListOf(sec, "vSIZE"): ReDim b(1 To 20000)
    ' cell = 1/20 of the smaller side for every shape (owner 2026-12-29: 'mesh should depend on the column size'); a circle has the same in 10 rings over its radius
    sz = Val(v(0)): If sh <> "SR" Then If Val(v(1)) < sz Then sz = Val(v(1))
    sz = sz / 20
    If sh = "SR" Then
        rc = Val(v(0)) / 2 - s_cov: h = M_PI / 48
        For i = 0 To 10
            If i = 0 Then r0 = rc: r1 = Val(v(0)) / 2 Else r0 = rc * (i - 1) / 10: r1 = rc * i / 10
            c = 2 / 3 * (r1 ^ 3 - r0 ^ 3) / (r1 ^ 2 - r0 ^ 2) * Sin(h) / h
            For j = 0 To 47
                a0 = 2 * M_PI * j / 48: a1 = 2 * M_PI * (j + 1) / 48: am = a0 + h
                If r0 > 0 Then
                    py = JN(r0 * Cos(a0)) & "," & JN(r1 * Cos(a0)) & "," & JN(r1 * Cos(a1)) & "," & JN(r0 * Cos(a1)): pz = JN(r0 * Sin(a0)) & "," & JN(r1 * Sin(a0)) & "," & JN(r1 * Sin(a1)) & "," & JN(r0 * Sin(a1))
                Else
                    py = "0," & JN(r1 * Cos(a0)) & "," & JN(r1 * Cos(a1)): pz = "0," & JN(r1 * Sin(a0)) & "," & JN(r1 * Sin(a1))
                End If
                n = n + 1: b(n) = FiberRec(n, "", (r1 ^ 2 - r0 ^ 2) * h, c * Cos(am), c * Sin(am), IIf(i = 0, 1, 2), py, pz)
            Next j
        Next i
    ElseIf sh = "STRK" Then
        ' oval: cover = a ring square to the outline; core = regular grid through both axes, cut at the hoop line (owner 2026-12-29: no pie-shaped ends, mesh by the column size)
        hz = Val(v(0)) / 2: hy = (Val(v(1)) - Val(v(0))) / 2: rc = hz - s_cov
        If hy <= 0 Then Err.Raise vbObjectError + 51, , "Column fibers: an oval needs En larger than Boy."
        m = -Int(-(2 * hy / sz - 0.000000001))
        For i = 0 To m - 1
            r0 = -hy + 2 * hy * i / m: r1 = -hy + 2 * hy * (i + 1) / m
            For k = 1 To -1 Step -2
                n = n + 1: b(n) = FiberRec(n, "", (r1 - r0) * s_cov, (r0 + r1) / 2, k * (hz + rc) / 2, 1, JN(r0) & "," & JN(r1) & "," & JN(r1) & "," & JN(r0), JN(k * rc) & "," & JN(k * rc) & "," & JN(k * hz) & "," & JN(k * hz))
            Next k
        Next i
        h = M_PI / 64: c = 2 / 3 * (hz ^ 3 - rc ^ 3) / (hz ^ 2 - rc ^ 2) * Sin(h) / h
        For k = 1 To -1 Step -2
            y = k * hy
            For j = 0 To 31
                a0 = M_PI * (IIf(k = 1, -0.5, 0.5) + j / 32): a1 = a0 + M_PI / 32: am = a0 + h: n = n + 1
                b(n) = FiberRec(n, "", (hz ^ 2 - rc ^ 2) * h, y + c * Cos(am), c * Sin(am), 1, JN(y + rc * Cos(a0)) & "," & JN(y + hz * Cos(a0)) & "," & JN(y + hz * Cos(a1)) & "," & JN(y + rc * Cos(a1)), JN(rc * Sin(a0)) & "," & JN(hz * Sin(a0)) & "," & JN(hz * Sin(a1)) & "," & JN(rc * Sin(a1)))
            Next j
        Next k
        m = -Int(-((hy + rc) / sz - 0.000000001)): nr = -Int(-(rc / sz - 0.000000001)): am = (hy + rc) / m * rc / nr
        For j = 0 To nr - 1
            For i = m - 1 To 1 Step -1          ' last cell of the row; a rest under a tenth of a cell goes to its neighbour
                CutCell (hy + rc) * i / m, (hy + rc) * (i + 1) / m, rc * j / nr, rc * (j + 1) / nr, hy, rc, cl
                If cl(0) >= 0.1 * am Then Exit For
            Next i
            For k = 0 To i
                CutCell (hy + rc) * k / m, IIf(k = i, hy + rc, (hy + rc) * (k + 1) / m), rc * j / nr, rc * (j + 1) / nr, hy, rc, cl
                For r = 0 To 3
                    y = IIf(r Mod 2 = 0, 1, -1): z = IIf(r < 2, 1, -1): py = "": pz = ""
                    For q = 1 To cl(3): py = py & "," & JN(y * cl(2 + 2 * q)): pz = pz & "," & JN(z * cl(3 + 2 * q)): Next q
                    n = n + 1: b(n) = FiberRec(n, "", cl(0), y * cl(1), z * cl(2), 2, Mid$(py, 2), Mid$(pz, 2))
                Next r
            Next k
        Next j
    ElseIf sh = "B" Or sh = "SB" Then
        hole = (sh = "B"): hz = Val(v(0)) / 2: hy = Val(v(1)) / 2: ty = hy: tz = hz
        If hole Then
            ty = Val(v(2)): tz = Val(v(3))
            If Val(v(3)) <> Val(v(5)) Then Err.Raise vbObjectError + 51, , "Column fibers: the two flanges of the box are not equal."
        End If
        yy = CutLine(hy, ty, hole, sz): zz = CutLine(hz, tz, hole, sz)
        For i = 0 To UBound(yy) - 1
            For j = 0 To UBound(zz) - 1
                y = (yy(i) + yy(i + 1)) / 2: z = (zz(j) + zz(j + 1)) / 2
                If Not (hole And Abs(y) < hy - ty And Abs(z) < hz - tz) Then
                    core = Abs(y) < hy - s_cov And Abs(z) < hz - s_cov
                    If hole And Abs(y) < hy - ty + s_cov And Abs(z) < hz - tz + s_cov Then core = False
                    n = n + 1
                    b(n) = FiberRec(n, "", (yy(i + 1) - yy(i)) * (zz(j + 1) - zz(j)), y, z, IIf(core, 2, 1), JN(yy(i)) & "," & JN(yy(i + 1)) & "," & JN(yy(i + 1)) & "," & JN(yy(i)), JN(zz(j)) & "," & JN(zz(j)) & "," & JN(zz(j + 1)) & "," & JN(zz(j + 1)))
                End If
            Next j
        Next i
    Else
        Err.Raise vbObjectError + 51, , "Column fibers: section shape " & sh & " is not known."
    End If
    For i = 1 To m_nb: n = n + 1: b(n) = FiberRec(n, "P" & JN(Round(s_db * 1000, 3)), M_PI * s_db ^ 2 / 4, m_bary(i), m_barz(i), 0, "", ""): Next i
    ReDim Preserve b(1 To n)
    ColumnFibers = Join(b, ",")
End Function

' part of the grid cell y0..y1, z0..z1 (first quarter) inside the oval core: half length o of the straight side, radius r of the round end, true arc
'   q(0) area, q(1), q(2) centre, q(3) number of corners, then y, z of the corners (at most 5)
Private Sub CutCell(ByVal y0 As Double, ByVal y1 As Double, ByVal z0 As Double, ByVal z1 As Double, ByVal o As Double, ByVal r As Double, q() As Double)
    Dim ya As Double, yb As Double, e As Double, p As Double, a As Double, sy As Double, sz As Double, u0 As Double, u1 As Double, s0 As Double, s1 As Double, g As Double, n As Long
    ya = o + Sqr(Abs(r * r - z1 * z1)): yb = o + Sqr(Abs(r * r - z0 * z0))      ' the upper / the lower line of the row meets the arc
    e = IIf(y1 < yb, y1, yb): q(0) = 0: q(3) = 0
    If e <= y0 Then Exit Sub
    p = IIf(ya > e, e, IIf(ya > y0, ya, y0)): a = (p - y0) * (z1 - z0): sy = a * (y0 + p) / 2: sz = a * (z0 + z1) / 2
    If e > p Then
        u0 = p - o: u1 = e - o: s0 = Sqr(Abs(r * r - u0 * u0)): s1 = Sqr(Abs(r * r - u1 * u1))
        g = (u1 * s1 - u0 * s0 + r * r * (ArcSin(u1 / r) - ArcSin(u0 / r))) / 2
        a = a + g - z0 * (u1 - u0): sy = sy + (s0 ^ 3 - s1 ^ 3) / 3 + o * g - z0 * (e * e - p * p) / 2
        sz = sz + (r * r * (u1 - u0) - (u1 ^ 3 - u0 ^ 3) / 3 - z0 * z0 * (u1 - u0)) / 2
    End If
    If a <= 0 Then Exit Sub
    q(0) = a: q(1) = sy / a: q(2) = sz / a: q(4) = y0: q(5) = z0: q(6) = e: q(7) = z0: n = 2
    If y1 < yb - 0.000001 Then q(4 + 2 * n) = y1: q(5 + 2 * n) = IIf(y1 <= ya, z1, Sqr(Abs(r * r - (y1 - o) ^ 2))): n = n + 1
    If ya > y0 + 0.000001 And ya < y1 - 0.000001 Then q(4 + 2 * n) = ya: q(5 + 2 * n) = z1: n = n + 1
    q(4 + 2 * n) = y0: q(5 + 2 * n) = z1: If ya < y0 Then q(5 + 2 * n) = Sqr(Abs(r * r - (y0 - o) ^ 2))
    q(3) = n + 1
End Sub

Private Function ArcSin(ByVal x As Double) As Double
    If x >= 0.999999999999 Then ArcSin = M_PI / 2 Else ArcSin = Atn(x / Sqr(1 - x * x))
End Function

' cell borders of one axis from -h to h: faces, hoop axes and at most sz between them
Private Function CutLine(ByVal h As Double, ByVal t As Double, ByVal hole As Boolean, ByVal sz As Double) As Double()
    Dim q As Variant, o() As Double, n As Long, i As Long, j As Long, m As Long
    If hole Then
        q = Array(-h, -(h - s_cov), -(h - t + s_cov), -(h - t), h - t, h - t + s_cov, h - s_cov, h)
    Else
        q = Array(-h, -(h - s_cov), h - s_cov, h)
    End If
    ReDim o(0 To 2000)
    For i = 0 To UBound(q) - 1
        m = -Int(-((q(i + 1) - q(i)) / sz - 0.000000001))
        If m < 1 Then m = 1
        For j = 0 To m - 1: o(n) = q(i) + (q(i + 1) - q(i)) * j / m: n = n + 1: Next j
    Next i
    o(n) = q(UBound(q))
    ReDim Preserve o(0 To n)
    CutLine = o
End Function

Private Function SectArea(ByVal sec As String) As Double
    Dim v As Variant, sh As String
    sh = TxtOf(sec, "SHAPE"): v = ListOf(sec, "vSIZE")
    Select Case sh
        Case "SR": SectArea = M_PI * Val(v(0)) ^ 2 / 4
        Case "SB": SectArea = Val(v(0)) * Val(v(1))
        Case "STRK": SectArea = (Val(v(1)) - Val(v(0))) * Val(v(0)) + M_PI * Val(v(0)) ^ 2 / 4     ' oval: Boy, En; round ends on the En side
        Case "B": SectArea = Val(v(0)) * Val(v(1)) - (Val(v(0)) - Val(v(3)) - Val(v(5))) * (Val(v(1)) - 2 * Val(v(2)))
        Case "UDT": SectArea = Val(v(3)) * (Val(v(0)) - Val(v(4))) + (Val(v(1)) + Val(v(2)) + Val(v(3))) * Val(v(4))
        Case Else: Err.Raise vbObjectError + 51, , "The area of section shape " & sh & " is not known."
    End Select
End Function

' bending factors of a column: of its elements (db/ESSF, all equal), else of its section (db/SECF)
Private Sub ColumnFactors(ByVal i As Long, els As Object)
    Dim k As Variant, r As String, n As Long
    For Each k In els
        r = "": If m_bt("ESSF").Exists(k) Then r = m_bt("ESSF")(k)
        n = n + 1
        If n = 1 Then m_cf(i) = r
        If r <> m_cf(i) Then Err.Raise vbObjectError + 51, , "Column " & i & " of P" & m_pier & ": its elements have different stiffness factors (db/ESSF)."
    Next k
    If m_cf(i) <> "" Or m_bt("SECF").Exists(m_cs(i)) Then Exit Sub
    If Not m_hasEssf Then Err.Raise vbObjectError + 38, , "The bridge model was read without the stiffness factors of the elements (ESSF.json is missing) and the column section has none: run step 1 again."
    Warn "Column " & i & " of P" & m_pier & " has no stiffness factor in the bridge model: the push takes the uncracked section above the hinge."
End Sub

Private Function ColourRec(ByVal w As String, ByVal f As String) As String
    Dim a As Variant, c As Variant
    a = Split(w, ","): c = Split(f, ",")
    ColourRec = "{""W_R"":" & a(0) & ",""W_G"":" & a(1) & ",""W_B"":" & a(2) & ",""HF_R"":" & c(0) & ",""HF_G"":" & c(1) & ",""HF_B"":" & c(2) & ",""HE_R"":" & a(0) & ",""HE_G"":" & a(1) & ",""HE_B"":" & a(2) & ",""bBLEMD"":false,""FACT"":0.5}"
End Function

' sections, thicknesses, materials, stiffness factors, colours (owner 2026-12-25) and groups of what the model uses
Private Sub SectionTables(col As Object)
    Dim k As Variant, v As Variant, sc As Object, mt As Object, th As Object, b As Long, r As String, kz As Object, all As Object, i As Long, g As Variant, nd As Object, x As Variant, p As Long
    stage = "SectionTables " & m_dir
    Set sc = CreateObject("Scripting.Dictionary"): Set mt = CreateObject("Scripting.Dictionary"): Set th = CreateObject("Scripting.Dictionary"): Set kz = CreateObject("Scripting.Dictionary"): Set all = CreateObject("Scripting.Dictionary")
    For Each k In m_e.Keys
        v = m_e(k): mt(v(1)) = 1
        If v(0) = "BEAM" Then sc(v(2)) = 1 Else th(v(2)) = 1
        If v(0) = "BEAM" And Not col.Exists(k) And Not m_cap.Exists(k) Then kz(k) = 1
    Next k
    If m_ps > 0 Then sc(m_ps) = 1
    For Each k In sc.Keys
        b = IIf(k > HSEC, k - HSEC, k)
        If Not m_bt("SECT").Exists(b) Then Err.Raise vbObjectError + 51, , "Section " & b & " is not in db/SECT."
        r = m_bt("SECT")(b)
        If k > HSEC Then
            p = InStr(1, r, """SECT_NAME"":""", vbBinaryCompare) + 13: p = InStr(p, r, """", vbBinaryCompare): r = Left$(r, p - 1) & "_MAFSAL" & Mid$(r, p)
            Put1 "CO_S", CLng(k), IIf(b = m_ps, ColourRec("192,0,96", "255,90,170"), ColourRec("192,0,0", "255,60,60"))
        Else
            If m_bt("SECF").Exists(b) Then Put1 "SECF", b, m_bt("SECF")(b)
            If b = m_ps Then
                Put1 "CO_S", b, ColourRec("0,72,72", "0,192,192")
            ElseIf m_bt("CO_S").Exists(b) Then
                Put1 "CO_S", b, m_bt("CO_S")(b)
            Else
                Put1 "CO_S", b, ColourRec("150,150,150", "197,197,197")
            End If
        End If
        Put1 "SECT", CLng(k), r
    Next k
    For Each k In m_e.Keys                      ' stiffness factors per element (moment-curvature of MIDAS_KOPRU, comment 'DD1 MK'); a hinge piece takes none
        If m_e(k)(2) < HSEC Then
            If col.Exists(k) Then
                If m_cf(col(k)) <> "" Then Put1 "ESSF", CLng(k), m_cf(col(k))
            ElseIf m_bt("ESSF").Exists(k) Then
                If kz.Exists(k) Then Err.Raise vbObjectError + 51, , "Pile element " & k & " has a stiffness factor of its own (db/ESSF): not known here."
                Put1 "ESSF", CLng(k), m_bt("ESSF")(k)
            End If
        End If
    Next k
    For Each k In mt.Keys: Put1 "MATL", CLng(k), m_bt("MATL")(k): Next k
    For Each k In th.Keys
        Put1 "THIK", CLng(k), m_bt("THIK")(k)
        If m_bt("CO_T").Exists(k) Then Put1 "CO_T", CLng(k), m_bt("CO_T")(k) Else Put1 "CO_T", CLng(k), ColourRec("106,67,0", "255,192,87")
    Next k
    For Each k In m_t("IEHG").Keys: all(k) = 1: Next k
    For Each g In Array(Array("KOLON", col), Array("KAZIK", kz), Array("MAFSAL", all))
        i = i + 1: Set nd = CreateObject("Scripting.Dictionary")
        For Each k In g(1).Keys
            For Each x In m_e(k)(3): nd(x) = 1: Next x
        Next k
        Put1 "GRUP", i, "{""NAME"":""" & g(0) & """,""P_TYPE"":0,""E_LIST"":[" & JoinKeys(g(1)) & "],""N_LIST"":[" & JoinKeys(nd) & "]}"
    Next g
End Sub

Private Function ModelText() As String
    Dim i As Long, s As String
    For i = 1 To m_hn: s = s & IIf(i = 1, "", ", ") & "column " & m_hc(i) & " " & m_hw(i) & " " & Format$(m_hl(i), "0.0000") & " m": Next i
    ModelText = "P" & m_pier & " model " & m_dir & IIf(m_fixed, ", fixed base", ", " & m_head.Count & " piles on springs") & ": " & m_n.Count & " nodes, " & m_e.Count & " elements, deck " & Format$(m_deck, "0") & " kN on " & m_seat.Count & " bearings, hinges " & s & IIf(m_hz.Count > 0, ", " & m_hz.Count & " hinge elements in the piles", "")
End Function

Private Sub WriteTables(ByVal outDir As String, ByVal order As String)
    Dim t As Variant, k As Variant, b() As String, n As Long
    MakeDirs outDir
    For Each t In Split(order, ",")
        If m_t.Exists(t) Then
            ReDim b(0 To m_t(t).Count - 1): n = 0
            For Each k In m_t(t).Keys: b(n) = """" & k & """:" & m_t(t)(k): n = n + 1: Next k
            WriteUtf8NoBom outDir & "\" & t & ".json", "{""Assign"":{" & Join(b, ",") & "}}"
        End If
    Next t
End Sub

' ============================================================================
'  push: loads = nodal mass x governing mode shape, cases (push_tables.push)
' ============================================================================
' mass as the program lumps it: half of every beam, shares of the plates, typed nodal masses (0-2 = X, Y, Z)
Private Sub NodalMass(ix As Object, m() As Double)
    Dim k As Variant, v As Variant, a As Variant, w As Double, n As Long, i As Long, den As Double, p(0 To 3) As Variant
    ReDim m(1 To m_n.Count, 0 To 2)
    For Each k In m_n.Keys: n = n + 1: ix(k) = n: Next k
    For Each k In m_e.Keys
        v = m_e(k): a = v(3): n = UBound(a) + 1: den = NumOf(m_bt("MATL")(v(1)), "DEN") / G0
        For i = 0 To n - 1: p(i) = m_n(a(i)): Next i
        If v(0) = "BEAM" Then
            w = den * SectArea(m_t("SECT")(v(2))) * Sqr((p(0)(0) - p(1)(0)) ^ 2 + (p(0)(1) - p(1)(1)) ^ 2 + (p(0)(2) - p(1)(2)) ^ 2)
        Else
            w = Tri(p(0), p(1), p(2)): If n = 4 Then w = w + Tri(p(0), p(2), p(3))
            w = w * den * NumOf(m_t("THIK")(v(2)), "T_IN")
        End If
        For i = 0 To n - 1: m(ix(a(i)), 0) = m(ix(a(i)), 0) + w / n: m(ix(a(i)), 1) = m(ix(a(i)), 1) + w / n: m(ix(a(i)), 2) = m(ix(a(i)), 2) + w / n: Next i
    Next k
    For i = 1 To m_nc
        n = ix(m_top(i)): m(n, 0) = m(n, 0) + m_deck / G0 / m_nc: m(n, 1) = m(n, 1) + m_deck / G0 / m_nc
    Next i
End Sub

Private Function Tri(a As Variant, b As Variant, c As Variant) As Double
    Dim x As Double, y As Double, z As Double
    z = (b(0) - a(0)) * (c(1) - a(1)) - (b(1) - a(1)) * (c(0) - a(0)): x = (b(1) - a(1)) * (c(2) - a(2)) - (b(2) - a(2)) * (c(1) - a(1)): y = (b(2) - a(2)) * (c(0) - a(0)) - (b(0) - a(0)) * (c(2) - a(2))
    Tri = Sqr(x * x + y * y + z * z) / 2
End Function

Private Sub PushTables(ByVal modeText As String)
    Dim ix As Object, m() As Double, v As Variant, nr As Long, r As Long, nm As Long, md() As Double, cnt() As Long, i As Long, j As Long, ax As Long, q As Variant, tot As Double, L As Double, g As Double, best As Double, bi As Long, s As Double, k As Variant, f(0 To 2) As Double, u(0 To 2) As Double, it As String, nid As Object
    Dim nc As String, cs As String, n As Long, sl As Long, tg As Double, c As Variant, first As String
    stage = "PushTables " & m_dir
    If m_nstep Mod m_fac <> 0 Then Err.Raise vbObjectError + 35, , m_nstep & " steps cannot be divided by " & m_fac & ": the target would fall between two steps."
    Set ix = CreateObject("Scripting.Dictionary"): NodalMass ix, m
    v = TableData(Compact(modeText), Array("Node", "Mode", "UX", "UY", "UZ"), nr)
    For r = 1 To nr
        If IsNumeric(v(r, 1)) Then If CLng(Val(v(r, 1))) > nm Then nm = CLng(Val(v(r, 1)))
    Next r
    If nm = 0 Then Err.Raise vbObjectError + 45, , "The mode shape file has no modes."
    ReDim md(1 To nm, 1 To m_n.Count, 0 To 2): ReDim cnt(1 To nm)
    For r = 1 To nr
        If IsNumeric(v(r, 1)) And IsNumeric(v(r, 0)) Then
            If ix.Exists(CLng(Val(v(r, 0)))) Then
                i = CLng(Val(v(r, 1))): n = ix(CLng(Val(v(r, 0)))): cnt(i) = cnt(i) + 1
                For j = 0 To 2: md(i, n, j) = Val(v(r, 2 + j)): Next j
            End If
        End If
    Next r
    For i = 1 To nm
        If cnt(i) <> m_n.Count Then Err.Raise vbObjectError + 45, , "Mode " & i & " has shapes of " & cnt(i) & " nodes, the model has " & m_n.Count & "."
    Next i
    Set nid = CreateObject("Scripting.Dictionary")
    For Each k In m_n.Keys
        nid(k) = ""
        If m_seat.Exists(k) Then r = Len(m_t("CNLD")(k)): nid(k) = Mid$(m_t("CNLD")(k), 11, r - 12)
    Next k
    ' cases; P-Delta needs both GEOM_NL_TYPE 1 here and GEO_NONL_TYPE 2 in THGC-M1 (measured 2026-12-25)
    nc = """DESC"":"""",""OUTPUT_STEP"":1,""ANAL_CASE"":{""ANAL_TYPE"":1,""ANAL_METHOD"":2},""GEOM_NL_TYPE"":1,""NONL_CTRL_PARAM"":{""PERFORM_ITER"":true,""ITER_CTRL"":{""PERMIT_FAIL"":false,""MAX_ITER"":50,""NORM_CTRL"":{""DISP"":{""OPT_USE"":false},""FORCE"":{""OPT_USE"":true,""VALUE"":0.001},""ENERGY"":{""OPT_USE"":false}}," & _
         """STIFF_UPD_SCHEME"":1,""MAX_BISECT_LEVEL"":5,""SMART_BISECT"":false,""DIVERGENCE_THRESHOLD"":3,""LINE_SEARCH"":{""OPT_USE"":true,""LINE_SEARCH_OPT"":0}}},""INC_STEP"":" & m_nstep
    For Each q In Split(ORDER_P, ",")
        If q <> "CNLD" And m_t.Exists(q) Then m_t.Remove q
    Next q
    Put1 "THGC-M1", 1, "{""GEO_NONL_TYPE"":2,""INIT_LOAD_TYPE"":0,""INCREMENT_STEP"":{""NSTEP"":1,""OUT_TYPE"":0,""STEP_INC"":1},""ITER_PARAM"":{""PERMIT_FAIL"":false,""MAX_ITER"":50,""NORM_CTRL"":{""DISP"":{""OPT_USE"":true,""VALUE"":0.0001},""FORCE"":{""OPT_USE"":true,""VALUE"":0.0001},""ENERGY"":{""OPT_USE"":false}},""STIFF_UPD_SCHEME"":1" & _
        ",""ITER_BEF_UPDATE"":5,""MAX_BISECT_LEVEL"":5,""SMART_BISECT"":false,""DIVERGENCE_THRESHOLD"":3,""LINE_SEARCH"":{""OPT_USE"":true,""LINE_SEARCH_OPT"":0,""START_ITER_NO"":3,""MAX_LINE_SEARCH_ITER"":4,""LINE_SEARCH_TOL"":0.5}},""IGNORE_ELEM"":false,""SEQ_LOAD_TYPE"":1,""HINGE_OPT"":{""PSPRING_SUP"":0,""EL"":0}}"
    For Each q In Array(Array(1, "HOLD"), Array(2, "LATE"))
        Put1 "THFC", CLng(q(0)), "{""NAME"":""" & q(1) & """,""DESC"":"""",""iTYPE"":5,""GRAV"":9.806,""FUNCTYPE"":1,""iMETHOD"":0,""SCALE"":1,""aFUNCDATA"":[{""TIME"":0,""VALUE"":0},{""TIME"":1,""VALUE"":1}]}"
    Next q
    Put1 "THIS-M1", 1, "{" & nc & ",""NAME"":""ITME-G"",""INIT_METHOD"":""INIT"",""USE_INIT_LOAD"":false,""INC_CTRL"":{""INC_METHOD"":0,""SF"":1}}"
    For Each c In Array("DC", "DECK", "EV")
        If c <> "EV" Or m_t.Exists("PRES") Then sl = sl + 1: Put1 "THSL", sl, "{""THIS_LCNAME"":""ITME-G"",""SLOAD"":""" & c & """,""THIS_FUNCNAME"":""HOLD"",""ATIME"":0,""SCALE"":1}"
    Next c
    For ax = 0 To 1
        cs = Mid$("XY", ax + 1, 1): tg = IIf(ax = 0, m_tx, m_ty)
        If InStr(1, m_dir, cs, vbBinaryCompare) > 0 And InStr(1, m_dirs, cs, vbBinaryCompare) > 0 And tg > 0 Then
            tot = 0: best = -1
            For i = 1 To m_n.Count: tot = tot + m(i, ax): Next i
            For i = 1 To nm
                L = 0: g = 0
                For n = 1 To m_n.Count
                    L = L + m(n, ax) * md(i, n, ax)
                    For j = 0 To 2: g = g + m(n, j) * md(i, n, j) ^ 2: Next j
                Next n
                If g > 0 Then If L * L / g / tot > best Then best = L * L / g / tot: bi = i
            Next i
            s = 0: f(0) = 0: f(1) = 0: f(2) = 0
            For n = 1 To m_n.Count
                If Abs(md(bi, n, ax)) > Abs(s) Then s = md(bi, n, ax)
            Next n
            For Each k In m_n.Keys
                n = ix(k)
                For j = 0 To 2: u(j) = m(n, j) * md(bi, n, j) / s: f(j) = f(j) + u(j): u(j) = Round(u(j), 7): Next j
                If u(0) <> 0 Or u(1) <> 0 Or u(2) <> 0 Then      ' Civil NX refuses a load of zeros (fixed node)
                    it = nid(k)
                    nid(k) = it & IIf(it = "", "", ",") & "{""ID"":" & IIf(it = "", 0, CountOf(it, """ID"":")) + 1 & ",""LCNAME"":""PUSH-" & cs & """,""GROUP_NAME"":"""",""FX"":" & JN(u(0)) & ",""FY"":" & JN(u(1)) & ",""FZ"":" & JN(u(2)) & ",""MX"":0,""MY"":0,""MZ"":0}"
                End If
            Next k
            ' MASTER_DIR counts from 1 (1 = X, 2 = Y), against the manual (measured 2026-12-24)
            Put1 "THIS-M1", m_t("THIS-M1").Count + 1, "{" & nc & ",""NAME"":""ITME-" & cs & """,""INIT_METHOD"":""ORDER"",""SUBSEQ"":{""OPT_USE"":true,""SUBSEQ_LOAD"":0,""LCTYPE"":""TH"",""CASE"":""ITME-G""},""CUM_DVA"":true,""KEEP_LOAD"":true," & _
                """INC_CTRL"":{""INC_METHOD"":1,""DISP_CTRL"":{""CTRL_OPT"":1,""MASTER_NODE"":" & m_mast & ",""MASTER_DIR"":" & ax + 1 & ",""MAX_DISP"":" & JN(m_fac * tg) & "}}}"
            sl = sl + 1: Put1 "THSL", sl, "{""THIS_LCNAME"":""ITME-" & cs & """,""SLOAD"":""PUSH-" & cs & """,""THIS_FUNCNAME"":""LATE"",""ATIME"":0,""SCALE"":1}"
            m_info = m_info & "  " & cs & ": mode " & bi & " of " & nm & ", mass share " & Format$(best, "0.000") & ", load sums " & JN(Round(f(0), 1)) & " / " & JN(Round(f(1), 1)) & " / " & JN(Round(f(2), 1)) & " t, target " & JN(Round(tg * 1000, 2)) & " mm on step " & m_nstep \ m_fac & ", largest push " & JN(Round(m_fac * tg * 1000, 2)) & " mm" & vbCrLf
            If best < 0.5 Then Warn "Model " & m_dir & ": the governing mode in " & cs & " holds only " & Format$(best * 100, "0") & " % of the mass."
        End If
    Next ax
    If m_t("THIS-M1").Count = 1 Then Err.Raise vbObjectError + 35, , "Nothing to push in model " & m_dir & ": target or direction missing."
    m_t.Remove "CNLD"
    For Each k In nid.Keys
        If nid(k) <> "" Then Put1 "CNLD", CLng(k), "{""ITEMS"":[" & nid(k) & "]}"
    Next k
End Sub

' ============================================================================
'  results: push curve and hinges, from the .krnl files and the kept element forces
' ============================================================================
Private Function ReadResults(ByVal p As String, ByVal base As String, ByVal live As Boolean, ByVal t0 As Date) As String
    Dim c As Variant, cs As String, want As Object, k As Variant, i As Long, el As Object, ns As Long, nf As Long, n As Long, uz As Object, fc As Object, s As Long, ax As Long, cv As Long, cm As Long, out As Collection, f As String, st As Long, msg As String
    Dim du As Double, u0 As Double, rot() As Double, a As Variant, b As Variant, x As Double, hx As Long, sumN As Double, sumV As Double, nMin As Double, nMax As Double, rMax As Double, form() As Long, pf As Long, v As Variant, sec As Variant, V0 As Double, mech As Long, txt As String, tStep As Long, e As Long, o() As String
    Call NeedLimits: stage = "ReadResults " & m_dir
    Set want = CreateObject("Scripting.Dictionary"): Set el = CreateObject("Scripting.Dictionary"): Set out = New Collection
    want(m_mast) = 1
    For i = 1 To m_hn: el(m_he(i)) = 1: want(m_e(m_he(i))(3)(0)) = 1: want(m_e(m_he(i))(3)(1)) = 1: Next i
    For Each k In m_first.Keys: el(m_first(k)) = 1: want(k) = 1: want(m_e(m_first(k))(3)(1)) = 1: Next k
    out.Add "# itme=1; pier=P" & m_pier & "; model=" & m_dir & "; base=" & IIf(m_fixed, "fixed", "piles") & "; file=" & base & ".mcb; targetX=" & JN(m_tx * 1000) & "; targetY=" & JN(m_ty * 1000) & "; steps=" & m_nstep & "; factor=" & m_fac & "; date=" & Format$(Now, "yyyy-mm-dd hh:nn:ss") & "; module=" & SCRIPT_ID & " " & SCRIPT_VERSION
    out.Add RES_HEAD
    For Each c In Array("G", "X", "Y")
        If c = "G" Or (InStr(1, m_dir, c, vbBinaryCompare) > 0 And InStr(1, m_dirs, c, vbBinaryCompare) > 0 And IIf(c = "X", m_tx, m_ty) > 0) Then
            cs = "ITME-" & c: stage = "ReadResults " & m_dir & " " & cs: f = base & "_Nonlinear Time History_" & cs
            LogCheck f & ".log", CStr(c), live, t0
            Set uz = ReadKrnl(f & ".krnl", want, ns, live, t0)
            If live Then Prog "forces " & cs: FetchForces p, cs, el, ns
            Set fc = ReadForces(p & "\kuvvet_" & m_dir & "_" & cs & ".csv", el, nf)
            n = IIf(nf < ns, nf, ns)
            ax = IIf(c = "Y", 1, 0): cv = IIf(c = "Y", 2, 3): cm = IIf(c = "Y", 6, 5)
            If c = "G" Then
                If n < m_nstep Then Err.Raise vbObjectError + 45, , "The dead load case stopped at step " & n & " of " & m_nstep & "."
                u0 = 0
            Else
                ' the control point must move by the same amount in every step, in the push direction; the first step that does not is no result
                du = m_fac * IIf(c = "X", m_tx, m_ty) / m_nstep: st = n
                For s = 1 To n
                    If Abs(uz(m_mast)(ax, s) - uz(m_mast)(ax, 1) - (s - 1) * du) > 0.02 * du + 0.00001 Then st = s - 1: Exit For
                Next s
                If st < n And st < 2 Then Err.Raise vbObjectError + 45, , cs & ": the control node does not follow the set displacement (" & JN(du * 1000) & " mm per step)."
                n = st
            End If
            ReDim form(1 To m_hn): pf = 0: tStep = m_nstep \ m_fac
            For s = 1 To n
                V0 = 0
                For i = 1 To m_hn
                    a = m_e(m_he(i))(3): b = fc(m_he(i)): hx = IIf(m_hw(i) = "base", 1, 0)
                    x = Abs(uz(a(0))(4 - ax, s) - uz(a(1))(4 - ax, s)) * 1000
                    out.Add c & ";" & s & ";" & JN(uz(m_mast)(ax, s) * 1000) & ";" & m_hw(i) & m_hc(i) & ";" & JN(b(hx, 1, s)) & ";" & JN(b(1, cv, s)) & ";" & JN(b(0, cm, s)) & ";" & JN(b(1, cm, s)) & ";" & JN(x) & ";" & JN(x / 1000 / m_hl(i))
                    If m_hw(i) = "base" Then V0 = V0 + b(1, cv, s)
                    ' the hinge has formed: effective yield curvature (EK 5B) under the axial force of this step
                    If form(i) = 0 And c <> "G" Then If x / 1000 / m_hl(i) >= PhiAt(ax, -b(hx, 1, s)) Then form(i) = s
                Next i
                If m_first.Count > 0 Then
                    sumN = 0: sumV = 0: nMin = 1E+30: nMax = -1E+30: rMax = 0
                    For Each k In m_first.Keys
                        e = m_first(k): b = fc(e): a = m_e(e)(3)
                        sumN = sumN + b(0, 1, s): sumV = sumV + b(0, cv, s)
                        If b(0, 1, s) < nMin Then nMin = b(0, 1, s)
                        If b(0, 1, s) > nMax Then nMax = b(0, 1, s)
                        x = Abs(uz(a(0))(4 - ax, s) - uz(a(1))(4 - ax, s)) * 1000
                        If x > rMax Then rMax = x
                        If pf = 0 And c <> "G" And x / 1000 / (m_n(a(0))(2) - m_n(a(1))(2)) > 2 * s_fy / ESTEEL / (PileDia() / 1.2) Then pf = s
                    Next k
                    out.Add c & ";" & s & ";" & JN(uz(m_mast)(ax, s) * 1000) & ";piles;" & JN(sumN) & ";" & JN(sumV) & ";" & JN(nMin) & ";" & JN(nMax) & ";" & JN(rMax) & ";"
                End If
                If c <> "G" And (s = tStep Or s = n) Then txt = txt & "  " & cs & " step " & s & IIf(s = tStep, " (target)", " (last)") & ": " & Format$(uz(m_mast)(ax, s) * 1000, "0.0") & " mm, base shear " & Format$(Abs(V0), "0") & " kN" & vbCrLf
            Next s
            If c <> "G" Then
                mech = 0
                For i = 1 To m_hn
                    If form(i) = 0 Then mech = 0: Exit For
                    If form(i) > mech Then mech = form(i)
                Next i
                txt = txt & "  " & cs & ": " & n & " of " & m_nstep & " steps; " & IIf(mech > 0, "all column hinges formed at step " & mech, "no mechanism of the columns up to the last step") & "." & vbCrLf
                If n < tStep Then Warn "Model " & m_dir & " " & cs & " stops at step " & n & ", before the target (step " & tStep & ")."
                If n < m_nstep And n >= tStep Then Warn "Model " & m_dir & " " & cs & " stops at step " & n & " of " & m_nstep & ": the last step is taken as the end of the curve."
                If pf > 0 Then If mech = 0 Or pf < mech Then Warn "Model " & m_dir & " " & cs & ": pile heads pass first yield (about) at step " & pf & ", before all column hinges have formed: this is no mechanism of the columns."
            End If
        End If
    Next c
    ReDim o(1 To out.Count)
    i = 0
    For Each k In out: i = i + 1: o(i) = k: Next k
    WriteUtf8NoBom p & "\itme_" & m_dir & ".csv", Join(o, vbLf) & vbLf
    ReadResults = txt & "  " & p & "\itme_" & m_dir & ".csv: " & out.Count - 2 & " rows" & vbCrLf
End Function

Private Function PileDia() As Double
    PileDia = Val(ListOf(m_bt("SECT")(m_ps), "vSIZE")(0))
End Function

' doc/ANAL answers success when a case fails: the solver log tells. A push may end early (2195, no convergence), nothing else may
Private Sub LogCheck(ByVal fn As String, ByVal c As String, ByVal live As Boolean, ByVal t0 As Date)
    Dim s As String, p As Long, e As Long
    If Not HasFile(fn) Then
        If live Then Err.Raise vbObjectError + 45, , "No solver log " & fn & " (did the analysis run?)."
        Warn "No solver log " & fn & ": not checked.": Exit Sub
    End If
    If live Then If FileTime(fn) < t0 Then Err.Raise vbObjectError + 45, , fn & " is older than the last push: run step 3 again."
    s = ReadUtf8(fn): p = InStr(1, s, "ERROR [", vbTextCompare)
    Do While p > 0
        If c = "G" Or Mid$(s, p + 7, 4) <> "2195" Then
            e = InStr(p, s, vbLf): If e = 0 Or e > p + 300 Then e = p + 300
            Err.Raise vbObjectError + 45, , "The solver stopped: " & Trim$(Replace(Mid$(s, p, e - p), vbCr, "")) & " (" & fn & ")."
        End If
        p = InStr(p + 7, s, "ERROR [", vbTextCompare)
    Loop
End Sub

' displacements of the wanted nodes, node -> (0 to 5, 1 to steps); layout of the file: tools/kinematic/measure/nx_files.py. The step
' count comes from the file: a run that stopped early has fewer
Private Function ReadKrnl(ByVal fn As String, want As Object, ByRef ns As Long, ByVal live As Boolean, ByVal t0 As Date) As Object
    Dim ff As Integer, h() As Long, a As Long, u As Long, n As Long, c(0 To 1) As Long, ids() As Long, ofs() As Long, rec(0 To 7) As Long, v() As Double, w() As Double, ix As Object, d As Object, k As Variant, i As Long, j As Long, st As Long, sz As Double, em As String
    If Not HasFile(fn) Then Err.Raise vbObjectError + 45, , "No result file " & fn & "."
    If live Then If FileTime(fn) < t0 Then Err.Raise vbObjectError + 45, , fn & " is older than the last push: run step 3 again."
    Set d = CreateObject("Scripting.Dictionary"): Set ix = CreateObject("Scripting.Dictionary")
    ff = FreeFile
    Open OpenPath(fn) For Binary Access Read Shared As #ff
    On Error GoTo Fail
    sz = LOF(ff): ReDim h(0 To 49)
    Get #ff, 5, h
    a = Off64(h, 2, sz): u = Off64(h, 24, sz)
    Get #ff, a + 5, n
    Get #ff, u + 5, c
    ns = c(0)
    If n < 1 Or ns < 1 Or c(1) < 1 Or a + 12 + 12# * n > sz Or u + 12 + 8# * ns * c(1) > sz Then Err.Raise vbObjectError + 45, , "its layout is not the known one (" & n & " nodes, " & ns & " steps, " & c(1) & " values per step)"
    If ns > m_nstep Then Err.Raise vbObjectError + 45, , "it holds " & ns & " steps, at most " & m_nstep & " expected"
    ReDim ids(0 To n - 1): ReDim ofs(0 To 2 * n - 1): ReDim v(1 To ns)
    Get #ff, a + 13, ids
    Get #ff, a + 13 + 4 * n, ofs
    For i = 0 To n - 1: ix(ids(i)) = i: Next i
    For Each k In want.Keys
        If Not ix.Exists(k) Then Err.Raise vbObjectError + 45, , "node " & k & " is not in it"
        Get #ff, Off64(ofs, ix(k), sz) + 1, rec
        ReDim w(0 To 5, 1 To ns)
        For j = 0 To 5
            If rec(2 + j) < 0 Or rec(2 + j) >= c(1) Then Err.Raise vbObjectError + 45, , "node " & k & " has no place in the value list"
            Get #ff, u + 13 + 8 * ns * rec(2 + j), v
            For st = 1 To ns: w(j, st) = v(st): Next st
        Next j
        d(k) = w
    Next k
    Close #ff
    Set ReadKrnl = d
    Exit Function
Fail:
    em = Err.Description
    Close #ff
    On Error GoTo 0
    Err.Raise vbObjectError + 45, , "The result file " & fn & " does not fit the model: " & em & "."
End Function

' forces of the wanted elements at both ends and every step, one element per call (more give no rows), kept as a file for step 4 without Civil NX
Private Sub FetchForces(ByVal p As String, ByVal cs As String, el As Object, ByVal ns As Long)
    Dim k As Variant, resp As String, a As Long, r As Variant, i As Long, x As Variant, n(0 To 1) As Long, j As Long, s As String
    s = "# itme_kuvvet=1; model=" & m_dir & "; case=" & cs & "; date=" & Format$(Now, "yyyy-mm-dd hh:nn:ss") & vbLf & KUV_HEAD & vbLf
    For Each k In el.Keys
        If Not PostTable("{""Argument"":{""TEXT_TYPE"":""TH_BEAMFORCE"",""UNIT"":{""FORCE"":""kN"",""DIST"":""M""},""STYLES"":{""FORMAT"":""Fixed"",""PLACE"":6},""NODE_ELEMS"":{""KEYS"":[" & k & "]},""PARTS"":[""PartI"",""PartJ""],""TH_CASE_NAME"":[" & QS(cs) & "],""STEP"":{""FROM"":1,""TO"":" & ns & ",""STEPS"":1}}}", resp, "post/TEXT") Then Err.Raise vbObjectError + 45, , "Forces of element " & k & ", " & cs & ": " & Left$(resp, 300)
        resp = Compact(resp): a = InStr(1, resp, """DATA"":[[", vbBinaryCompare)
        If a = 0 Then Err.Raise vbObjectError + 45, , "No forces of element " & k & ", " & cs & "."
        r = Split(Mid$(resp, a + 9, InStr(a, resp, "]]", vbBinaryCompare) - a - 9), "],["): n(0) = 0: n(1) = 0
        For i = 0 To UBound(r)
            x = Split(Mid$(r(i), 2, Len(r(i)) - 2), """,""")
            If CLng(Val(x(1))) <> k Then Err.Raise vbObjectError + 45, , "Forces of element " & x(1) & " came back for " & k & "."
            j = IIf(Left$(x(4), 1) = "I", 0, 1): n(j) = n(j) + 1
            s = s & k & ";" & IIf(j = 0, "I", "J") & ";" & n(j) & ";" & JN(Val(x(5))) & ";" & JN(Val(x(6))) & ";" & JN(Val(x(7))) & ";" & JN(Val(x(8))) & ";" & JN(Val(x(9))) & ";" & JN(Val(x(10))) & vbLf
        Next i
        If n(0) <> n(1) Then Err.Raise vbObjectError + 45, , "Element " & k & ", " & cs & ": " & n(0) & " steps at end I, " & n(1) & " at end J."
    Next k
    WriteUtf8NoBom p & "\kuvvet_" & m_dir & "_" & cs & ".csv", s
End Sub

' element -> (end 0 = I / 1 = J, 1 to 6 = N Vy Vz T My Mz, 1 to steps); nf = steps that every element has
Private Function ReadForces(ByVal fn As String, el As Object, ByRef nf As Long) As Object
    Dim ln As Variant, i As Long, c As Variant, d As Object, w() As Double, k As Variant, j As Long, cn As Object, cur As Long
    If Not HasFile(fn) Then Err.Raise vbObjectError + 45, , "No element forces (" & fn & ")."
    ln = Split(Replace(ReadUtf8(fn), vbCr, ""), vbLf): Set d = CreateObject("Scripting.Dictionary"): Set cn = CreateObject("Scripting.Dictionary")
    If ln(1) <> KUV_HEAD Then Err.Raise vbObjectError + 45, , fn & ": unknown header."
    For i = 2 To UBound(ln)
        c = Split(ln(i), ";")
        If UBound(c) = 8 Then
            If CLng(c(0)) <> cur Then
                If cur <> 0 Then d(cur) = w
                cur = CLng(c(0)): ReDim w(0 To 1, 1 To 6, 1 To m_nstep)
                If d.Exists(cur) Then Err.Raise vbObjectError + 45, , fn & ": element " & cur & " stands in two places."
            End If
            If CLng(c(2)) > m_nstep Then Err.Raise vbObjectError + 45, , fn & ": step " & c(2) & " of element " & cur & "."
            For j = 1 To 6: w(IIf(c(1) = "I", 0, 1), j, CLng(c(2))) = Val(c(2 + j)): Next j
            If CLng(c(2)) > cn(cur) Then cn(cur) = CLng(c(2))
        End If
    Next i
    If cur <> 0 Then d(cur) = w
    nf = m_nstep
    For Each k In el.Keys
        If Not d.Exists(k) Then Err.Raise vbObjectError + 45, , fn & " has no forces of element " & k & "."
        If cn(k) < nf Then nf = cn(k)
    Next k
    Set ReadForces = d
End Function

' ============================================================================
'  limits of the column hinge: moment-curvature (TKDY EK 5B) with the fibers and laws of the push hinge
' ============================================================================
' fibers of one bending direction (0 = along the bridge, 1 = across), those at one height put together
Private Sub Strips(ByVal ax As Long)
    Dim b() As String, i As Long, m As Long, x As Double, k As Variant, d As Object, v As Variant
    v = ListOf(m_sec, "vSIZE"): Set d = CreateObject("Scripting.Dictionary"): q_bp = 0: q_bn = 0
    b = Split(ColumnFibers(m_sec), "{""FIBR_BASE_KEY"":")
    For i = 1 To UBound(b)
        m = CLng(NumAfter(b(i), 1, """FIBER_MATL_ID"":")): x = NumAfter(b(i), 1, IIf(ax = 0, """CENTER_Z"":", """CENTER_Y"":"))
        k = m & "|" & Format$(x * 1000000#, "0")
        d(k) = d(k) + NumAfter(b(i), 1, """AREA"":")
        If m = 0 And x > q_bp Then q_bp = x
        If m = 0 And x < q_bn Then q_bn = x
    Next i
    q_n = d.Count: ReDim q_x(1 To q_n): ReDim q_a(1 To q_n): ReDim q_m(1 To q_n): i = 0
    For Each k In d.Keys: i = i + 1: q_m(i) = CLng(Split(k, "|")(0)): q_x(i) = CDbl(Split(k, "|")(1)) / 1000000#: q_a(i) = d(k): Next k
    If TxtOf(m_sec, "SHAPE") = "SR" Then q_c = Val(v(0)) / 2 - s_cov Else q_c = Val(v(ax)) / 2 - s_cov
    q_r1 = s_ec / (s_ec - s_fco / 0.002): q_r2 = s_ec / (s_ec - s_fcc / s_ecc)
End Sub

' axial force (compression +) and moment of the section at strain e0 in the middle and curvature k
Private Function AxialOf(ByVal e0 As Double, ByVal k As Double, Optional ByRef mo As Double) As Double
    Dim i As Long, e As Double, f As Double, a As Double, x As Double, n As Double
    mo = 0
    For i = 1 To q_n
        e = e0 + k * q_x(i): f = 0
        If q_m(i) = 0 Then
            a = Abs(e)
            If a <= s_fy / ESTEEL Then
                f = ESTEEL * a
            ElseIf a <= 0.008 Then
                f = s_fy
            ElseIf a <= 0.08 + 0.000000000001 Then
                f = s_fu - (s_fu - s_fy) * ((0.08 - a) / 0.072) ^ 2
            End If
            If e < 0 Then f = -f
        ElseIf e > 0 Then
            If q_m(i) = 1 Then
                If e <= 0.08 Then x = e / 0.002: f = s_fco * x * q_r1 / (q_r1 - 1 + x ^ q_r1)
            Else
                If e <= s_ecu + 0.000000000001 Then x = e / s_ecc: f = s_fcc * x * q_r2 / (q_r2 - 1 + x ^ q_r2)
            End If
        End If
        f = f * q_a(i): n = n + f: mo = mo + f * q_x(i)
    Next i
    AxialOf = n
End Function

' strain in the middle that holds one edge at its limit: 1 tension bar at yield, 2 compression bar at yield, 3 core edge at ecu, 4 tension bar at 0.08
Private Function EdgeE0(ByVal md As Long, ByVal k As Double) As Double
    Select Case md
        Case 1: EdgeE0 = -s_fy / ESTEEL - k * q_bn
        Case 2: EdgeE0 = s_fy / ESTEEL - k * q_bp
        Case 3: EdgeE0 = s_ecu - k * q_c
        Case Else: EdgeE0 = -0.08 - k * q_bn
    End Select
End Function

' curvature at which that edge is at its limit under axial force n; 0 = the opposite edge comes first or never.
' The search ends at the curvature with both edges at their limits (km): past it bars break or the core is crushed and N turns back
Private Function EdgeK(ByVal md As Long, ByVal n As Double) As Double
    Dim lo As Double, hi As Double, k As Double, g As Double, i As Long, km As Double
    g = IIf(md = 1 Or md = 4, 1, -1)
    If md <= 2 Then km = 2 * s_fy / ESTEEL / (q_bp - q_bn) Else km = (s_ecu + 0.08) / (q_c - q_bn)
    If g * (AxialOf(EdgeE0(md, 0), 0) - n) >= 0 Then Exit Function
    hi = IIf(km < 0.0002, km, 0.0002)
    Do While g * (AxialOf(EdgeE0(md, hi), hi) - n) < 0
        If hi >= km Then Exit Function
        lo = hi: hi = hi * 1.3: If hi > km Then hi = km
    Loop
    For i = 1 To 50
        k = (lo + hi) / 2
        If g * (AxialOf(EdgeE0(md, k), k) - n) < 0 Then lo = k Else hi = k
    Next i
    EdgeK = (lo + hi) / 2
End Function

Private Function MomentAt(ByVal n As Double, ByVal k As Double) As Double
    Dim lo As Double, hi As Double, e As Double, i As Long, m As Double
    lo = EdgeE0(4, k): hi = EdgeE0(3, k)
    For i = 1 To 45
        e = (lo + hi) / 2
        If AxialOf(e, k, m) < n Then lo = e Else hi = e
    Next i
    MomentAt = m
End Function

' first yield (py, my), largest curvature pu and the line pair with equal areas between them (pe, me: effective yield, 5B.1.5); crv = points of the curve
Private Sub SectionAt(ByVal n As Double, ByRef pe As Double, ByRef me1 As Double, ByRef pu As Double, Optional ByRef crv As Variant)
    Const NP As Long = 80
    Dim py As Double, my As Double, a As Double, i As Long, m0 As Double, m1 As Double, x As Double, k As Double
    py = EdgeK(1, n): x = EdgeK(2, n): If x > 0 And (py = 0 Or x < py) Then py = x
    pu = EdgeK(3, n): x = EdgeK(4, n): If x > 0 And (pu = 0 Or x < pu) Then pu = x
    If py <= 0 Or pu <= py Then Err.Raise vbObjectError + 52, , "Moment-curvature: no yield before the largest curvature at N = " & Format$(n, "0") & " kN."
    my = MomentAt(n, py): m0 = my
    If Not IsMissing(crv) Then
        ReDim crv(1 To 101, 1 To 2)
        For i = 0 To 20: k = py * i / 20: crv(i + 1, 1) = k * 1000: If i > 0 Then crv(i + 1, 2) = MomentAt(n, k) Else crv(i + 1, 2) = 0
        Next i
    End If
    For i = 1 To NP
        k = py + (pu - py) * i / NP: m1 = MomentAt(n, k): a = a + (m0 + m1) / 2 * (pu - py) / NP: m0 = m1
        If Not IsMissing(crv) Then crv(21 + i, 1) = k * 1000: crv(21 + i, 2) = m1
    Next i
    x = pu ^ 2 - py ^ 2 - 2 * a * py / my
    If x < 0 Then Err.Raise vbObjectError + 52, , "Moment-curvature: no line pair with equal areas at N = " & Format$(n, "0") & " kN."
    pe = pu - Sqr(x): me1 = my / py * pe
End Sub

' 12 axial forces and the two ends, both directions; once per run
Private Sub NeedLimits()
    Dim ax As Long, i As Long, c As Double, t As Double, f As Variant, m As Double
    If q_ok Then Exit Sub
    stage = "NeedLimits"
    f = Array(0, 0.025, 0.05, 0.075, 0.1, 0.125, 0.15, 0.2, 0.25, 0.3, 0.4)
    For ax = 0 To 1
        Strips ax
        If ax = 0 Then
            c = AxialOf(s_ecu, 0): t = m_nb * M_PI * s_db ^ 2 / 4 * s_fy
            l_n(1) = -t: l_n(14) = c: l_n(2) = Round(-0.4 * t / 100) * 100
            For i = 0 To 10: l_n(3 + i) = Round(f(i) * c / 100) * 100: Next i
        End If
        For i = 2 To 13: SectionAt l_n(i), l_fy(ax, i), m, l_fu(ax, i): Next i
    Next ax
    q_ok = True
End Sub

' effective yield curvature under axial force n (compression +), linear between the 14 rows as on the page
Private Function PhiAt(ByVal ax As Long, ByVal n As Double) As Double
    Dim i As Long
    If n < l_n(1) Or n > l_n(14) Then Err.Raise vbObjectError + 52, , "Axial force " & Format$(n, "0") & " kN is outside the section: " & Format$(l_n(1), "0") & " to " & Format$(l_n(14), "0") & " kN."
    For i = 1 To 13: If n <= l_n(i + 1) Then Exit For
    Next i
    PhiAt = l_fy(ax, i) + (n - l_n(i)) * (l_fy(ax, i + 1) - l_fy(ax, i)) / (l_n(i + 1) - l_n(i))
End Function

' ============================================================================
'  pages of 9'6 (cells: tools/staging/pier_push/PAGES_9_6.md)
' ============================================================================
' section of the sheet as a record of the bridge model: the pages can be written again from the result files alone
Private Function SheetSection() As String
    Dim b As Double, h As Double, t As Double, tp As String
    b = Num(NmRange(ThisWorkbook, "OA_EN").Value, "OA_EN"): tp = UCase$(CellTxt(NmRange(ThisWorkbook, "OA_TIP").Value))
    If Left$(tp, 2) = "DA" Then SheetSection = "{""SHAPE"":""SR"",""vSIZE"":[" & JN(b) & "]}": Exit Function
    h = Num(NmRange(ThisWorkbook, "OA_BOY").Value, "OA_BOY")
    If tp = "DIKDORTGEN" Then SheetSection = "{""SHAPE"":""SB"",""vSIZE"":[" & JN(h) & "," & JN(b) & "]}": Exit Function
    If tp <> "OVAL" And tp <> "KUTU" Then Err.Raise vbObjectError + 50, , "INPUT: column type '" & tp & "' is not known (KUTU, DIKDORTGEN, OVAL, DAIRESEL)."
    If tp = "OVAL" Then SheetSection = "{""SHAPE"":""STRK"",""vSIZE"":[" & JN(h) & "," & JN(b) & "]}": Exit Function
    t = Num(NmRange(ThisWorkbook, "OA_KALINLIK").Value, "OA_KALINLIK")
    SheetSection = "{""SHAPE"":""B"",""vSIZE"":[" & JN(h) & "," & JN(b) & "," & JN(t) & "," & JN(t) & "," & JN(b - t) & "," & JN(t) & "]}"
End Function

' top of a row on the scale of the charts: away from 100 % zoom Excel counts charts and rows differently, so the chart itself is moved to find it
Private Function ChartTop(o As Object, ByVal rw As Long) As Double
    Dim lo As Double, hi As Double, i As Long
    lo = 0.9 * o.Parent.Rows(rw).Top: hi = lo / 0.9 * 1.1
    For i = 1 To 16
        o.Top = (lo + hi) / 2
        If o.TopLeftCell.Row < rw Then lo = (lo + hi) / 2 Else hi = (lo + hi) / 2
    Next i
    ChartTop = hi
End Function

' drawings of the section on the material and the shear page: ITME_KUTU_... for the box, ITME_OVAL_... for the oval, ITME_DIKD_... for the solid rectangle; an older 9'6 has none of them
Private Sub SectionPictures()
    Dim n As Worksheet, s As Object, tp As String
    tp = TxtOf(SheetSection(), "SHAPE")
    For Each n In ThisWorkbook.Worksheets
        If n.Name = "M_DORTGEN" Or n.Name = "2_KESME_DIGER" Or n.Name = "2_KESME_KUTU" Then        ' the shear sheet has its new name since the 3-page layout
            If n.ProtectDrawingObjects Then n.Unprotect
            For Each s In n.Shapes
                If Left$(s.Name, 10) = "ITME_KUTU_" Then s.Visible = (tp <> "STRK" And tp <> "SB")
                If Left$(s.Name, 10) = "ITME_OVAL_" Then s.Visible = (tp = "STRK")
                If Left$(s.Name, 10) = "ITME_DIKD_" Then s.Visible = (tp = "SB")
            Next s
        End If
    Next n
End Sub

' numbers of one list of a fiber record
Private Function PtsOf(ByVal rec As String, ByVal key As String) As Variant
    Dim i As Long
    i = InStr(1, rec, """" & key & """:[", vbBinaryCompare) + Len(key) + 4
    PtsOf = Split(Mid$(rec, i, InStr(i, rec, "]", vbBinaryCompare) - i), ",")
End Function

Private Function SvgLine(ByVal x1 As Double, ByVal y1 As Double, ByVal x2 As Double, ByVal y2 As Double, ByVal more As String) As String
    SvgLine = "<line x1=""" & JN(Round(x1, 1)) & """ y1=""" & JN(Round(y1, 1)) & """ x2=""" & JN(Round(x2, 1)) & """ y2=""" & JN(Round(y2, 1)) & """ stroke=""#000000"" " & more & "/>"
End Function

Private Function SvgText(ByVal x As Double, ByVal y As Double, ByVal fs As Double, ByVal more As String, ByVal t As String) As String
    SvgText = "<text x=""" & JN(Round(x, 1)) & """ y=""" & JN(Round(y, 1)) & """ font-family=""Cambria"" font-size=""" & JN(Round(fs, 1)) & """ fill=""#000000"" " & more & ">" & t & "</text>"
End Function

' fiber section of the push hinge on the 4th material page, as on the pile hinge page of the abutments (owner 2026-12-29): the very fibers of ColumnFibers,
' cover grey, core blue, bars red; numbers and areas in the table below. The page of the other column type is emptied. An older 9'6 has no such page
Private Sub FiberPicture(ByVal folder As String)
    Dim nm As Variant, q As Range, r As Range, w As Worksheet, o As Object, b() As String, t() As String, i As Long, j As Long, m As Long, k As Long, n(0 To 2) As Long, a(0 To 2) As Double, py As Variant, pz As Variant, f As String
    Dim hy As Double, hz As Double, sc As Double, x0 As Double, y0 As Double, x As Double, y As Double, d As Double, bd(0 To 2) As Double, px(0 To 2) As Double, pq(0 To 2) As Double, sh As String, v As Variant, lx As Double, wd As Double, ht As Double, g As Double, bx As Double, bz As Double, tx As String, fs As Double
    stage = "FiberPicture": sh = TxtOf(m_sec, "SHAPE")
    For Each nm In Array("DORTGEN", "DAIRESEL")
        Set q = Nothing
        On Error Resume Next
        Set q = ThisWorkbook.Names("M_ITME_LIF_" & nm).RefersToRange
        On Error GoTo 0
        If Not q Is Nothing Then
            If q.Worksheet.ProtectContents Or q.Worksheet.ProtectDrawingObjects Then q.Worksheet.Unprotect
            For i = q.Worksheet.Shapes.Count To 1 Step -1
                If q.Worksheet.Shapes(i).Name = "ITME_LIF" Then q.Worksheet.Shapes(i).Delete
            Next i
            ThisWorkbook.Names("M_ITME_LIF_" & nm & "_T").RefersToRange.ClearContents
            If (nm = "DAIRESEL") = (sh = "SR") Then Set r = q: f = CStr(nm)
        End If
    Next nm
    If r Is Nothing Then Exit Sub
    Set w = r.Worksheet: b = Split(ColumnFibers(m_sec), "{""FIBR_BASE_KEY"":"): v = ListOf(m_sec, "vSIZE")
    hz = Val(v(0)) / 2: hy = hz: If sh <> "SR" Then hy = Val(v(1)) / 2
    sc = 810 / (2 * IIf(hy > hz, hy, hz)): x0 = 130 + hy * sc: y0 = 10 + hz * sc
    fs = 30 * (r.Width / 1430) / ((r.Height - 8) / (2 * hz * sc + 130)): If fs < 30 Then fs = 30          ' the texts keep their printed size when the height of the range governs
    If fs > 46 Then fs = 46
    ReDim t(0 To UBound(b) + 40)
    bd(0) = -1E+30: bd(1) = -1E+30: bd(2) = 1E+30
    For i = 1 To UBound(b)
        m = CLng(NumAfter(b(i), 1, """FIBER_MATL_ID"":")): x = NumAfter(b(i), 1, """CENTER_Y"":"): y = NumAfter(b(i), 1, """CENTER_Z"":")
        n(m) = n(m) + 1: a(m) = a(m) + NumAfter(b(i), 1, """AREA"":")
        ' ends of the three lines to the texts: cover on the upper right, core at the right middle, bar on the lower right
        d = IIf(m = 1, x / hy + y / hz, IIf(m = 0, x / hy - y / hz, Abs(x / hy - 0.8) + Abs(y / hz)))
        If (m = 2 And d < bd(2) - 0.000001) Or (m < 2 And d > bd(m) + 0.000001) Then bd(m) = d: px(m) = x0 + x * sc: pq(m) = y0 - y * sc
        If m = 0 Then
            g = s_db / 2 * sc: If g < 5 Then g = 5
            t(i) = "<circle cx=""" & JN(Round(x0 + x * sc, 1)) & """ cy=""" & JN(Round(y0 - y * sc, 1)) & """ r=""" & JN(Round(g, 1)) & """ fill=""#c00000"" stroke=""#000000"" stroke-width=""1""/>"
        Else
            py = PtsOf(b(i), "POINT_Y"): pz = PtsOf(b(i), "POINT_Z"): tx = ""
            For j = 0 To UBound(py): tx = tx & JN(Round(x0 + Val(py(j)) * sc, 1)) & "," & JN(Round(y0 - Val(pz(j)) * sc, 1)) & " ": Next j
            t(i) = "<polygon points=""" & tx & """ fill=""" & IIf(m = 1, "#d9d9d9", "#9dc3e6") & """ stroke=""#404040"" stroke-width=""1""/>"
        End If
    Next i
    k = UBound(b) - n(0)            ' the bars stand last in the list: the hoop lines come between the cells and the bars
    For i = 1 To IIf(sh = "B", 2, 1)
        If i = 1 Then bx = hy - s_cov: bz = hz - s_cov Else bx = hy - Val(v(2)) + s_cov: bz = hz - Val(v(3)) + s_cov
        t(k) = t(k) & "<rect x=""" & JN(Round(x0 - bx * sc, 1)) & """ y=""" & JN(Round(y0 - bz * sc, 1)) & """ width=""" & JN(Round(2 * bx * sc, 1)) & """ height=""" & JN(Round(2 * bz * sc, 1)) & """ rx=""" & JN(Round(IIf(sh = "SR" Or sh = "STRK", bz * sc, 0), 1)) & """ fill=""none"" stroke=""#000000"" stroke-width=""4""/>"
    Next i
    j = UBound(b): lx = x0 + hy * sc + 120: wd = lx + 12.4 * fs: ht = y0 + hz * sc + 80 + 1.5 * fs
    For i = 0 To 2                  ' 0 cover, 1 core, 2 bars, from top to bottom
        m = Array(1, 2, 0)(i): y = y0 + Array(-0.7, 0, 0.7)(i) * hz * sc: If hz * sc < 5.6 * fs Then y = y0 + (i - 1) * 4 * fs
        Select Case m
            Case 1: tx = U("Kabuk betonu (sarg\u0131s\u0131z)")
            Case 2: tx = U("\u00C7ekirdek betonu (sarg\u0131l\u0131)")
            Case 0: tx = U("Boyuna donat\u0131 ") & n(0) & U("\u00D8") & JN(Round(s_db * 1000, 1))
        End Select
        j = j + 1: t(j) = SvgLine(px(m), pq(m), lx - 12, y - 4, "stroke-width=""2.5""") & SvgText(lx, y - 0.25 * fs, fs, "", tx) & SvgText(lx, y + 0.95 * fs, fs, "", n(m) & " lif")
    Next i
    y = y0 + hz * sc + 70
    j = j + 1: t(j) = SvgLine(x0 - hy * sc, y0, x0 - hy * sc, y + 14, "stroke-width=""1"" stroke-dasharray=""2 3""") & SvgLine(x0 + hy * sc, y0, x0 + hy * sc, y + 14, "stroke-width=""1"" stroke-dasharray=""2 3""") & _
        SvgLine(x0 - hy * sc, y, x0 + hy * sc, y, "stroke-width=""2.5""") & SvgText(x0, y + 1.25 * fs, fs, "text-anchor=""middle""", IIf(sh = "SR", U("\u00D8"), "") & JN(Round(2000 * hy, 0)) & " mm")
    For i = -1 To 1 Step 2: x = x0 + i * hy * sc: t(j) = t(j) & "<polygon points=""" & JN(Round(x, 1)) & "," & JN(Round(y, 1)) & " " & JN(Round(x - i * 16, 1)) & "," & JN(Round(y - 7, 1)) & " " & JN(Round(x - i * 16, 1)) & "," & JN(Round(y + 7, 1)) & """ fill=""#000000""/>": Next i
    If sh <> "SR" Then
        x = x0 - hy * sc - 55
        j = j + 1: t(j) = SvgLine(x - 14, y0 - hz * sc, x0, y0 - hz * sc, "stroke-width=""1"" stroke-dasharray=""2 3""") & SvgLine(x - 14, y0 + hz * sc, x0, y0 + hz * sc, "stroke-width=""1"" stroke-dasharray=""2 3""") & _
            SvgLine(x, y0 - hz * sc, x, y0 + hz * sc, "stroke-width=""2.5""") & SvgText(x - 14, y0, fs, "text-anchor=""middle"" transform=""rotate(-90 " & JN(Round(x - 14, 1)) & " " & JN(Round(y0, 1)) & ")""", JN(Round(2000 * hz, 0)) & " mm")
        For i = -1 To 1 Step 2: y = y0 + i * hz * sc: t(j) = t(j) & "<polygon points=""" & JN(Round(x, 1)) & "," & JN(Round(y, 1)) & " " & JN(Round(x - 7, 1)) & "," & JN(Round(y - i * 16, 1)) & " " & JN(Round(x + 7, 1)) & "," & JN(Round(y - i * 16, 1)) & """ fill=""#000000""/>": Next i
    End If
    t(0) = "<svg xmlns=""http://www.w3.org/2000/svg"" width=""" & JN(Round(wd, 0)) & """ height=""" & JN(Round(ht, 0)) & """ viewBox=""0 0 " & JN(Round(wd, 0)) & " " & JN(Round(ht, 0)) & """>"
    t(j + 1) = "</svg>": ReDim Preserve t(0 To j + 1)
    sh = folder & "\lif_kesit.svg": WriteUtf8NoBom sh, Join(t, vbLf)
    ' numbers and areas: cover, core, bars
    Set q = ThisWorkbook.Names("M_ITME_LIF_" & f & "_T").RefersToRange
    For i = 0 To 2: m = Array(1, 2, 0)(i): q.Cells(i + 1, 1).Value = n(m): q.Cells(i + 1, 4).Value = a(m): Next i
    g = r.Width / wd: If (r.Height - 8) / ht < g Then g = (r.Height - 8) / ht
    On Error Resume Next
    Set o = w.Shapes.AddPicture(sh, msoFalse, msoTrue, r.Left + (r.Width - wd * g) / 2, r.Top + (r.Height - ht * g) / 2, wd * g, ht * g)
    On Error GoTo 0
    If o Is Nothing Then
        Warn "The picture of the fiber section could not be put on " & w.Name & " (this Excel takes no .svg): " & sh
    Else
        o.Name = "ITME_LIF": o.Placement = xlMove: o.LockAspectRatio = msoFalse
        o.Width = wd * g: o.Height = ht * g: o.Left = r.Left + (r.Width - wd * g) / 2: y = ChartTop(o, r.Row) + 6: x = ChartTop(o, r.Row + r.Rows.Count) - 2: o.Top = y + (x - y - ht * g) / 2
    End If
End Sub

Private Function NewestResult(ByVal p As String, ByVal c As String) As String
    Dim a As String, b As String
    a = p & "\itme_XY.csv": b = p & "\itme_" & c & ".csv"
    If Not HasFile(a) Then a = ""
    If Not HasFile(b) Then b = ""
    NewestResult = a
    If b <> "" Then If a = "" Then NewestResult = b Else If FileTime(b) > FileTime(a) Then NewestResult = b
End Function

Private Function WritePages(ByVal p As String) As String
    Dim w As Worksheet, r As Range, c As Variant, ax As Long, f As String, i As Long, j As Long, k As Variant, n0 As Double, cnt As Long, msg As String, crv As Variant, pe As Double, m1 As Double, pu As Double, a As Variant, t As Double, o As Object, stampText As String, nm As Name, g As String, n As Long
    stage = "WritePages": Set w = ThisWorkbook.Worksheets("1_RAPOR")
    On Error Resume Next
    Set nm = ThisWorkbook.Names("M_ITME_SAYFA")
    On Error GoTo 0
    If nm Is Nothing Then WritePages = "Pages: 1_RAPOR has the old layout, nothing was written into it; the results stand in the files." & vbCrLf: Exit Function
    Call ReadTargets: Call NeedLimits: stage = "WritePages"
    If w.ProtectContents Then w.Unprotect
    SectionPictures
    FiberPicture p
    ' capacity tables
    Set r = McAnchor(w, "M_ITME_N", "BJ214:BJ238"): r.ClearContents
    r.Cells(25, 1).Value = l_n(1): r.Cells(24, 1).Value = l_n(2): r.Cells(22, 1).Value = l_n(4): r.Cells(21, 1).Value = l_n(5): r.Cells(1, 1).Value = l_n(14)
    For i = 6 To 13: r.Cells(19 - 2 * (i - 6), 1).Value = l_n(i): Next i
    For ax = 0 To 1
        If ax = 0 Then Set r = McAnchor(w, "M_ITME_FI_X", "BN214:CC218") Else Set r = McAnchor(w, "M_ITME_FI_Y", "BN255:CC259")
        For i = 0 To 11
            r.Cells(1 + 3 * (i \ 6), 1 + 3 * (i Mod 6)).Value = l_fu(ax, i + 2) * 1000: r.Cells(2 + 3 * (i \ 6), 1 + 3 * (i Mod 6)).Value = l_fy(ax, i + 2) * 1000
        Next i
    Next ax
    McAnchor(w, "M_ITME_CAP", "J96").Value = Round(s_db * 1000, 3)
    McAnchor(w, "M_ITME_EGRI", "CK220:DC340").ClearContents
    McAnchor(w, "M_ITME_DAMGA", "CK213").Value = ""
    n0 = -1
    For Each c In Array("X", "Y")
        ax = IIf(c = "X", 0, 1): f = NewestResult(p, CStr(c))
        If c = "X" Then McAnchor(w, "M_ITME_MAFSAL_X", "AK216:AY221").Columns("A:F").ClearContents Else McAnchor(w, "M_ITME_MAFSAL_Y", "AK257:AY262").Columns("A:F").ClearContents
        Set r = McAnchor(w, "M_ITME_MAFSAL_" & c, "AK216:AY221"): r.Columns("H:I").ClearContents: r.Columns("L:L").ClearContents
        McAnchor(w, "M_ITME_KUVVET_" & c, IIf(ax = 0, "AK227:BA232", "AK268:BA273")).ClearContents
        McAnchor(w, "M_ITME_UIJ_" & c, IIf(ax = 0, "AG300", "AG316")).MergeArea.ClearContents
        McAnchor(w, "M_ITME_OZET", "CK215:CX217").Rows(2 + ax).Columns("B:K").ClearContents
        If f <> "" Then
            j = OnePush(w, f, CStr(c), ax, n0, msg): cnt = cnt + j
            If j > 0 Then
                If stampText = "" Then
                    stampText = StampOf(f): g = f
                ElseIf f <> g Then
                    If Split(StampOf(f), "; ")(1) <> Split(stampText, "; ")(1) Then Warn "X was pushed on the base '" & Split(stampText, "; ")(1) & "', Y on '" & Split(StampOf(f), "; ")(1) & "'."
                    stampText = stampText & " | " & StampOf(f)
                End If
            End If
        End If
    Next c
    If cnt = 0 Then Err.Raise vbObjectError + 38, , "No push result of P" & m_pier & " in " & p & ": run step 3."
    McAnchor(w, "M_ITME_DAMGA", "CK213").Value = stampText
    ' moment-curvature under the dead load of the pier: figure, effective yield of both directions
    For ax = 1 To 0 Step -1
        Strips ax
        If ax = 1 Then SectionAt n0, pe, m1, pu Else SectionAt n0, pe, m1, pu, crv
        If ax = 0 Then Set r = McAnchor(w, "M_ITME_ME_X", "P186") Else Set r = McAnchor(w, "M_ITME_ME_Y", "S186")
        r.Value = m1
        If ax = 0 Then Set r = McAnchor(w, "M_ITME_FE_X", "P187") Else Set r = McAnchor(w, "M_ITME_FE_Y", "S187")
        r.Value = pe
    Next ax
    Set r = McAnchor(w, "M_ITME_EGRI", "CK220:DC340")
    r.Cells(1, 7).Resize(101, 2).Value = crv
    r.Cells(1, 9).Value = 0: r.Cells(1, 10).Value = 0: r.Cells(2, 9).Value = pe * 1000: r.Cells(2, 10).Value = m1: r.Cells(3, 9).Value = pu * 1000: r.Cells(3, 10).Value = m1
    McAnchor(w, "M_ITME_MFI_AD", "AG180").Value = "P = " & Format$(n0, "0") & U(" kN \u0130\u00E7in K\u00F6pr\u00FC Uzun Y\u00F6n Moment E\u011Frilik Grafi\u011Fi")
    ' the two curves take the room below the last hinge row; hinge points of empty rows leave the capacity figures
    w.Calculate
    On Error Resume Next
    Set r = McAnchor(w, "M_ITME_SATIR", "C303:W311"): Set o = w.ChartObjects("ITME_EGRI_Y")
    a = ChartTop(o, r.Row + cnt) + 8: t = (ChartTop(o, McAnchor(w, "M_ITME_ALT", "B333").Row) - 4 - a) / 2
    o.Top = a + t: o.Height = t - 3
    Set o = w.ChartObjects("ITME_EGRI_X"): o.Top = a: o.Height = t - 3
    For Each o In w.ChartObjects
        n = 0
        For i = 1 To o.Chart.FullSeriesCollection.Count
            f = "": f = o.Chart.FullSeriesCollection(i).Formula: j = InStr(1, f, "$BB$", vbBinaryCompare)
            If j > 0 Then k = CellTxt(w.Range("BB" & CLng(Val(Mid$(f, j + 4)))).Value): o.Chart.FullSeriesCollection(i).IsFiltered = (k = "" Or k = "0"): n = n + 1
        Next i
        If n > 0 Then o.Chart.Legend.Height = 13 * o.Chart.SeriesCollection.Count + 4
    Next o
    On Error GoTo 0
    WritePages = "Pages written (1_RAPOR):" & vbCrLf & msg & U("  Still by hand: target displacements, periods, and the concrete and hoop values of M_DORTGEN / M_DAIRESEL; clear the note \u00D6RNEK DE\u011EERLER in B1 when they belong to this pier.") & vbCrLf
End Function

' a fault on the pages must not hide the report of a finished push: the results stand in the files already
Private Function TryPages(ByVal p As String) As String
    On Error GoTo Fail
    TryPages = WritePages(p) & "OK"
    Exit Function
Fail:
    TryPages = "FAIL: pages of 1_RAPOR not (fully) written: " & Err.Description & " (" & stage & "). The results are in " & p & ", run step 4 again after the correction."
End Function

Private Function StampOf(ByVal f As String) As String
    Dim s As String
    s = Split(Replace(ReadUtf8(f), vbCr, ""), vbLf)(0)
    StampOf = Stamp(s, "pier") & "; " & Stamp(s, "base") & "; " & Stamp(s, "date") & "; " & Stamp(s, "file")
End Function

' one direction from its result file: hinges at the target step, forces at the mechanism (TKDY 5C.1.4.1), uij (5.6.6.3), curve. Returns the number of hinges
Private Function OnePush(w As Worksheet, ByVal f As String, ByVal c As String, ByVal ax As Long, ByRef n0 As Double, ByRef msg As String) As Long
    Dim ln As Variant, s As String, x As Variant, i As Long, k As Long, st As Long, n As Long, it As Object, v() As Double, um() As Double, nm As Variant, ord() As String, nh As Long, ts As Long, sh As Long, ns As Long
    Dim h1(1 To 6, 1 To 6) As Variant, h2(1 To 6, 1 To 2) As Variant, h3(1 To 6, 1 To 1) As Variant, fo(1 To 6, 1 To 17) As Variant, oz(1 To 1, 1 To 10) As Variant, lp As Double, rm As Double, fs As Long, q0 As Double, q1 As Double, uf As Double, uMin As Double, uMax As Double, all1 As Boolean
    Dim r As Range, cv(1 To 121, 1 To 2) As Variant, md As Long, vt As Double, vs() As Double, np As Long, g As Double, best As Double, nc As Long, ms As Long, col As Long
    s = Replace(ReadUtf8(f), vbCr, ""): ln = Split(s, vbLf)
    If Left$(ln(0), 8) <> "# itme=1" Or ln(1) <> RES_HEAD Then Err.Raise vbObjectError + 38, , f & ": unknown first lines."
    If Stamp(ln(0), "pier") <> "P" & m_pier Then Err.Raise vbObjectError + 38, , f & " belongs to " & Stamp(ln(0), "pier") & "."
    ns = CLng(Val(Stamp(ln(0), "steps"))): ts = ns \ CLng(Val(Stamp(ln(0), "factor")))
    Set it = CreateObject("Scripting.Dictionary"): ReDim v(1 To 40, 1 To ns, 1 To 4): ReDim um(1 To ns)
    For i = 2 To UBound(ln)
        x = Split(ln(i), ";")
        If UBound(x) >= 9 Then
            If x(0) = "G" And x(3) = "base1" Then n0 = -Val(x(4))
            If x(0) = c And x(3) <> "piles" Then
                If Not it.Exists(x(3)) Then it(x(3)) = it.Count + 1
                k = it(x(3)): st = CLng(x(1)): um(st) = Val(x(2)): If st > n Then n = st
                v(k, st, 1) = -Val(x(4)): v(k, st, 2) = Val(x(5)): v(k, st, 3) = Val(x(8)): v(k, st, 4) = Val(x(9))
                If Val(x(8)) > rm And Val(x(9)) > 0 Then rm = Val(x(8)): lp = Val(x(8)) / 1000 / Val(x(9))
            End If
        End If
    Next i
    If n = 0 Then Exit Function
    If Abs(Val(Stamp(ln(0), "target" & c)) - IIf(ax = 0, m_tx, m_ty) * 1000) > 0.01 Then Err.Raise vbObjectError + 38, , "The target in " & c & " is " & JN(Round(IIf(ax = 0, m_tx, m_ty) * 1000, 2)) & " mm now, the push was made for " & Stamp(ln(0), "target" & c) & " mm: push again."
    ReDim ord(1 To 40)
    For i = 1 To 20
        For Each nm In Array("base", "top")
            If it.Exists(nm & i) Then nh = nh + 1: ord(nh) = nm & i: If i > nc Then nc = i
        Next nm
    Next i
    If nh <> it.Count Or nc > 3 Then Err.Raise vbObjectError + 38, , "The pages have room for 3 columns, P" & m_pier & " has " & nc & "."
    If lp = 0 Then lp = HingeLen(Num(NmRange(ThisWorkbook, "OA_LK").Value, "OA_LK") / IIf(ax = 1 And nc > 1, 2, 1))
    sh = IIf(n < ts, n, ts): all1 = True: uMin = 1E+30
    For k = 1 To nh
        i = it(ord(k)): fs = 0: q0 = 0: uf = 0
        For st = 1 To n
            q1 = v(i, st, 4) / PhiAt(ax, v(i, st, 1))
            If q1 >= 1 Then
                fs = st: uf = um(st)
                If st > 1 Then uf = um(st - 1) + (1 - q0) / (q1 - q0) * (um(st) - um(st - 1))
                Exit For
            End If
            q0 = q1
        Next st
        If fs = 0 Then
            all1 = False
        Else
            If uf < uMin Then uMin = uf
            If uf > uMax Then uMax = uf
            If fs > ms Then ms = fs
        End If
        col = CLng(Mid$(ord(k), IIf(Left$(ord(k), 1) = "b", 5, 4)))
        h1(k, 1) = "Fiber": h1(k, 2) = col: h1(k, 3) = "K" & col & IIf(Left$(ord(k), 1) = "b", " taban", " tepe"): h1(k, 4) = ord(k): h1(k, 5) = "ITME-" & c: h1(k, 6) = sh
        h2(k, 1) = v(i, sh, 4): h2(k, 2) = lp: h3(k, 1) = v(i, sh, 1)
    Next k
    If Not all1 Then ms = n
    For k = 1 To nh
        i = it(ord(k))
        fo(k, 1) = h1(k, 2): fo(k, 2) = "Fiber": fo(k, 3) = h1(k, 3): fo(k, 4) = ord(k): fo(k, 5) = "ITME-" & c
        fo(k, 6) = -v(i, ms, 1): fo(k, 7) = ms: fo(k, 8) = IIf(ax = 0, 0, v(i, ms, 2)): fo(k, 9) = ms: fo(k, 10) = IIf(ax = 0, v(i, ms, 2), 0): fo(k, 11) = ms
    Next k
    Set r = McAnchor(w, "M_ITME_MAFSAL_" & c, "AK216:AY221")
    r.Columns("A:F").Value = h1: r.Columns("H:I").Value = h2: r.Columns("L:L").Value = h3
    McAnchor(w, "M_ITME_KUVVET_" & c, "AK227:BA232").Value = fo
    McAnchor(w, "M_ITME_UIJ_" & c, "AG300").Value = IIf(uMin < 1E+30, uMin, um(n)) / 1000
    ' summary: base of the column with the largest shear
    oz(1, 1) = IIf(n >= ts, 1, 0): If uMin < 1E+30 Then oz(1, 2) = uMin / 1000
    If all1 Then oz(1, 3) = uMax / 1000
    oz(1, 4) = um(n) / 1000: oz(1, 8) = IIf(all1, 1, 0): oz(1, 9) = n: oz(1, 10) = lp: best = -1
    For k = 1 To nc
        If it.Exists("base" & k) Then
            i = it("base" & k)
            If oz(1, 5) < Abs(v(i, sh, 2)) Or IsEmpty(oz(1, 5)) Then oz(1, 5) = Abs(v(i, sh, 2))
            If Abs(v(i, ms, 2)) > best Then best = Abs(v(i, ms, 2)): oz(1, 6) = best: oz(1, 7) = v(i, ms, 1)
        End If
    Next k
    McAnchor(w, "M_ITME_OZET", "CK215:CX217").Rows(2 + ax).Columns("B:K").Value = oz
    ' push curve: shear of all column bases; the figure ends at the largest shear, not before the target step (owner 2026-12-29), the result file keeps every step
    ReDim vs(1 To n): np = 1
    For st = 1 To n
        For k = 1 To nc: If it.Exists("base" & k) Then vs(st) = vs(st) + v(it("base" & k), st, 2)
        Next k
        vs(st) = Abs(vs(st)): If vs(st) > vs(np) Then np = st
    Next st
    If np < sh Then np = sh
    Set r = McAnchor(w, "M_ITME_EGRI", "CK220:DC340"): md = -Int(-np / 120): cv(1, 1) = 0: cv(1, 2) = 0: i = 1: g = 0
    For st = 1 To n
        vt = vs(st)
        If uMin < 1E+30 And um(st) >= uMin And IsEmpty(r.Cells(1, 16 + 2 * ax).Value) Then
            If st = 1 Then q0 = 0: q1 = 0 Else q0 = um(st - 1): q1 = g
            r.Cells(1, 16 + 2 * ax).Value = uMin: r.Cells(1, 17 + 2 * ax).Value = q1 + (vt - q1) * (uMin - q0) / (um(st) - q0)
        End If
        If st <= np And (st Mod md = 0 Or st = np) Then i = i + 1: cv(i, 1) = um(st): cv(i, 2) = vt
        g = vt
    Next st
    r.Cells(1, 1 + 3 * ax).Resize(121, 2).Value = cv
    r.Cells(1, 12 + 2 * ax).Resize(2, 1).Value = IIf(ax = 0, m_tx, m_ty) * 1000: r.Cells(1, 13 + 2 * ax).Value = 0
    r.Cells(2, 13 + 2 * ax).Formula = "=MAX(" & r.Cells(1, 2 + 3 * ax).Resize(121, 1).Address & ")"
    If ax = 1 Then McAnchor(w, "M_ITME_LP_Y", "U250").Formula = IIf(nc > 1, "=" & McAnchor(w, "M_ITME_LP_COK", "AG97").Address(False, False), "=" & McAnchor(w, "M_ITME_LP_X", "U209").Address(False, False))
    w.Calculate
    vt = Num(McAnchor(w, IIf(ax = 0, "M_ITME_LP_X", "M_ITME_LP_Y"), IIf(ax = 0, "U209", "U250")).Value, "Lp " & c)
    If Abs(vt - lp) > 0.0011 Then Warn "Lp in " & c & ": " & JN(Round(vt, 4)) & " m on the page, " & JN(Round(lp, 4)) & " m in the push model."
    If Not all1 Then Warn c & ": no mechanism of the columns up to " & Format$(um(n), "0") & " mm, the forces of the last step are on the page."
    If n < ts Then Warn c & ": the push ends at " & Format$(um(n), "0") & " mm, before the target: no tick."
    msg = msg & "  " & c & ": " & nh & " hinge(s), " & IIf(uMin < 1E+30, "first hinge at " & Format$(uMin, "0") & " mm", "no hinge formed") & ", V " & Format$(best, "0") & " kN at " & IIf(all1, "the mechanism", "the last step") & vbCrLf
    OnePush = nh
End Function

' one MAPI call. The relay of MIDAS drops an answer now and then (first live run 2026-12-26): what may safely be sent twice (GET, PUT) is
' asked up to 3 times; a POST (new file, open, save, analysis) goes out once
Private Function Api(ByVal method As String, ByVal ep As String, ByVal body As String, ByRef resp As String) As Boolean
    Dim i As Long
    For i = 1 To IIf(method = "POST", 1, 3)
        If i > 1 Then Application.Wait Now + TimeSerial(0, 0, 3)
        Api = McApi(method, ep, body, resp)
        ' a 4xx answer to a write is a refusal of the data, not a lost answer
        If Api Or (method = "PUT" And McStatus() >= 400 And McStatus() < 500) Then Exit For
    Next i
    If McStatus() = 404 And Left$(ep, 4) = "doc/" Then McForgetKey
End Function
' ============================================================================
'  helpers, own copies of MIDAS_KINEMATIK
' ============================================================================
' entry i of a list of 64-bit offsets, read as pairs of Longs
Private Function Off64(h() As Long, ByVal i As Long, ByVal sz As Double) As Long
    If h(2 * i + 1) <> 0 Or h(2 * i) < 0 Or h(2 * i) > sz Then Err.Raise vbObjectError + 45, , "an offset lies outside the file"
    Off64 = h(2 * i)
End Function

' value of key in a stamp line "# key=value; key=value"
Private Function Stamp(ByVal s As String, ByVal key As String) As String
    Dim a As Variant
    For Each a In Split(Mid$(s, 3), "; ")
        If Left$(a, Len(key) + 1) = key & "=" Then Stamp = Mid$(a, Len(key) + 2): Exit Function
    Next a
End Function

' file calls that take every letter of a path: Dir$, Kill, MkDir and FileDateTime know only the letters of the PC's code page
Private Function Fso() As Object
    Static o As Object
    If o Is Nothing Then Set o = CreateObject("Scripting.FileSystemObject")
    Set Fso = o
End Function

Private Function HasFile(ByVal f As String) As Boolean
    HasFile = Fso.FileExists(f)
End Function

Private Function FileTime(ByVal f As String) As Date
    FileTime = Fso.GetFile(f).DateLastModified
End Function

' path for Open: the short name when a letter is outside the code page
Private Function OpenPath(ByVal f As String) As String
    OpenPath = f
    If StrComp(StrConv(StrConv(f, vbFromUnicode), vbUnicode), f, vbBinaryCompare) <> 0 Then OpenPath = Fso.GetFile(f).ShortPath
End Function

Private Sub DropFile(ByVal f As String)
    If HasFile(f) Then Fso.DeleteFile f
End Sub

Private Function NoMcb(ByVal f As String) As String
    NoMcb = f
    If LCase$(Right$(f, 4)) = ".mcb" Then NoMcb = Left$(f, Len(f) - 4)
End Function

Private Function Analyse() As Single
    Dim resp As String, t0 As Single
    If Not Api("POST", "doc/SAVE", "{""Argument"":{}}", resp) Then Err.Raise vbObjectError + 34, , "doc/SAVE: " & Left$(resp, 200)
    t0 = Timer
    If Not McApi("POST", "doc/ANAL", "{}", resp, 1, 3600000) Then Err.Raise vbObjectError + 34, , "doc/ANAL: " & Left$(resp, 300)
    Analyse = Timer - t0
    If Analyse < 0 Then Analyse = Analyse + 86400!
End Function

' post/TABLE; Civil NX 2027 refuses it while its view is in pre mode (as MIDAS_DYN): switch to post once and ask again
Private Function PostTable(ByVal body As String, ByRef resp As String, Optional ByVal ep As String = "post/TABLE") As Boolean
    Dim sw As String, f As String
    PostTable = McApi("POST", ep, body, resp, 3)
    If PostTable Or InStr(1, resp, "no analysis result", vbTextCompare) = 0 Then Exit Function
    f = Environ$("TEMP") & "\Bridge_ITME_post.png"
    If Not Api("POST", "view/CAPTURE", "{""Argument"":{""EXPORT_PATH"":" & QS(f) & ",""SET_MODE"":""post"",""SET_HIDDEN"":true}}", sw) Then Exit Function
    PostTable = McApi("POST", ep, body, resp, 3)
End Function

' fiber area without the bars in it: 0 is sent; Civil NX gives 0 back or fills in the concrete area itself (measured 2026-12-24,
' Civil NX 2027: AREA less the bars, 0 for a bar): from 0 to the area of the fiber is right
Private Function NetAreaDiff(w As Variant, g As Variant, ByVal path As String, ByRef n As Long) As String
    Dim v As Variant
    v = g("AREA_CONSIDER_REBAR")
    If VarType(v) <> vbDouble Then NetAreaDiff = path & " is another kind of value": Exit Function
    n = n + 1
    If v < -0.0000000001 Or v > w("AREA") * 1.00001 + 0.0000000001 Then NetAreaDiff = path & " is " & JN(CDbl(v)) & ", 0 to " & JN(CDbl(w("AREA"))) & " expected"
End Function

' first difference of two parsed JSON values; n counts the values compared. A value whose user flag (OPT_...) is off is the program's own
Private Function JsonDiff(w As Variant, g As Variant, ByVal path As String, ByRef n As Long) As String
    Dim k As Variant, i As Long, skip As Boolean, s As String
    If IsObject(w) Then
        If Not IsObject(g) Then JsonDiff = path & " is missing": Exit Function
        For Each k In w.Keys
            skip = InStr(1, ",ACC,AE,RHO_S,EPSILON_T,FIELD_2,FIMP_COLOR,FIBR_BASE_KEY,MONITORED_FIBER,DESC,ALL_PROP,ALL_SUBPROP,USEIEHCLOCATION,LOCATION,", "," & k & ",", vbBinaryCompare) > 0
            If w.Exists("OPT_" & k) Then If w("OPT_" & k) = False Then skip = True
            If Not skip Then
                If Not g.Exists(k) Then
                    If Not (IsEmpty(w(k)) Or ZeroKept(w, k)) Then JsonDiff = path & "/" & k & " is missing": Exit Function
                ElseIf k = "AREA_CONSIDER_REBAR" Then
                    s = NetAreaDiff(w, g, path & "/" & k, n)
                    If s <> "" Then JsonDiff = s: Exit Function
                Else
                    s = JsonDiff(w(k), g(k), path & "/" & k, n)
                    If s <> "" Then JsonDiff = s: Exit Function
                End If
            End If
        Next k
    ElseIf IsArray(w) Then
        If Not IsArray(g) Then JsonDiff = path & " is no list": Exit Function
        If UBound(g) <> UBound(w) Then JsonDiff = path & " has " & UBound(g) & " entries, " & UBound(w) & " sent": Exit Function
        For i = 1 To UBound(w)
            s = JsonDiff(w(i), g(i), path & "(" & i & ")", n)
            If s <> "" Then JsonDiff = s: Exit Function
        Next i
    ElseIf IsEmpty(w) Then
        If Not IsEmpty(g) Then JsonDiff = path & " is not empty"
    ElseIf IsObject(g) Or IsArray(g) Or IsNull(g) Or IsEmpty(g) Then
        JsonDiff = path & " is another kind of value"
    Else
        n = n + 1
        If VarType(w) = vbDouble Then
            If Not IsNumeric(g) Then
                JsonDiff = path & " is " & CStr(g) & ", " & JN(CDbl(w)) & " sent"
            ElseIf Abs(CDbl(g) - CDbl(w)) > 0.00001 * Abs(CDbl(w)) + 0.0000000001 Then
                JsonDiff = path & " is " & JN(CDbl(g)) & ", " & JN(CDbl(w)) & " sent"
            End If
        ElseIf CStr(g) <> CStr(w) Then
            JsonDiff = path & " is " & CStr(g) & ", " & CStr(w) & " sent"
        End If
    End If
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

Private Sub MakeDirs(ByVal p As String)
    Dim parts As Variant, i As Long, cur As String, ok As Boolean
    parts = Split(p, "\")
    cur = parts(0)
    On Error Resume Next
    For i = 1 To UBound(parts)
        cur = cur & "\" & parts(i)
        If Not Fso.FolderExists(cur) Then Fso.CreateFolder cur
        Err.Clear
    Next i
    ok = Fso.FolderExists(p)
    On Error GoTo 0
    If Not ok Then Err.Raise vbObjectError + 43, , "Folder " & p & " could not be made."
End Sub

' value of a text key ("KEY":"value") anywhere in a JSON text
Private Function JsonStr(ByVal s As String, ByVal key As String) As String
    Dim p As Long, q As Long
    p = 1
    Do                                  ' "KEY" : "value", blanks between them allowed; the blanks inside the value stay
        p = InStr(p, s, """" & key & """", vbBinaryCompare)
        If p = 0 Then Exit Function
        p = SkipBlank(s, p + Len(key) + 2)
        If Mid$(s, p, 1) = ":" Then
            p = SkipBlank(s, p + 1)
            If Mid$(s, p, 1) = """" Then Exit Do
        End If
    Loop
    p = p + 1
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
    JsonStr = JText(Mid$(s, p, q - p))
End Function

Private Function SkipBlank(ByRef s As String, ByVal p As Long) As Long
    Do While p <= Len(s)
        If InStr(1, " " & vbTab & vbCr & vbLf, Mid$(s, p, 1), vbBinaryCompare) = 0 Then Exit Do
        p = p + 1
    Loop
    SkipBlank = p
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

Private Function NumAfter(ByRef s As String, ByVal p As Long, ByVal key As String) As Double
    Dim a As Long, b As Long
    a = InStr(p, s, key, vbBinaryCompare)
    If a = 0 Then Exit Function
    a = a + Len(key)
    b = a
    Do While b <= Len(s)                ' the number may be the last thing in the text
        If InStr(1, "+-0123456789.eE", Mid$(s, b, 1), vbBinaryCompare) = 0 Then Exit Do
        b = b + 1
    Loop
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

' a zero mass density and a zero plate offset are not given back by Civil NX (measured 2026-12-25)
Private Function ZeroKept(w As Variant, ByVal k As String) As Boolean
    If k = "MASS" Or k = "OFFSET" Then If Not IsObject(w(k)) Then ZeroKept = (w(k) = 0)
End Function
