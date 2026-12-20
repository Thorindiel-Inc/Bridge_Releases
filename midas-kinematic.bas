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
'  Pier groups (owner 2026-12-18 / 19): with the bridge model of MIDAS_KOPRU (piles, PJCF COMMENT) and a group of
'  KIN_GRUP_TABLO with Kaynak 8'8, the piers are the list of 'Grup Adi' (P1, P5-P8), each with its groups SG_KAZIK_P<n> /
'  SG_TEMEL_P<n>. Every pier is its own run in its own frame (X along the bridge, Y along the cap, as MIDAS_TEMEL and as the
'  node axes of the bridge model's pile springs), with its own pile length and head loads. Any other model: one pile group
'  by the typed names (rows 7 / 9), in the axes of the model. The sheet shows one pier at a time.
'
'  Steps (window field Islem, owner K20):
'    1 snapshot of the open, analysed inertial model: NODE, ELEM, GRUP, RIGD, NSPR, SECT, PJCF saved as JSON in the group
'      folder; per pier the dead load (every DC, DW and EV case of the model) of every pile head (axial of the head element + vertical spring of the head node)
'      into dl_<group>.csv; checks of sX, sY, D and of one layout in the group
'    2 kinematic model per pier: new file next to the inertial model, piles (0.5 EI), cap = the model's footing plates +
'      a rigid link from the plate node above to each head (or one rigid master), nothing above the cap; per pile node 4
'      one-sided multilinear links to ground nodes 0.1 m away (active behind, passive in front, Pm on the passive links only,
'      K22), a multilinear t-z link to a ground node below, at the tip also Q-z (compression only) on its own ground node
'      (TKDY 7.2.3.2); cases DL (the head loads, 7.2.3.3), DL_PUSHX, DL_PUSHY (the same loads + the free-field profile on the
'      active ground nodes, +X / +Y, K23): each case in the steps of the sheet, material nonlinear only, no P-delta, no LDSQ
'      (measured 2026-12-20: 36 piles did not converge in one step, 20 steps do). Checks after the analysis: every link force on its law, t-z + Q-z = the head loads; a failed check
'      stops before anything is written for that pier. k_eq = passive reaction / L / pile displacement.
'      Files per pier: sonuc_<group>[_P<n>].csv (the sheet's results list), keq_<group>[_P<n>].csv; per group
'      kuvvet_<group>.csv: pile-head forces, increment = push case - DL (owner S11-S14, abutment-second-phase-plan.md) with
'      pier and pile No, read by MIDAS_KAZIK (Okunacak tesir = Kinematik) into KAZIK_UC_KIN
'    3 springs into the open inertial model (one linear NSPR item per pile node), each pier its own:
'      only the item of the typed boundary group is changed (a PUT merges by item ID); springs of other groups only: stops
'      gate 1 k_eq of step 2 (2. asama), gate 2 secant at the typed y_EQ of the
'      nearest curve x Pm by row (1. and 2. asama), K21. Gate 1 per pile, or the mean of all
'      piles of the pier at each depth on every pile (X and Y apart; owner 2026-12-15: the pushes are +X / +Y only)
'    4 saved results of the picked pier on the sheet, no analysis (owner 2026-12-19)
'  Curves are typed or imported on the PY sheet (EK2_PY 'PY egrilerini ice aktar'); the
'  import of this module left with stage D (2026-12-11).
'
'  Scripted entries (tests; no question box):
'    MIDAS_KINEMATIK_PAYLOAD(outDir, sheet, snapDir)        kinematic model, one JSON per table
'    MIDAS_KINEMATIK_YAY_PAYLOAD(outDir, sheet, snapDir, gate, vertical, dist)   NSPR of step 3 (dist 1 = depth average, 2 = per pile)
'    MIDAS_KINEMATIK_RUN(reportFile, apiKey, sheet, step, gate, vertical, dist, pier)  live steps 1-4
'    MIDAS_KINEMATIK_KEQ_AL(sheet, keqFile)                  results list from a k_eq file
'
'  Needs MIDAS_CORE (key, HTTP, JSON, files) and PANEL (UiLog, UiProgress, UiIdx).
' ============================================================================

Private Const SCRIPT_ID As String = "midas-kinematic"
Private Const SCRIPT_VERSION As String = "2026-12-20a"
Private Const SCRIPT_CHANGELOG As String = "The load goes on in steps again (row Dogrusal olmayan adim sayisi, 20): a whole pile group did not converge in one step. Still no P-delta. Before: Kinematic run per TKDY 7.2.3: nonlinear t-z and Q-z links, all dead loads at every pile head first (DC, DW, EV cases, read from the inertial model in step 1), plain static cases DL, DL + push X, DL + push Y, head forces = push minus DL. Pier groups from the bridge model: every pier of the group is run with its own piles, length and loads, step 3 writes each pier its own k_eq, window step 4 shows a pier on the sheet. Stops when a link is off its law (not converged). Needs MIDAS_KAZIK of the same release for kuvvet_<group>.csv (new columns pier, no). 2026-12-18b: kuvvet_<group>.csv. 2026-12-15a: depth average of k_eq."
Private Const SCRIPT_NEEDS As String = "midas-core"
Private Const MSG_TITLE As String = "MIDAS_KINEMATIK"
'@TOOL 74|MIDAS modelleri|Kinematik etkile\u015Fim (KKZE-B)|MIDAS_KINEMATIK_AC|KKZE_*|KKZE grup sayfas\u0131: 1 a\u00E7\u0131k atalet modelini oku (t\u00FCm \u00F6l\u00FC y\u00FCkler), 2 kinematik modeli kur, \u00F6nce d\u00FC\u015Fey y\u00FCk sonra itme ile \u00E7\u00F6z, k_eq oku, 3 yaylar\u0131 atalet modeline yaz, 4 kay\u0131tl\u0131 ayak sonucunu sayfada g\u00F6ster.|islem~\u0130\u015Flem~c~1 Atalet modelinin anl\u0131k g\u00F6r\u00FCnt\u00FCs\u00FC/2 Kinematik model: kur + \u00E7\u00F6z + oku/3 Yaylar\u0131 atalet modeline yaz/4 Aya\u011F\u0131n sonucunu g\u00F6ster;ayak~Ayak (2, 4)~w~MIDAS_KINEMATIK.MIDAS_KINEMATIK_AYAKLAR~islem=2,4;yay~Yay (3)~c~Kinematik k_eq (2. a\u015Fama)/Yaz\u0131lan y_EQ (1. ve 2. a\u015Fama)~islem=3;kdag~k_eq da\u011F\u0131l\u0131m\u0131 (3)~c~Derinlik ortalamas\u0131 (y\u00F6n belirsiz)/Kaz\u0131k baz\u0131nda (+X, +Y itme)~islem=3&yay=1;dusey~D\u00FC\u015Fey yaylar (3)~c~Ba\u015Flang\u0131\u00E7 rijitli\u011Fi/Yaz\u0131lan z_EQ~islem=3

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
Private Const SER_TZ As Long = 500000
Private Const SER_QZ As Long = 600000
Private Const CHUNK As Long = 1000
' cases of the kinematic model (the push cases hold the DL loads too)
Private Const LC_DL As String = "DL"
Private Const LC_X As String = "DL_PUSHX"
Private Const LC_Y As String = "DL_PUSHY"
Private Const LAW_TOL As Double = 0.02          ' link force off its law: more than 2 % of the curve's peak + 1 kN stops
' bridge model of MIDAS_KOPRU: PJCF COMMENT and its groups per pier (2026-12-19a)
Private Const BR_ID As String = "midas-bridge-build"
Private Const BR_TAG As String = "; Kazik "
Private Const BR_PILE As String = "SG_KAZIK_"
Private Const BR_CAP As String = "SG_TEMEL_"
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
Private dlCases As String       ' dead load cases taken (step 1: typed + found in the model)
Private dlTyped As String       ' the list typed on the sheet
Private sprNow As String       ' step 3: db/NSPR of the open model before the write, compacted
Private pushX As Boolean, pushY As Boolean, zTol As Double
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
Private oX() As Double, oY() As Double          ' node coordinates as read (sNX / sNY of a pier are turned into its frame)
' piers of the group (one entry = the typed pile group)
Private nU As Long, curU As Long, uName() As String, uKE() As Variant, uCE() As Variant
Private pierRoute As Boolean, bridgeMdl As Boolean, grpRowTxt As String, unitAng As Double, unitMcbF As String, showPick As String
Private dlP() As Double, dlN() As Double        ' per pile: load of the cap on the head, axial of the head element (dead loads, compression -)
Private rowX() As Double, rowY() As Double
Private hvDL As Object, kuvL As Collection
Private nStep As Long, stepped As Boolean     ' load steps of the kinematic model; True while its stepped results are read
Private lawN As Long, lawBad As Long, lawW As Double, lawT As String
' piles
Private nP As Long, nPN As Long, segL As Double
Private pHead() As Long, pX() As Double, pY() As Double, pNode() As Long, pDep() As Double, pElem() As Long
Private pI() As Long, pJ() As Long, pRX() As Long, pRY() As Long
' payload
Private tbl As Object         ' name -> Collection of record texts
Private gnMeta() As Variant  ' per pile node: pile, s, curve index, pmx, pmy, ux, uy, kz
Private progStep As Long, progTotal As Long
Private stage As String
Private resW As Object, resR As Object   ' "X|node" / "Y|node" -> pile displacement / passive reaction
Private resF As Object      ' "X|p" / "Y|p" -> Array(N, Vy, Vz, T, My, Mz increments, N of the DL state, Part text) at the head
Private Const KUV_HEAD As String = "group;dir;elem;head_node;part;X;Y;N;Vy;Vz;T;My;Mz;N_DL;N_total;pier;no"   ' read by MIDAS_KAZIK (KIN_HEAD)
Private Const DL_HEAD As String = "unit;elem;head_node;N_elem;N_spring;N_head"
Private Const SON_HEAD As String = "no;i;j;s;head_node;X;Y;depth_m;node;curve_m;PmX;PmY;uX_m;uY_m;wX_mm;wY_mm;FX_kN;FY_kN;kX;kY;kz;note"

Private Const ORDER_T As String = "UNIT,MATL,SECT,THIK,BNGR,NODE,ELEM,CONS,RIGD,SECF,MLFC,ELNK,STLD,CNLD,SDSP,NLCT"

' ============================================================================
'  window entries
' ============================================================================
Public Sub MIDAS_KINEMATIK_AC()
    Dim stp As Long, gate As Long, vert As Long, rep As String
    On Error GoTo Fail
    askUser = True
    stp = UiIdx("islem", 1): If stp < 1 Or stp > 4 Then stp = 1
    gate = UiIdx("yay", 1): If gate < 1 Or gate > 2 Then gate = 1
    vert = UiIdx("dusey", 1): If vert < 1 Or vert > 2 Then vert = 1
    keqAvg = (UiIdx("kdag", 1) <> 2)
    showPick = UCase$(Trim$(UiTxt("ayak", "")))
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

' entries of the window list Ayak: the piers of the KKZE sheet in front, else of every group with Kinematik = EVET
Public Function MIDAS_KINEMATIK_AYAKLAR() As String
    Dim tb As Range, i As Long, a As Variant, d As Object, no As Variant, s As String, f As String
    On Error GoTo Quit
    Set d = CreateObject("Scripting.Dictionary")
    Set tb = ThisWorkbook.Names("KIN_GRUP_TABLO").RefersToRange
    If ActiveWorkbook Is ThisWorkbook Then
        If Left$(ActiveSheet.Name, 5) = "KKZE_" Then no = ActiveSheet.Cells(2, PYC).Value
    End If
    For i = 1 To tb.Rows.Count
        If CellTxt(tb.Cells(i, 1).Value) <> "" Then
            If IsEmpty(no) Then
                f = Fold(CellTxt(tb.Cells(i, 6).Value))
                If f = "" Or Left$(f, 1) = "E" Then f = "1" Else f = ""
            Else
                f = IIf(CellTxt(tb.Cells(i, 1).Value) = CellTxt(no), "1", "")
            End If
            If f <> "" Then
                For Each a In Expand(CellTxt(tb.Cells(i, 2).Value))
                    If Not d.Exists(CStr(a)) Then d(CStr(a)) = 1: s = s & "/" & a
                Next a
            End If
        End If
    Next i
    MIDAS_KINEMATIK_AYAKLAR = Mid$(s, 2)
Quit:
End Function

' ============================================================================
'  scripted entries
' ============================================================================
' dry run of step 2: one file per table in outDir; a pier group gets one folder per pier (outDir\P5 ...)
Public Sub MIDAS_KINEMATIK_PAYLOAD(ByVal outDir As String, ByVal sheetName As String, Optional ByVal snapDir As String = "")
    Dim u As Long, t As String
    On Error GoTo Fail
    askUser = False: warnText = ""
    Init ThisWorkbook.Worksheets(sheetName)
    ReadSettings
    ReadCurves False, False
    ReadProfile
    If snapDir = "" Then snapDir = SnapFolder()
    LoadSnapshot snapDir
    CheckGroup True
    For u = 1 To nU
        SelectUnit u
        ReadHeadLoads snapDir
        BuildKinematic
        WriteTables outDir & IIf(pierRoute, "\" & uName(u), "")
        t = t & UnitText(u) & ": " & nP & " piles, " & nPN & " pile nodes, head loads " & Format$(-SumP(), "0.0") & " kN" & vbCrLf
    Next u
    WriteText outDir & "\units.txt", t & warnText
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
    body = GroupSprings(gate, vert)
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
                               ByVal stp As Long, Optional ByVal gate As Long = 1, Optional ByVal vert As Long = 1, Optional ByVal dist As Long = 2, _
                               Optional ByVal pier As String = "")
    Dim rep As String
    On Error GoTo Fail
    askUser = False
    If apiKey <> "" Then McSetKey apiKey
    keqAvg = (dist = 1)
    showPick = UCase$(Trim$(pier))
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
    If stp <> 4 Then ReadSettings Else workDir = AvTxt(K_DIR, "")
    Select Case stp
        Case 1: RunStep = StepSnapshot()
        Case 2: RunStep = StepKinematic()
        Case 3: RunStep = StepSprings(gate, vert)
        Case 4: RunStep = ShowUnit(showPick) & vbCrLf & "OK"
        Case Else: Err.Raise vbObjectError + 35, , "Step " & stp & " is not 1 to 4."
    End Select
    Application.StatusBar = False
    If warnText <> "" Then RunStep = RunStep & vbCrLf & "Warnings:" & vbCrLf & warnText
    RunStep = RunStep & vbCrLf & "Time " & Format$((Timer - t0) / 60#, "0.0") & " min."
    Exit Function
Fail:
    Application.StatusBar = False
    RunStep = "FAIL: " & Err.Number & ": " & Err.Description & " (step: " & stage & ")"
    If warnText <> "" Then RunStep = RunStep & vbCrLf & "Warnings:" & vbCrLf & warnText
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
' files of the open model, then per pier (or the one typed pile group) the dead load of every pile head
Private Function StepSnapshot() As String
    Dim dirP As String, t As Variant, resp As String, pj As String, nm As String, msg As String, iu As Long, dlF As String, sh As Long
    stage = "StepSnapshot"
    stepped = False
    If Not GetKey() Then Err.Raise vbObjectError + 60, , "Cancelled: no MAPI key."
    McCloseHttp
    ProgReset 10
    Prog "PJCF"
    If Not Api("GET", "db/PJCF", "", pj) Then Err.Raise vbObjectError + 31, , "Civil NX does not answer (db/PJCF). " & Left$(pj, 200)
    nm = JsonStr(pj, "FILE_NAME")
    If nm = "" Then Err.Raise vbObjectError + 31, , "No model is open in Civil NX."
    FindUnits pj
    If askUser Then
        If UiMsg(U("A\u00E7\u0131k model: ") & nm & vbCrLf & IIf(pierRoute, U("Bu modelin ayaklar\u0131 ") & UnitList() & " ", U("Bu modelin kaz\u0131k grubu ") & kGroup & U(" ve ba\u015Fl\u0131\u011F\u0131 ")) & ws.Name & _
                 U(" i\u00E7in kaydedilsin mi?"), vbYesNo + vbQuestion, MSG_TITLE) <> vbYes Then
            StepSnapshot = "STOPPED: cancelled.": Exit Function
        End If
    End If
    dirP = SnapFolder()
    MakeDirs dirP
    ' the head loads of an older model must not stay beside the new files
    dlF = HeadFile(dirP)
    DropFile dlF
    WriteUtf8NoBom dirP & "\PJCF.json", pj
    For Each t In Array("NODE", "ELEM", "GRUP", "RIGD", "NSPR", "SECT")
        Prog CStr(t)
        If Not Api("GET", "db/" & t, "", resp) Then
            If t = "RIGD" Or t = "NSPR" Then resp = "{""" & t & """:{}}" Else Err.Raise vbObjectError + 31, , "db/" & t & " could not be read. " & Left$(resp, 200)
        End If
        WriteUtf8NoBom dirP & "\" & t & ".json", resp
    Next t
    Prog "check"
    LoadSnapshot dirP
    msg = CheckGroup(False)
    Prog "dead loads"
    DeadCases
    msg = msg & HeadLoads(dirP)
    ' the sheet shows one pier
    sh = 1
    For iu = 1 To nU
        If uName(iu) = showPick Then sh = iu
    Next iu
    SelectUnit sh
    ReadHeadLoads dirP
    Av(K_DLMOD) = Round(-SumP(), 1)
    Av(K_S_SNAP) = nm
    Av(K_S_SNAPT) = Now
    Av(K_S_CNT) = IIf(pierRoute, uName(sh) & ": ", "") & nP & " / " & nPN
    StepSnapshot = "Snapshot of " & nm & " in " & dirP & ":" & vbCrLf & msg & "OK"
End Function

' dead load of every pile head = axial force of the head element at the head node + vertical spring force of the head
' node (-SDR x DZ: REACTIONG leaves a rigid-link slave out, measured 2026-11-30); their sum is the load the cap gives to
' the piles. MIDAS sign: compression -. Check: element axials against the reactions below the heads (difference = pile weight).
Private Function HeadLoads(ByVal dirP As String) As String
    Dim u As Long, c As Variant, lc As String, hv As Object, dz As Object, rz As Object, spr As String, p As Long, k As String, kk As Variant
    Dim nE() As Double, nS() As Double, sE As Double, sS As Double, sR As Double, lines As String, msg As String, kh() As Double, mn As Double, mx As Double
    stage = "HeadLoads"
    If geoGrid Then Err.Raise vbObjectError + 36, , "The typed grid has no model to read: step 1 is for the route MODEL."
    If dlCases = "" Then Err.Raise vbObjectError + 36, , "The open model has no dead load case (type DC, DW or EV, or a type D case named DC / DW) and none is typed in " & ws.Name & " row " & ayar.Cells(K_DLCASE + 1, 1).Row & "."
    spr = Compact(ReadUtf8(dirP & "\NSPR.json"))
    For u = 1 To nU
        SelectUnit u
        ReDim nE(1 To nP): ReDim nS(1 To nP): ReDim kh(1 To nP)
        For p = 1 To nP: kh(p) = HeadSpring(spr, pHead(p)): Next p
        sE = 0: sS = 0: sR = 0
        For Each c In Split(dlCases, ",")
            If Trim$(c) <> "" Then
                lc = Trim$(c) & "(ST)"
                Set hv = HeadVals(lc)
                Set dz = TabVals("DISPLACEMENTG", "DZ", 0, lc, 1)
                Set rz = TabVals("REACTIONG", "FZ", 0, lc, 3)
                For p = 1 To nP
                    k = pElem(p, 0) & "|" & pHead(p)
                    If Not hv.Exists(k) Then Err.Raise vbObjectError + 43, , UnitText(u) & ", " & lc & ": no beam force of element " & pElem(p, 0) & " at its head node " & pHead(p) & "."
                    If Not dz.Exists(pHead(p)) Then Err.Raise vbObjectError + 43, , UnitText(u) & ", " & lc & ": no displacement of the head node " & pHead(p) & "."
                    nE(p) = nE(p) + hv(k)(0)
                    nS(p) = nS(p) + kh(p) * dz(pHead(p))
                Next p
                For Each kk In rz.Keys: sR = sR + rz(kk): Next kk
            End If
        Next c
        mn = 1E+30: mx = -1E+30
        For p = 1 To nP
            sE = sE + nE(p): sS = sS + nS(p)
            If -(nE(p) + nS(p)) < mn Then mn = -(nE(p) + nS(p))
            If -(nE(p) + nS(p)) > mx Then mx = -(nE(p) + nS(p))
            lines = lines & uName(u) & ";" & pElem(p, 0) & ";" & pHead(p) & ";" & JN(Round(nE(p), 4)) & ";" & JN(Round(nS(p), 4)) & ";" & JN(Round(nE(p) + nS(p), 4)) & vbLf
        Next p
        If sE + sS >= 0 Then Err.Raise vbObjectError + 43, , UnitText(u) & ": the " & dlCases & " head loads sum to " & Format$(-(sE + sS), "0.0") & " kN (compression expected)."
        If Abs(sR + sE) > 0.005 * Abs(sE) Then Warn UnitText(u) & ": head element axials " & Format$(-sE, "0.0") & " kN, reactions below the heads " & Format$(sR, "0.0") & " kN (pile weight in the cases, or other supports)."
        msg = msg & "  " & UnitText(u) & ": " & dlCases & " at the pile heads " & Format$(-(sE + sS), "0.0") & " kN (" & Format$(mn, "0.0") & " to " & Format$(mx, "0.0") & " per pile; head springs " & Format$(-sS, "0.0") & " of it)." & vbCrLf
    Next u
    WriteUtf8NoBom HeadFile(dirP), "# model=" & snapName & "; cases=" & dlCases & "; typed=" & dlTyped & "; date=" & Format$(Now, "yyyy-mm-ddThh:nn:ss") & "; module=" & SCRIPT_ID & " " & SCRIPT_VERSION & vbLf & DL_HEAD & vbLf & lines
    HeadLoads = msg
End Function

' vertical spring of a pile head in the compacted db/NSPR answer. Two items with a vertical stiffness belong to two boundary
' groups and only one set acts in a static case (measured 2026-11-30): which one is not guessed, the step stops.
Private Function HeadSpring(ByRef s As String, ByVal node As Long) As Double
    Dim it As Variant, i As Long, k As Double, n As Long, g As String
    it = NodeItems(s, node)
    For i = 1 To UBound(it)
        If InStr(1, it(i), """TYPE"":""LINEAR""", vbBinaryCompare) = 0 Then Err.Raise vbObjectError + 43, , "Pile head " & node & " has a spring that is not linear: its vertical force cannot be worked out."
        k = SdrOf(it(i), 1)(2)
        If k <> 0 Then HeadSpring = k
        If k <> 0 Then n = n + 1
        g = g & IIf(i = 1, "", ", ") & JsonStr(it(i), "GROUP_NAME")
    Next i
    If UBound(it) > 1 And n > 0 Then Err.Raise vbObjectError + 43, , "Pile head " & node & " has springs in " & UBound(it) & " boundary groups (" & g & ") and the group that acts in " & dlCases & " is not known: the head load cannot be worked out. Read step 1 from a model with one spring per pile head."
End Function

' spring items of a node in the compacted db/NSPR answer: (1 To n) texts that start with the item's ID number; UBound 0 = none
Private Function NodeItems(ByRef s As String, ByVal node As Long) As Variant
    Dim p As Long, pe As Long
    NodeItems = Array("")
    p = InStr(1, s, """" & node & """:{""ITEMS"":[", vbBinaryCompare)
    If p = 0 Then Exit Function
    p = InStr(p, s, "[", vbBinaryCompare) + 1
    pe = InStr(p, s, "}]}", vbBinaryCompare)
    If pe = 0 Then Err.Raise vbObjectError + 43, , "db/NSPR: the springs of node " & node & " could not be read."
    NodeItems = Split("," & Mid$(s, p, pe - p), ",{""ID"":")
End Function

' dead load cases of the open model (owner 2026-12-19: all of them): the typed list + every case of type DC, DW or EV + the
' cases of type D named DC... / DW... Braking and traction (FREN, IVME) are type D in some models: such a case only warns
Private Sub DeadCases()
    Dim resp As String, a As Variant, i As Long, nm As String, ty As String, q As Variant, d As Object, s As String, other As String
    If Not Api("GET", "db/STLD", "", resp) Then Err.Raise vbObjectError + 31, , "db/STLD could not be read. " & Left$(resp, 200)
    a = Split(Compact(resp), """NAME"":""")
    Set d = CreateObject("Scripting.Dictionary")          ' model case -> taken
    For i = 1 To UBound(a)
        d(JsonStr("""NAME"":""" & a(i), "NAME")) = False
    Next i
    For Each q In Split(dlTyped, ",")
        nm = Trim$(q)
        If nm <> "" Then
            If Not d.Exists(nm) Then Err.Raise vbObjectError + 36, , "The open model has no load case '" & nm & "' (typed in " & ws.Name & " row " & ayar.Cells(K_DLCASE + 1, 1).Row & "). The dead load cases of the model are taken by themselves: delete the name there."
            If Not d(nm) Then s = s & IIf(s = "", "", ",") & nm
            d(nm) = True
        End If
    Next q
    For i = 1 To UBound(a)
        nm = JsonStr("""NAME"":""" & a(i), "NAME"): ty = JsonStr(a(i), "TYPE")
        If Not d(nm) Then
            If ty = "DC" Or ty = "DW" Or ty = "EV" Or (ty = "D" And (Left$(nm, 2) = "DC" Or Left$(nm, 2) = "DW")) Then
                s = s & IIf(s = "", "", ",") & nm
                d(nm) = True
            ElseIf ty = "D" Then
                other = other & IIf(other = "", "", ", ") & nm
            End If
        End If
    Next i
    dlCases = s
    If other <> "" Then Warn "Not taken into the pile head loads: " & other & " (type D, but not named as a dead load). Type the name in " & ws.Name & " row " & ayar.Cells(K_DLCASE + 1, 1).Row & " if it is one."
End Sub

' post/TABLE; Civil NX 2027 refuses it while its view is in pre mode (as MIDAS_DYN): switch to post once and ask again
Private Function PostTable(ByVal body As String, ByRef resp As String) As Boolean
    Dim sw As String, f As String
    PostTable = McApi("POST", "post/TABLE", body, resp, 3)
    If PostTable Or InStr(1, resp, "no analysis result", vbTextCompare) = 0 Then Exit Function
    f = Environ$("TEMP") & "\Bridge_KIN_post.png"
    If Not Api("POST", "view/CAPTURE", "{""Argument"":{""EXPORT_PATH"":" & QS(f) & ",""SET_MODE"":""post"",""SET_HIDDEN"":true}}", sw) Then Exit Function
    PostTable = McApi("POST", "post/TABLE", body, resp, 3)
End Function

Private Function HeadFile(ByVal dirP As String) As String
    HeadFile = dirP & "\dl_" & SafeName(grpName) & ".csv"
End Function

' head loads of the selected pier: file of step 1, or the typed cap load shared equally (typed grid, rigid cap)
Private Sub ReadHeadLoads(ByVal dirP As String)
    Dim fn As String, ln As Variant, i As Long, f As Variant, d As Object, p As Long, k As String
    stage = "ReadHeadLoads"
    ReDim dlP(1 To nP): ReDim dlN(1 To nP)
    If geoGrid Then
        For p = 1 To nP: dlP(p) = -DeadLoad() / nP: dlN(p) = dlP(p): Next p
        Exit Sub
    End If
    fn = HeadFile(dirP)
    If Len(Dir$(fn)) = 0 Then Err.Raise vbObjectError + 36, , "No pile head loads (" & fn & "): run step 1 with the analysed inertial model open."
    ln = Split(Replace(ReadUtf8(fn), vbCr, ""), vbLf)
    If Stamp(ln(0), "model") <> snapName Then Err.Raise vbObjectError + 36, , "The pile head loads are of " & Stamp(ln(0), "model") & ", the snapshot of " & snapName & ": run step 1 again."
    If Stamp(ln(0), "typed") <> dlTyped Then Err.Raise vbObjectError + 36, , "The pile head loads were read for the typed list '" & Stamp(ln(0), "typed") & "', the sheet says '" & dlTyped & "': run step 1 again."
    dlCases = Stamp(ln(0), "cases")
    If ln(1) <> DL_HEAD Then Err.Raise vbObjectError + 36, , fn & ": unknown header."
    Set d = CreateObject("Scripting.Dictionary")
    For i = 2 To UBound(ln)
        If ln(i) <> "" Then
            f = Split(ln(i), ";")
            d(f(0) & "|" & f(1) & "|" & f(2)) = Array(Val(f(5)), Val(f(3)))
        End If
    Next i
    For p = 1 To nP
        k = uName(curU) & "|" & pElem(p, 0) & "|" & pHead(p)
        If Not d.Exists(k) Then Err.Raise vbObjectError + 36, , fn & ": no head load of " & UnitText(curU) & " element " & pElem(p, 0) & ": run step 1 again."
        dlP(p) = d(k)(0): dlN(p) = d(k)(1)
    Next p
    If CellTxt(Av(K_DLTYP)) <> "" Then Warn "The typed cap load is not used: every pile takes its own load from step 1."
End Sub

Private Function SumP() As Double
    Dim p As Long
    For p = 1 To nP: SumP = SumP + dlP(p): Next p
End Function

' value of key in a stamp line "# key=value; key=value"
Private Function Stamp(ByVal s As String, ByVal key As String) As String
    Dim a As Variant
    For Each a In Split(Mid$(s, 3), "; ")
        If Left$(a, Len(key) + 1) = key & "=" Then Stamp = Mid$(a, Len(key) + 2): Exit Function
    Next a
End Function

' ---- step 2: kinematic model ----
Private Function StepKinematic() As String
    Dim pj As String, nm As String, resp As String, msg As String, old As String, lst As String, iu As Long, n As Long, t0 As Single, tA As Single
    stage = "StepKinematic"
    stepped = True
    Set kuvL = New Collection
    ReadCurves False, False
    ReadProfile
    LoadSnapshot SnapFolder()
    CheckGroup True
    ' every model is built before the open one is closed: a wrong input stops here
    For iu = 1 To nU
        SelectUnit iu
        ReadHeadLoads SnapFolder()
        BuildKinematic
        n = n + TableChunks()
        lst = lst & UnitMcb(iu) & vbCrLf
        If Len(Dir$(UnitMcb(iu))) > 0 Then old = old & UnitMcb(iu) & vbCrLf
    Next iu
    If Not GetKey() Then Err.Raise vbObjectError + 60, , "Cancelled: no MAPI key."
    McCloseHttp
    If Not Api("GET", "db/PJCF", "", pj) Then Err.Raise vbObjectError + 31, , "Civil NX does not answer (db/PJCF). " & Left$(pj, 200)
    nm = JsonStr(pj, "FILE_NAME")
    If askUser Then
        If UiMsg(U("A\u00E7\u0131k model (") & nm & U(") kapat\u0131lacak, kaydedilmemi\u015F de\u011Fi\u015Fiklikler kaybolur.") & vbCrLf & _
                 U("Kinematik model yeni dosyada kurulup \u00E7\u00F6z\u00FClecek (DL, DL + itme):") & vbCrLf & lst & U("Devam edilsin mi?"), vbYesNo + vbExclamation, MSG_TITLE) <> vbYes Then
            StepKinematic = "STOPPED: cancelled.": Exit Function
        End If
        If old <> "" Then
            If UiMsg(U("Dosya var, \u00FCzerine yaz\u0131ls\u0131n m\u0131?") & vbCrLf & old, vbYesNo + vbQuestion, MSG_TITLE) <> vbYes Then StepKinematic = "STOPPED: cancelled.": Exit Function
        End If
    End If
    ' old results of the group go first: a run that stops half way must not leave two runs side by side
    For iu = 1 To nU
        DropFile SonucFile(UnitTag(iu)): DropFile SnapFolder() & "\keq_" & UnitTag(iu) & ".csv"
    Next iu
    DropFile SnapFolder() & "\kuvvet_" & SafeName(grpName) & ".csv"
    ProgReset nU * 5 + n
    For iu = 1 To nU
        SelectUnit iu
        ReadHeadLoads SnapFolder()
        BuildKinematic
        unitMcbF = UnitMcb(iu)
        stage = "StepKinematic " & UnitText(iu)
        Prog UnitText(iu) & " new model"
        If Not Api("POST", "doc/NEW", "{""Argument"":{}}", resp) Then Err.Raise vbObjectError + 32, , "doc/NEW: " & Left$(resp, 200)
        If Not Api("POST", "doc/SAVEAS", "{""Argument"":" & QS(unitMcbF) & "}", resp) Then Err.Raise vbObjectError + 32, , "doc/SAVEAS: " & Left$(resp, 200)
        t0 = Timer
        SendTables
        msg = msg & UnitText(iu) & " " & unitMcbF & ": " & nP & " piles, " & tbl("NODE").Count & " nodes, " & tbl("ELNK").Count & " links, " & tbl("MLFC").Count & " laws, sent in " & Format$(Timer - t0, "0") & " s." & vbCrLf
        Prog UnitText(iu) & " read back"
        resp = ReadBackCounts() & "  " & IterNote() & vbCrLf
        msg = msg & "  " & resp
        If InStr(1, resp, "FAIL", vbBinaryCompare) > 0 Then StepKinematic = msg: Exit Function
        Prog UnitText(iu) & " analysis"
        tA = Analyse()
        msg = msg & "  Analysis " & Format$(tA, "0") & " s." & vbCrLf
        Prog UnitText(iu) & " results"
        Set resF = CreateObject("Scripting.Dictionary"): Set resW = CreateObject("Scripting.Dictionary"): Set resR = CreateObject("Scripting.Dictionary")
        msg = msg & "  " & ReadDead() & vbCrLf
        If pushX Then msg = msg & "  " & ReadPush("X") & "; " & ReadHead("X") & vbCrLf
        If pushY Then msg = msg & "  " & ReadPush("Y") & "; " & ReadHead("Y") & vbCrLf
        Prog UnitText(iu) & " files"
        msg = msg & "  " & WriteResults() & "  " & WriteHeads(iu)
    Next iu
    n = 1
    For iu = 1 To nU
        If uName(iu) = showPick Then n = iu
    Next iu
    msg = msg & ShowUnit(uName(n)) & vbCrLf
    StepKinematic = "Kinematic models: " & nU & "." & vbCrLf & msg & "OK"
End Function

' analysis control of the new model, for the report: the link iteration may depend on it (not measured)
Private Function IterNote() As String
    Dim resp As String
    If Api("GET", "db/ACTL", "", resp) Then IterNote = "Analysis control: " & Left$(Compact(resp), 300) Else IterNote = "Analysis control: program default (db/ACTL is empty)."
End Function

Private Sub DropFile(ByVal f As String)
    If Len(Dir$(f)) > 0 Then Kill f
End Sub

' file of the kinematic model of one pier: typed or beside the inertial model; a pier group adds the pier
Private Function UnitMcb(ByVal u As Long) As String
    Dim t As String
    If mcbPath <> "" Then
        UnitMcb = mcbPath
        If pierRoute Then
            t = mcbPath
            If LCase$(Right$(t, 4)) = ".mcb" Then t = Left$(t, Len(t) - 4)
            UnitMcb = t & "_" & uName(u) & ".mcb"
        End If
    Else
        UnitMcb = SnapDir_() & "\" & snapName & "_KIN_" & UnitTag(u) & ".mcb"
    End If
End Function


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
    Dim pj As String, nm As String, resp As String, body As String, dirP As String, t As Variant, n As Long, msg As String, iu As Long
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
    If pierRoute Then
        If Not Api("GET", "db/BNGR", "", resp) Then resp = ""
        If InStr(1, Compact(resp), """NAME"":" & QS(sprGroup), vbBinaryCompare) = 0 Then Err.Raise vbObjectError + 83, , "The open bridge model has no boundary group '" & sprGroup & "' (" & ws.Name & " row " & ayar.Cells(K_SPRGR + 1, 1).Row & "; MIDAS_KOPRU writes the pile springs into BG_TEMEL)."
    End If
    If Not Api("GET", "db/NSPR", "", sprNow) Then sprNow = ""      ' a model without springs has no such table
    sprNow = Compact(sprNow)
    body = GroupSprings(gate, vert)      ' every pier, before anything is sent
    For iu = 1 To nU
        SelectUnit iu
        n = n + nPN
    Next iu
    If askUser Then
        If UiMsg(U("A\u00E7\u0131k model: ") & nm & vbCrLf & IIf(pierRoute, U("Ayaklar: ") & UnitList() & vbCrLf, "") & n & U(" kaz\u0131k d\u00FC\u011F\u00FCm\u00FCne yay yaz\u0131lacak (") & _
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
    StepSprings = "Springs into " & nm & IIf(pierRoute, " (" & UnitList() & ", each its own)", "") & ": " & n & " pile nodes, gate " & gate & IIf(gate = 1, IIf(keqAvg, " (kinematic k_eq, depth average on every pile)", " (kinematic k_eq per pile)"), " (typed y_EQ)") & _
                  ", vertical " & IIf(vert = 1, "initial", "typed z_EQ") & "." & vbCrLf & msg & vbCrLf & _
                  "The model is not saved: save it in Civil NX after checking." & vbCrLf & IIf(InStr(1, msg, "FAIL", vbBinaryCompare) > 0, "", "OK")
End Function

' springs of every pier of the group; gate 1 takes the sheet's results (one pile group) or each pier's own results file
Private Function GroupSprings(ByVal gate As Long, ByVal vert As Long) As String
    Dim u As Long, s As String, v As Variant, r0 As Range
    For u = 1 To nU
        SelectUnit u
        If gate = 1 Then
            If pierRoute Then
                v = ReadSonuc(SonucFile(SafeName(grpName) & "_" & uName(u)), "")
            Else
                Set r0 = SonucRow()
                If ResultCount(r0) = 0 Then Err.Raise vbObjectError + 80, , ws.Name & ": no k_eq results; run step 2 first."
                v = r0.Resize(ResultCount(r0), NRC).Value
            End If
        End If
        s = s & IIf(u = 1, "", ",") & SpringBody(gate, vert, v)
    Next u
    GroupSprings = s
End Function

' NSPR records "<node>":{...} joined by commas
Private Function SpringBody(ByVal gate As Long, ByVal vert As Long, v As Variant) As String
    Dim kx As Object, ky As Object, i As Long, p As Long, s As Long, k As Long, key As String
    Dim sdx As Double, sdy As Double, kz As Double, d As Double, c As Long, buf() As String, nb As Long, rx As Long, ry As Long
    stage = "SpringBody"
    Set kx = CreateObject("Scripting.Dictionary"): Set ky = CreateObject("Scripting.Dictionary")
    If gate = 1 Then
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
                If Not kx.Exists(key) Then Err.Raise vbObjectError + 81, , UnitText(curU) & ": no k_eq row for pile (i " & pI(p) & ", j " & pJ(p) & "), depth " & JN(d) & " m: the open model differs from the kinematic run."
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
            buf(nb) = QS(CStr(k)) & ":{""ITEMS"":[{""ID"":" & SprId(k) & ",""TYPE"":""LINEAR"",""GROUP_NAME"":" & QS(sprGroup) & ",""FormType"":0,""SDR"":[" & _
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

' ID for the spring of a pile node: the item of the typed group keeps its ID, a node without springs gets 1. Springs of other
' groups only: writing ours over them (same ID) or beside them (both may act) would both be silent, so the step stops
Private Function SprId(ByVal node As Long) As Long
    Dim it As Variant, i As Long, g As String
    it = NodeItems(sprNow, node)
    For i = 1 To UBound(it)
        If JsonStr(it(i), "GROUP_NAME") = sprGroup Then
            If SprId > 0 Then Err.Raise vbObjectError + 84, , "Node " & node & " has two springs in the boundary group '" & sprGroup & "': delete one in Civil NX."
            If InStr(1, it(i), """TYPE"":""LINEAR""", vbBinaryCompare) = 0 Then Err.Raise vbObjectError + 84, , "Node " & node & ": its spring in '" & sprGroup & "' is not linear."
            SprId = CLng(Val(it(i)))
        End If
        g = g & IIf(i = 1, "", ", ") & JsonStr(it(i), "GROUP_NAME")
    Next i
    If SprId = 0 And UBound(it) > 0 Then Err.Raise vbObjectError + 84, , "Node " & node & " has springs in the boundary group " & g & ", none in '" & sprGroup & "' (" & ws.Name & " row " & ayar.Cells(K_SPRGR + 1, 1).Row & "). Type the group whose springs step 3 must change, or delete the old springs in Civil NX. Nothing was sent."
    If SprId = 0 Then SprId = 1
End Function

' read back of step 3: values and group of our item, and no item lost or added on the node
Private Function SpringCheck(ByVal body As String) As String
    Dim resp As String, want As Variant, i As Long, j As Long, k As Long, bad As Long, a As Variant, b As Variant, n As Long, it As Variant, hit As Long, n0 As Long
    If Not Api("GET", "db/NSPR", "", resp) Then SpringCheck = "FAIL: db/NSPR could not be read back.": Exit Function
    resp = Compact(resp)
    want = Split(body, "]}]},")
    For i = 0 To UBound(want)
        k = CLng(Val(Mid$(want(i), 2)))
        a = SdrOf(want(i), 1)
        it = NodeItems(resp, k): hit = 0
        For j = 1 To UBound(it)
            If JsonStr(it(j), "GROUP_NAME") = sprGroup Then
                b = SdrOf(it(j), 1)
                If Near(a(0), b(0)) And Near(a(1), b(1)) And Near(a(2), b(2)) Then hit = hit + 1
            End If
        Next j
        n0 = UBound(NodeItems(sprNow, k)): If n0 = 0 Then n0 = 1
        If hit <> 1 Or UBound(it) <> n0 Then bad = bad + 1
        n = n + 1
    Next i
    SpringCheck = "Read back: " & n & " nodes, " & bad & " off." & IIf(bad > 0, " FAIL", "")
End Function

Private Function Near(ByVal a As Double, ByVal b As Double) As Boolean
    Near = Abs(a - b) <= 0.000001 * IIf(Abs(a) > 1, Abs(a), 1)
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
    dlTyped = AvTxt(K_DLCASE, "")      ' step 1 adds every dead load case of the model (owner 2026-12-19)
    dlCases = dlTyped
    ' row 'Once dusey yuk' is not read: every case holds the dead loads (owner 2026-12-18 / 19)
    nStep = CLng(AvNum(K_NSTEP, "number of load steps"))
    If nStep < 1 Or nStep > 999 Then Err.Raise vbObjectError + 35, , ws.Name & ": the number of load steps must be 1 to 999."
    t = Fold(AvTxt(K_PUSH, "X+Y"))
    pushX = (InStr(1, t, "X", vbBinaryCompare) > 0)
    pushY = (InStr(1, t, "Y", vbBinaryCompare) > 0)
    If Not pushX And Not pushY Then Err.Raise vbObjectError + 35, , ws.Name & ": push directions must hold X and / or Y."
    zTol = AvNum(K_ZTOL, "zero-y tolerance")
    sprGroup = AvTxt(K_SPRGR, "Statik")
    prLabel = AvTxt(K_PRLAB, "")
    curSrc = AvTxt(K_CURSRC, "")
    workDir = AvTxt(K_DIR, "")
    mcbPath = AvTxt(K_MCB, "")
End Sub

' cap load of the typed grid route (the model route takes every pile's own load from step 1)
Private Function DeadLoad() As Double
    Dim v As Variant
    v = Av(K_DLTYP)
    If CellTxt(v) <> "" And IsNumeric(v) Then DeadLoad = CDbl(v): Exit Function
    v = Av(K_DLMOD)
    If CellTxt(v) <> "" And IsNumeric(v) Then DeadLoad = CDbl(v): Exit Function
    Err.Raise vbObjectError + 36, , ws.Name & ": no cap load typed for the grid route."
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

' force of curve row c at q as the links are built: straight from (0, 0) to the first point y > 0, flat after the last; 0 for q <= 0
Private Function LawAt(ys() As Double, ps() As Double, ByVal c As Long, ByVal np As Long, ByVal q As Double) As Double
    Dim i As Long, y0 As Double, p0 As Double
    If q <= 0 Then Exit Function
    For i = 1 To np
        If ys(c, i) > 0 Then
            If q <= ys(c, i) Then LawAt = p0 + (ps(c, i) - p0) * (q - y0) / (ys(c, i) - y0): Exit Function
            y0 = ys(c, i): p0 = ps(c, i)
        End If
    Next i
    LawAt = p0
End Function

Private Function Peak(ps() As Double, ByVal c As Long, ByVal np As Long) As Double
    Dim i As Long
    For i = 1 To np
        If ps(c, i) > Peak Then Peak = ps(c, i)
    Next i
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
    Dim s As String, p As Long, a As Long, b As Long, id As Long, nAll As Long, q As Long, rec As String, u As Long, kn As String, cn As String
    Dim typ As String, nd As Variant, kz As Variant, i As Long, e As Variant, pj As String
    stage = "LoadSnapshot"
    If geoGrid Then
        nU = 1: pierRoute = False: bridgeMdl = False: ReDim uName(1 To 1): uName(1) = grpName
        snapDirTxt = dirP: snapName = "IZGARA"
        GridPiles: curU = 1
        Exit Sub
    End If
    If Len(Dir$(dirP & "\NODE.json")) = 0 Then Err.Raise vbObjectError + 38, , "No snapshot in " & dirP & ": run step 1 with the inertial model open."
    snapDirTxt = dirP
    pj = ReadUtf8(dirP & "\PJCF.json")
    snapName = JsonStr(pj, "FILE_NAME")
    FindUnits pj
    stage = "LoadSnapshot"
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
    oX = sNX: oY = sNY
    ' groups of every pier; elements: only their pile beams and cap plates are kept
    s = Compact(ReadUtf8(dirP & "\GRUP.json"))
    ReDim uKE(1 To nU): ReDim uCE(1 To nU)
    Set kz = CreateObject("Scripting.Dictionary")
    For u = 1 To nU
        kn = kGroup: cn = capGroup
        If pierRoute Then kn = BR_PILE & uName(u): cn = BR_CAP & uName(u)
        uKE(u) = GroupList(s, kn, "E_LIST")
        If IsEmpty(uKE(u)) Then
            If pierRoute And InStr(1, s, """NAME"":""" & BR_PILE, vbBinaryCompare) = 0 Then Err.Raise vbObjectError + 50, , "The bridge model " & snapName & " has no pile group per pier (" & BR_PILE & "<n>): rebuild it with MIDAS_KOPRU 2026-12-19a or later."
            If pierRoute Then Err.Raise vbObjectError + 50, , uName(u) & " of the group '" & grpRowTxt & "' (KIN_GRUP_TABLO No " & grpNo & ") is no pier on piles of the bridge model " & snapName & " (no structure group " & kn & ")."
            Err.Raise vbObjectError + 50, , "The model has no structure group " & kn & " with elements (the piles)."
        End If
        For Each e In uKE(u): kz(e) = 1: Next e
        If capPlates Then
            uCE(u) = GroupList(s, cn, "E_LIST")
            If IsEmpty(uCE(u)) Then Err.Raise vbObjectError + 50, , "The model has no structure group " & cn & " with elements (the footing plates)."
            For Each e In uCE(u): kz(e) = 2: Next e
        End If
    Next u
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
            sEl(id) = Array(typ, nd, NumAfter(rec, 1, """ANGLE"":"), NumAfter(rec, 1, """STYPE"":"), CLng(NumAfter(rec, 1, """SECT"":")))
        End If
        p = q
    Loop
    For u = 1 To nU
        For Each e In uKE(u)
            If Not sEl.Exists(e) Then Err.Raise vbObjectError + 51, , "Element " & e & " of the pile group of " & UnitText(u) & " is not in db/ELEM."
            If sEl(e)(0) <> "BEAM" Then Err.Raise vbObjectError + 51, , "Element " & e & " of the pile group of " & UnitText(u) & " is not a beam."
        Next e
    Next u
    Set sRigd = Nothing
    If Len(Dir$(dirP & "\RIGD.json")) > 0 Then Set sRigd = ParseJson(ReadUtf8(dirP & "\RIGD.json"))
    SelectUnit 1
End Sub

' ---- piers of the group ----
' the bridge model of MIDAS_KOPRU with piles + a pier group of KIN_GRUP_TABLO (Kaynak 8'8): the piers of 'Grup Adi', each
' with its own groups SG_KAZIK_P<n> / SG_TEMEL_P<n>; every other case: one pile group, the typed names (rows 7 / 9)
Private Sub FindUnits(ByVal pj As String)
    Dim cm As String, tb As Range, i As Long, src As String, c As Collection, a As Variant, d As Object
    stage = "FindUnits"
    cm = JsonStr(pj, "COMMENT")
    bridgeMdl = (InStr(1, cm, BR_ID, vbTextCompare) > 0 And InStr(1, cm, BR_TAG, vbTextCompare) > 0)
    On Error Resume Next
    Set tb = ws.Parent.Names("KIN_GRUP_TABLO").RefersToRange
    On Error GoTo 0
    grpRowTxt = ""
    If Not tb Is Nothing Then
        For i = 1 To tb.Rows.Count
            If CellTxt(tb.Cells(i, 1).Value) = CStr(grpNo) Then grpRowTxt = CellTxt(tb.Cells(i, 2).Value): src = CellTxt(tb.Cells(i, 4).Value): Exit For
        Next i
    End If
    pierRoute = (bridgeMdl And src = "8'8")
    If Not pierRoute Then
        nU = 1: ReDim uName(1 To 1): uName(1) = grpName
        If src = "8'8" Then Warn "Group " & grpNo & " is a pier group, the model is not the bridge model of MIDAS_KOPRU with piles: the typed pile group " & kGroup & " is used."
        Exit Sub
    End If
    Set c = Expand(grpRowTxt)
    If c.Count = 0 Then Err.Raise vbObjectError + 50, , "KIN_GRUP_TABLO No " & grpNo & ": 'Grup Adi' is empty; type the piers of the group, e.g. P1,P2,P5."
    Set d = CreateObject("Scripting.Dictionary")
    ReDim uName(1 To c.Count)
    For Each a In c
        If PierNo(CStr(a)) = 0 Then Err.Raise vbObjectError + 50, , "KIN_GRUP_TABLO No " & grpNo & ": '" & a & "' in 'Grup Adi' is not a pier name (P<n>)."
        If d.Exists(CStr(a)) Then Err.Raise vbObjectError + 50, , "KIN_GRUP_TABLO No " & grpNo & ": " & a & " is twice in 'Grup Adi'."
        d(CStr(a)) = 1
        uName(d.Count) = CStr(a)
    Next a
    nU = c.Count
End Sub

Private Function PierNo(ByVal a As String) As Long
    If Left$(a, 1) <> "P" Or Len(a) < 2 Or Len(a) > 4 Then Exit Function
    If Mid$(a, 2) Like "*[!0-9]*" Then Exit Function
    PierNo = CLng(Mid$(a, 2))
End Function

' "P24, P26-P32" -> P24, P26, P27 ... P32 (as MIDAS_YAY_GONDER)
Private Function Expand(ByVal t As String) As Collection
    Dim p As Variant, q As Variant, i As Long, a As String, done As Boolean
    Set Expand = New Collection
    For Each p In Split(Replace(t, ";", ","), ",")
        a = UCase$(Trim$(CStr(p))): done = False
        If a <> "" Then
            q = Split(a, "-")
            If UBound(q) = 1 Then
                If PierNo(Trim$(q(0))) > 0 And PierNo(Trim$(q(1))) >= PierNo(Trim$(q(0))) Then
                    For i = PierNo(Trim$(q(0))) To PierNo(Trim$(q(1))): Expand.Add "P" & i: Next i
                    done = True
                End If
            End If
            If Not done Then Expand.Add a
        End If
    Next p
End Function

Private Function UnitList() As String
    Dim u As Long
    For u = 1 To nU: UnitList = UnitList & IIf(u = 1, "", ", ") & uName(u): Next u
End Function

Private Function UnitText(ByVal u As Long) As String
    UnitText = IIf(pierRoute, "Pier ", "Group ") & uName(u)
End Function

' file name part of one pier
Private Function UnitTag(ByVal u As Long) As String
    UnitTag = SafeName(grpName) & IIf(pierRoute, "_" & uName(u), "")
End Function

Private Sub SelectUnit(ByVal u As Long)
    curU = u
    If geoGrid Then Exit Sub
    sKazikE = uKE(u)
    If capPlates Then sCapE = uCE(u)
    If pierRoute Then PierFrame
    ModelPiles
End Sub

' a pier of the bridge model in its own frame, as MIDAS_TEMEL draws it: X along the bridge, Y along the cap, origin at the
' middle of the piles. MIDAS_KOPRU turns the pile beams by ANGLE = -phi, and their springs follow the same axes (db/SKEW)
Private Sub PierFrame()
    Dim e As Variant, n As Variant, k As Long, cx As Double, cy As Double, m As Long, f As Double, ang As Double, dx As Double, dy As Double
    ang = sEl(sKazikE(0))(2)
    For Each e In sKazikE
        If Abs(sEl(e)(2) - ang) > 0.001 Then Err.Raise vbObjectError + 52, , UnitText(curU) & ": the pile beams have different ANGLE values (" & JN(ang) & " / " & JN(sEl(e)(2)) & ")."
        For Each n In sEl(e)(1)
            If Val(n) <> 0 Then k = sNid(CLng(Val(n))): cx = cx + oX(k): cy = cy + oY(k): m = m + 1
        Next n
    Next e
    cx = cx / m: cy = cy / m
    unitAng = -ang
    f = unitAng * Atn(1) / 45#
    For Each e In sKazikE: TurnNodes e, cx, cy, f: Next e
    If capPlates Then
        For Each e In sCapE
            If Not sEl.Exists(e) Then Err.Raise vbObjectError + 54, , "Cap plate " & e & " is not in db/ELEM."
            TurnNodes e, cx, cy, f
        Next e
    End If
End Sub

Private Sub TurnNodes(ByVal e As Long, ByVal cx As Double, ByVal cy As Double, ByVal f As Double)
    Dim n As Variant, k As Long, dx As Double, dy As Double
    For Each n In sEl(e)(1)
        If Val(n) <> 0 Then
            If Not sNid.Exists(CLng(Val(n))) Then Err.Raise vbObjectError + 52, , "Element " & e & ": node missing in db/NODE."
            k = sNid(CLng(Val(n)))
            dx = oX(k) - cx: dy = oY(k) - cy
            sNX(k) = Round(dx * Cos(f) + dy * Sin(f), 5): sNY(k) = Round(-dx * Sin(f) + dy * Cos(f), 5)
        End If
    Next n
End Sub

' every pier against the KKZE sheet: spacing, full grid, one layout in the group, D of the section, depth of the curves and
' of the profile (deepest tip of the group); a pier stops, the one typed pile group (may be irregular) warns
Private Function CheckGroup(ByVal needDepth As Boolean) As String
    Dim u As Long, nx As Long, ny As Long, nx1 As Long, ny1 As Long, t As String, tip As Double, w As String, sec As String, d As Double
    Dim offX As Double, offY As Double, gapX As Double, gapY As Double
    If Not geoGrid Then
        If Len(Dir$(snapDirTxt & "\SECT.json")) > 0 Then sec = Compact(ReadUtf8(snapDirTxt & "\SECT.json"))
    End If
    For u = 1 To nU
        SelectUnit u
        stage = "CheckGroup " & UnitText(u)
        nx = UBound(rowX) + 1: ny = UBound(rowY) + 1
        If pDep(1, nPN \ nP - 1) > tip Then tip = pDep(1, nPN \ nP - 1): w = UnitText(u)
        If Not geoGrid Then
            t = ""
            Gaps rowX, gSX, offX, gapX: Gaps rowY, gSY, offY, gapY
            If bridgeMdl And Not pierRoute And (gapX > 3 * gSX Or gapY > 3 * gSY) Then Err.Raise vbObjectError + 56, , "The pile group " & kGroup & " of the bridge model holds more than one foundation (rows " & JN(Round(IIf(gapX > gapY, gapX, gapY), 2)) & " m apart): use the abutment's own model."
            If offX > 0.01 Then t = t & "sX on the sheet " & JN(gSX) & " m, the rows are off it by " & JN(Round(offX, 3)) & " m. "
            If offY > 0.01 Then t = t & "sY on the sheet " & JN(gSY) & " m, the rows are off it by " & JN(Round(offY, 3)) & " m. "
            If nx * ny <> nP Then t = t & nP & " piles do not fill the grid " & nx & " x " & ny & ". "
            If sec <> "" Then
                d = SectD(sec, sEl(sKazikE(0))(4))
                If d = 0 Then
                    Warn UnitText(u) & ": the pile diameter could not be read from section " & sEl(sKazikE(0))(4) & "."
                ElseIf Abs(d - gD) > 0.001 Then
                    t = t & "D on the sheet " & JN(gD) & " m, in the model " & JN(d) & " m. "
                End If
            End If
            If t <> "" Then
                If pierRoute Then Err.Raise vbObjectError + 56, , UnitText(u) & ": " & t
                Warn UnitText(u) & ": " & t
            End If
            If u = 1 Then nx1 = nx: ny1 = ny
            If nx <> nx1 Or ny <> ny1 Then Err.Raise vbObjectError + 56, , UnitText(u) & " has " & nx & " x " & ny & " piles, " & UnitText(1) & " " & nx1 & " x " & ny1 & ": one layout per group."
        End If
        CheckGroup = CheckGroup & "  " & UnitText(u) & ": " & nP & " piles (" & nx & " x " & ny & "), " & nPN & " pile nodes, segment " & JN(Round(segL, 4)) & " m, length " & JN(pDep(1, nPN \ nP - 1)) & " m, cap " & _
                     IIf(capPlates, UBound(sCapE) + 1 & " plates", "rigid") & IIf(pierRoute, ", turned " & JN(Round(unitAng, 3)) & " deg", "") & "." & vbCrLf
    Next u
    If needDepth Then
        t = ""
        If pfD(pfN) < tip - 0.001 Then t = t & "the free-field profile ends at " & JN(pfD(pfN)) & " m. "
        d = segL: If pyN > 1 Then d = pyD(pyN) - pyD(pyN - 1)
        If pyD(pyN) + d < tip - 0.001 Then t = t & "the last p-y curve is at " & JN(pyD(pyN)) & " m. "
        If tzN > 0 Then If tzBot(tzN) < tip - 0.001 Then t = t & "the last t-z layer ends at " & JN(tzBot(tzN)) & " m. "
        If t <> "" Then Err.Raise vbObjectError + 57, , "The deepest pile tip (" & w & ") is at " & JN(tip) & " m: " & t
    End If
End Function

' largest difference of the row gaps from s, and the largest gap
Private Sub Gaps(a() As Double, ByVal s As Double, ByRef off As Double, ByRef gap As Double)
    Dim i As Long
    off = 0: gap = 0
    For i = 1 To UBound(a)
        If Abs(a(i) - a(i - 1) - s) > off Then off = Abs(a(i) - a(i - 1) - s)
        If a(i) - a(i - 1) > gap Then gap = a(i) - a(i - 1)
    Next i
End Sub

' first size of section id in the compacted db/SECT answer (solid round: D); 0 = not found
Private Function SectD(ByRef s As String, ByVal id As Long) As Double
    Dim p As Long, q As Long, e As Long
    p = InStr(1, s, """" & id & """:{""SECTTYPE"":", vbBinaryCompare)
    If p = 0 Then Exit Function
    e = InStr(p + 5, s, """SECTTYPE"":", vbBinaryCompare)
    e = InStr(e + 5, s, """SECTTYPE"":", vbBinaryCompare): If e = 0 Then e = Len(s)
    q = InStr(p, s, """vSIZE"":[", vbBinaryCompare)
    If q = 0 Or q > e Then Exit Function
    If InStr(1, Mid$(s, p, e - p), """SHAPE"":""SR""", vbBinaryCompare) = 0 Then Exit Function
    SectD = Val(Mid$(s, q + 9, 30))
End Function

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
    If xa < xb - 0.0005 Then Less = True: Exit Function
    If xa > xb + 0.0005 Then Exit Function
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
    Dim xs As Object, ys As Object, k As Long
    Set xs = CreateObject("Scripting.Dictionary"): Set ys = CreateObject("Scripting.Dictionary")
    For k = 1 To nP
        xs(Round(pX(k), 3)) = 1: ys(Round(pY(k), 3)) = 1
    Next k
    rowX = SortedD(xs): rowY = SortedD(ys)
    ReDim pI(1 To nP): ReDim pJ(1 To nP): ReDim pRX(1 To nP): ReDim pRY(1 To nP)
    For k = 1 To nP
        pI(k) = IndexD(rowX, Round(pX(k), 3)): pJ(k) = IndexD(rowY, Round(pY(k), 3))
        pRX(k) = UBound(rowX) - pI(k) + 1: pRY(k) = UBound(rowY) - pJ(k) + 1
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
    Dim p As Long, s As Long, k As Long, ns As Long, e As Long, i As Long, nd As Variant, el As Variant
    Dim capN As Object, kk As Variant, nn As Long, c As Long, links As Variant, gAX As Long, gPX As Long, gAY As Long, gPY As Long, g As Long
    Dim funcs As Object, ek As Long, kz As Double, ux As Double, uy As Double, d As Double, x As Double, y As Double, z As Double, xc As Double, yc As Double
    Dim f0 As String, pCap() As Long, sl As Object, fz As Object, mX As Object, mY As Object, v As String
    stage = "BuildKinematic"
    Set tbl = CreateObject("Scripting.Dictionary")
    ns = nPN \ nP - 1
    TAdd "UNIT", "1", "{""FORCE"":""KN"",""DIST"":""M"",""HEAT"":""J"",""TEMPER"":""C""}"
    TAdd "MATL", "1", "{""TYPE"":""CONC"",""NAME"":""C30 (W=0)"",""HE_SPEC"":0,""HE_COND"":0,""bMASS_DENS"":false,""DAMP_RAT"":0.05," & _
                    """PARAM"":[{""P_TYPE"":2,""ELAST"":" & JN(gE) & ",""POISN"":0.2,""THERMAL"":1e-05,""DEN"":0}]}"
    TAdd "SECT", "1", "{""SECTTYPE"":""DBUSER"",""SECT_NAME"":""KAZIK"",""SECT_BEFORE"":{""OFFSET_PT"":""CC"",""OFFSET_CENTER"":0,""USER_OFFSET_REF"":0," & _
                    """HORZ_OFFSET_OPT"":0,""USERDEF_OFFSET_YI"":0,""VERT_OFFSET_OPT"":0,""USERDEF_OFFSET_ZI"":0,""USE_SHEAR_DEFORM"":true," & _
                    """USE_WARPING_EFFECT"":false,""SHAPE"":""SR"",""DATATYPE"":2,""SECT_I"":{""vSIZE"":[" & JN(gD) & ",0,0,0,0,0,0,0,0,0]}}}"
    ReDim pCap(1 To nP)
    Set sl = CreateObject("Scripting.Dictionary"): Set fz = CreateObject("Scripting.Dictionary")
    Set mX = CreateObject("Scripting.Dictionary"): Set mY = CreateObject("Scripting.Dictionary")
    If capPlates Then
        ' the footing plates; nothing above the cap is copied (owner 2026-12-18)
        Set capN = CreateObject("Scripting.Dictionary")
        TAdd "THIK", "1", "{""NAME"":""CAP"",""TYPE"":""VALUE"",""bINOUT"":false,""T_IN"":" & JN(capT) & ",""T_OUT"":0,""O_VALUE"":0}"
        For i = 0 To UBound(sCapE)
            e = sCapE(i)
            If Not sEl.Exists(e) Then Err.Raise vbObjectError + 54, , "Cap plate " & e & " is not in db/ELEM."
            el = sEl(e): nd = el(1)
            TAdd "ELEM", CStr(e), "{""TYPE"":""PLATE"",""MATL"":1,""SECT"":1,""NODE"":[" & Join(nd, ",") & "],""ANGLE"":0,""STYPE"":" & JN(el(3)) & "}"
            For k = 0 To UBound(nd)
                nn = CLng(Val(nd(k)))
                If nn <> 0 Then
                    If Not capN.Exists(nn) Then
                        CheckNo nn
                        TAdd "NODE", CStr(nn), "{""X"":" & JN(sNX(sNid(nn))) & ",""Y"":" & JN(sNY(sNid(nn))) & ",""Z"":" & JN(sNZ(sNid(nn))) & "}"
                        capN(nn) = 1
                    End If
                End If
            Next k
        Next i
        CapNodes capN, pCap
        For p = 1 To nP
            k = pCap(p)
            fz(k) = fz(k) + dlP(p)
            ' a head beside its plate node (rigid link): the load keeps its place at the head
            mX(k) = mX(k) + dlP(p) * (pY(p) - sNY(sNid(k))): mY(k) = mY(k) - dlP(p) * (pX(p) - sNX(sNid(k)))
            If k <> pHead(p) Then sl(k) = sl(k) & IIf(sl(k) = "", "", ",") & pHead(p)
        Next p
    Else
        For p = 1 To nP: xc = xc + pX(p) / nP: yc = yc + pY(p) / nP: Next p
        TAdd "NODE", "1", "{""X"":" & JN(xc) & ",""Y"":" & JN(yc) & ",""Z"":" & JN(sNZ(sNid(pHead(1)))) & "}"
        For p = 1 To nP
            sl(1) = sl(1) & IIf(sl(1) = "", "", ",") & pHead(p)
            fz(1) = fz(1) + dlP(p)
            mX(1) = mX(1) + dlP(p) * (pY(p) - yc): mY(1) = mY(1) - dlP(p) * (pX(p) - xc)
        Next p
    End If
    For Each kk In sl.Keys
        TAdd "RIGD", CStr(kk), "{""ITEMS"":[{""ID"":1,""GROUP_NAME"":""KIN"",""DOF"":111111,""S_NODE"":[" & sl(kk) & "]}]}"
    Next kk
    TAdd "BNGR", "1", "{""NAME"":""KIN"",""AUTOTYPE"":0}"
    TAdd "SECF", "1", "{""ITEMS"":[{""ID"":1,""GROUP_NAME"":""KIN"",""AREA_SF"":1,""ASY_SF"":1,""ASZ_SF"":1,""IXX_SF"":1,""IYY_SF"":" & JN(gEI) & _
                    ",""IZZ_SF"":" & JN(gEI) & ",""WGT_SF"":1,""W_SF"":1,""IPART"":1,""bDiffIJ"":false}]}"
    Set funcs = CreateObject("Scripting.Dictionary")
    ReDim gnMeta(1 To nPN)
    ek = 0
    For p = 1 To nP
        For s = 0 To ns - 1
            e = pElem(p, s): el = sEl(e)
            TAdd "ELEM", CStr(e), "{""TYPE"":""BEAM"",""MATL"":1,""SECT"":1,""NODE"":[" & Join(el(1), ",") & "],""ANGLE"":" & JN(IIf(pierRoute, 0, el(2))) & ",""STYPE"":" & JN(el(3)) & "}"
        Next s
        For s = 0 To ns
            k = pNode(p, s): d = pDep(p, s)
            CheckNo k
            x = sNX(sNid(k)): y = sNY(sNid(k)): z = sNZ(sNid(k))
            f0 = "{""X"":" & JN(x) & ",""Y"":" & JN(y) & ",""Z"":" & JN(z) & "}"
            If Not capPlates Then
                TAdd "NODE", CStr(k), f0
            ElseIf Not capN.Exists(k) Then
                TAdd "NODE", CStr(k), f0
            End If
            gAX = SER_AX + k: gPX = SER_PX + k: gAY = SER_AY + k: gPY = SER_PY + k
            GroundNode gAX, x - OFF, y, z
            GroundNode gPX, x + OFF, y, z
            GroundNode gAY, x, y - OFF, z
            GroundNode gPY, x, y + OFF, z
            c = NearestCurve(d)
            links = Array(Array(k, gAX, 1#), Array(gPX, k, pmX(Min4(pRX(p)))), Array(k, gAY, 1#), Array(gPY, k, pmY(Min4(pRY(p)))))
            For i = 0 To 3
                ek = ek + 1
                MlLink ek, links(i)(0), links(i)(1), FuncId(funcs, c, CDbl(links(i)(2)))
            Next i
            kz = VertK(d, (s = ns), 1)
            ux = ProfileAt(d, 1): uy = ProfileAt(d, 2)
            If pushX Then TAdd "SDSP", CStr(gAX), "{""ITEMS"":[{""ID"":1,""LCNAME"":""" & LC_X & """,""GROUP_NAME"":"""",""VALUES"":[{""OPT_FLAG"":true,""DISPLACEMENT"":" & JN(ux) & "}" & _
                                  ",{""OPT_FLAG"":false,""DISPLACEMENT"":0},{""OPT_FLAG"":false,""DISPLACEMENT"":0},{""OPT_FLAG"":false,""DISPLACEMENT"":0}" & _
                                  ",{""OPT_FLAG"":false,""DISPLACEMENT"":0},{""OPT_FLAG"":false,""DISPLACEMENT"":0}]}]}"
            If pushY Then TAdd "SDSP", CStr(gAY), "{""ITEMS"":[{""ID"":1,""LCNAME"":""" & LC_Y & """,""GROUP_NAME"":"""",""VALUES"":[{""OPT_FLAG"":false,""DISPLACEMENT"":0}" & _
                                  ",{""OPT_FLAG"":true,""DISPLACEMENT"":" & JN(uy) & "},{""OPT_FLAG"":false,""DISPLACEMENT"":0},{""OPT_FLAG"":false,""DISPLACEMENT"":0}" & _
                                  ",{""OPT_FLAG"":false,""DISPLACEMENT"":0},{""OPT_FLAG"":false,""DISPLACEMENT"":0}]}]}"
            gnMeta((p - 1) * (ns + 1) + s + 1) = Array(p, s, c, pmX(Min4(pRX(p))), pmY(Min4(pRY(p))), ux, uy, kz)
        Next s
    Next p
    ' vertical links: pile node -> fixed ground node below (settlement = shortening = negative branch), t-z in both senses
    ' at every pile node, Q-z in compression only at the tip; each on its own ground node (one multilinear link per node pair)
    For p = 1 To nP
        For s = 0 To ns
            k = pNode(p, s): d = pDep(p, s)
            x = sNX(sNid(k)): y = sNY(sNid(k)): z = sNZ(sNid(k))
            If tzN > 0 Then
                g = SER_TZ + k
                GroundNode g, x, y, z - OFF
                ek = ek + 1
                MlLink ek, k, g, TzFunc(funcs, TzLayer(d))
            End If
            If s = ns Then
                g = SER_QZ + k
                GroundNode g, x, y, z - 1.5 * OFF
                ek = ek + 1
                MlLink ek, k, g, QzFunc(funcs)
            End If
        Next s
    Next p
    ' load steps, material nonlinear only (MATL: no P-delta, measured 2026-12-19); no LDSQ: every case starts from zero; increment = push case - DL
    TAdd "NLCT", "1", "{""NONLINEAR_TYPE"":""MATL"",""ITERATION_METHOD"":""NEWTON"",""NUMBER_STEPS"":" & nStep & ",""MAX_ITERATIONS"":50," & _
                    """OPT_ENERGY_NORM"":false,""OPT_DISPLACEMENT_NORM"":true,""DISPLACEMENT_NORM"":0.001,""OPT_FORCE_NORM"":false}"
    TAdd "STLD", "1", "{""NAME"":""" & LC_DL & """,""TYPE"":""USER"",""DESC"":" & QS(Replace(dlCases, ",", "+") & " at the pile heads") & "}"
    If pushX Then TAdd "STLD", "2", "{""NAME"":""" & LC_X & """,""TYPE"":""USER"",""DESC"":" & QS("DL + free-field profile X (" & prLabel & ")") & "}"
    If pushY Then TAdd "STLD", "3", "{""NAME"":""" & LC_Y & """,""TYPE"":""USER"",""DESC"":" & QS("DL + free-field profile Y (" & prLabel & ")") & "}"
    For Each kk In fz.Keys
        i = 0: v = ""
        For Each nd In Split(LC_DL & IIf(pushX, "," & LC_X, "") & IIf(pushY, "," & LC_Y, ""), ",")
            i = i + 1
            v = v & IIf(i = 1, "", ",") & "{""ID"":" & i & ",""LCNAME"":""" & nd & """,""GROUP_NAME"":"""",""FX"":0,""FY"":0,""FZ"":" & JN(fz(kk)) & _
                ",""MX"":" & JN(Round(mX(kk), 6)) & ",""MY"":" & JN(Round(mY(kk), 6)) & ",""MZ"":0}"
        Next nd
        TAdd "CNLD", CStr(kk), "{""ITEMS"":[" & v & "]}"
    Next kk
End Sub

' cap node of every pile: the plate node straight above the head, else the rigid-link master of the head when it is a plate node
Private Sub CapNodes(capN As Object, pCap() As Long)
    Dim p As Long, kk As Variant, k As Long, best As Double, dz As Double, it As Variant, q As Variant, mst As Object
    Set mst = CreateObject("Scripting.Dictionary")
    If Not sRigd Is Nothing Then
        If sRigd.Exists("RIGD") Then
            For Each kk In sRigd("RIGD").Keys
                If capN.Exists(CLng(kk)) Then
                    For Each it In sRigd("RIGD")(kk)("ITEMS")
                        If Not IsEmpty(it("S_NODE")) Then
                            For Each q In it("S_NODE"): mst(CLng(q)) = CLng(kk): Next q
                        End If
                    Next it
                End If
            Next kk
        End If
    End If
    For p = 1 To nP
        If capN.Exists(pHead(p)) Then
            pCap(p) = pHead(p)
        Else
            best = 1E+30
            For Each kk In capN.Keys
                k = sNid(kk)
                If Abs(sNX(k) - pX(p)) < 0.01 Then
                    If Abs(sNY(k) - pY(p)) < 0.01 Then
                        dz = Abs(sNZ(k) - sNZ(sNid(pHead(p))))
                        If dz < best Then best = dz: pCap(p) = kk
                    End If
                End If
            Next kk
            If pCap(p) = 0 And mst.Exists(pHead(p)) Then pCap(p) = mst(pHead(p))
            If pCap(p) = 0 Then Err.Raise vbObjectError + 55, , UnitText(curU) & ": no cap plate node above pile head " & pHead(p) & ": the head would hang free under the plates."
        End If
    Next p
End Sub

Private Sub CheckNo(ByVal k As Long)
    If k >= SER_AX Then Err.Raise vbObjectError + 58, , "Node " & k & " of the inertial model is " & SER_AX & " or more: the ground nodes of the kinematic model take these numbers."
End Sub

Private Sub GroundNode(ByVal k As Long, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    TAdd "NODE", CStr(k), "{""X"":" & JN(x) & ",""Y"":" & JN(y) & ",""Z"":" & JN(z) & "}"
    TAdd "CONS", CStr(k), "{""ITEMS"":[{""ID"":1,""GROUP_NAME"":""KIN"",""CONSTRAINT"":""1111110""}]}"
End Sub

Private Sub MlLink(ByVal ek As Long, ByVal n1 As Long, ByVal n2 As Long, ByVal f As Long)
    TAdd "ELNK", CStr(ek), "{""NODE"":[" & n1 & "," & n2 & "],""ANGLE"":0,""LINK"":""MULTILINEAR"",""DIR"":0,""MLFC"":" & f & ",""DRENDI"":0.5,""BNGR_NAME"":""KIN""}"
End Sub

Private Function Min4(ByVal r As Long) As Long
    Min4 = IIf(r > 4, 4, r)
End Function

' multilinear law of curve c x factor f (one-sided, compression; flat (1, 0) point after (0, 0), M-K1)
Private Function FuncId(funcs As Object, ByVal c As Long, ByVal f As Double) As Long
    Dim key As String
    key = c & "|" & Format$(Round(f, 6), "0.000000")
    If funcs.Exists(key) Then FuncId = funcs(key): Exit Function
    FuncId = funcs.Count + 1
    funcs(key) = FuncId
    TAdd "MLFC", CStr(FuncId), "{""NAME"":" & QS("PY" & JN(pyD(c)) & "_" & F4(f)) & ",""TYPE"":""FORCE"",""SYMM"":false,""FUNC_ID"":0,""ITEMS"":[" & OneSided(pyY, pyP, c, pyNp(c), f * segL) & "]}"
End Function

Private Function OneSided(ys() As Double, ps() As Double, ByVal c As Long, ByVal np As Long, ByVal ff As Double) As String
    Dim i As Long, i1 As Long, it As String
    For i = 1 To np
        If ys(c, i) > 0 Then i1 = i: Exit For
    Next i
    it = "{""X"":" & JN(-(ys(c, np) + 1#)) & ",""Y"":" & JN(-ps(c, np) * ff) & "}"
    For i = np To i1 Step -1
        it = it & ",{""X"":" & JN(-ys(c, i)) & ",""Y"":" & JN(-ps(c, i) * ff) & "}"
    Next i
    OneSided = it & ",{""X"":0,""Y"":0},{""X"":1,""Y"":0}"
End Function

' Q-z of the tip: compression only, no length
Private Function QzFunc(funcs As Object) As Long
    If funcs.Exists("QZ") Then QzFunc = funcs("QZ"): Exit Function
    QzFunc = funcs.Count + 1
    funcs("QZ") = QzFunc
    TAdd "MLFC", CStr(QzFunc), "{""NAME"":""QZ"",""TYPE"":""FORCE"",""SYMM"":false,""FUNC_ID"":0,""ITEMS"":[" & OneSided(qzZ, qzQ, 1, qzNp, 1#) & "]}"
End Function

' t-z of layer L x segment length, the same in both senses; flat after the last point
Private Function TzFunc(funcs As Object, ByVal L As Long) As Long
    Dim i As Long, it As String, key As String
    key = "TZ" & JN(tzTop(L)) & "-" & JN(tzBot(L))
    If funcs.Exists(key) Then TzFunc = funcs(key): Exit Function
    TzFunc = funcs.Count + 1
    funcs(key) = TzFunc
    it = "{""X"":0,""Y"":0}"
    For i = 1 To tzNp(L)
        If tzZ(L, i) > 0 Then it = it & ",{""X"":" & JN(tzZ(L, i)) & ",""Y"":" & JN(tzT(L, i) * segL) & "}"
    Next i
    it = it & ",{""X"":" & JN(tzZ(L, tzNp(L)) + 1#) & ",""Y"":" & JN(tzT(L, tzNp(L)) * segL) & "}"
    TAdd "MLFC", CStr(TzFunc), "{""NAME"":" & QS(key) & ",""TYPE"":""FORCE"",""SYMM"":true,""FUNC_ID"":0,""ITEMS"":[" & it & "]}"
End Function

' f with 4 decimals and a point (Python '{:.4f}')
Private Function F4(ByVal f As Double) As String
    Dim v As Long
    v = CLng(Round(f * 10000#))
    F4 = IIf(v < 0, "-", "") & CStr(Abs(v) \ 10000) & "." & Right$("0000" & CStr(Abs(v) Mod 10000), 4)
End Function

' dry run: one file per table {"Assign":{...}}
Private Sub WriteTables(ByVal outDir As String)
    Dim t As Variant
    stage = "WriteTables"
    MakeDirs outDir
    For Each t In Split(ORDER_T, ",")
        If tbl.Exists(t) Then WriteText outDir & "\" & t & ".json", "{""Assign"":{" & JoinCol(tbl(t), 1, tbl(t).Count) & "}}"
    Next t
    WriteText outDir & "\summary.txt", "piles " & nP & ", pile nodes " & nPN & ", nodes " & tbl("NODE").Count & ", links " & tbl("ELNK").Count & _
              ", laws " & tbl("MLFC").Count & ", segment " & JN(segL) & " m, head loads " & JN(Round(-SumP(), 1)) & " kN" & vbCrLf & warnText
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
    For Each t In Split("NODE,ELEM,CONS,RIGD,MLFC,ELNK,STLD,CNLD,SDSP,NLCT", ",")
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

' state DL: equilibrium, vertical links on their laws, pile axials against the inertial model
Private Function ReadDead() As String
    Dim p As Long, k As String, a As Double, w As Double, wp As Long
    stage = "ReadDead"
    Set hvDL = HeadVals(LC_DL & "(ST)")
    ReadDead = CheckVertical(LC_DL)
    CheckLateral LC_DL, "X"
    CheckLateral LC_DL, "Y"
    For p = 1 To nP
        k = pElem(p, 0) & "|" & pHead(p)
        If Not hvDL.Exists(k) Then Err.Raise vbObjectError + 43, , LC_DL & ": no beam force of element " & pElem(p, 0) & " at its head node " & pHead(p) & "."
        If dlN(p) <> 0 Then
            a = Abs(hvDL(k)(0) / dlN(p) - 1)
            If a > w Then w = a: wp = p
        End If
    Next p
    If wp > 0 Then ReadDead = ReadDead & "; pile head axials within " & Format$(w * 100, "0.0") & " % of the inertial model"
    If w > 0.1 Then Warn UnitText(curU) & ": DL axial of pile element " & pElem(wp, 0) & " is " & Format$(-hvDL(pElem(wp, 0) & "|" & pHead(wp))(0), "0.0") & " kN, " & Format$(-dlN(wp), "0.0") & " in the inertial model (the largest of the differences over 10 %)."
End Function

' p-y links of one case in a direction without a profile (case DL: both, a push: across it): on their laws. The DL state and
' the cross direction go into the pile-head increments, so a link that did not converge there counts too
Private Sub CheckLateral(ByVal lcN As String, ByVal dirn As String)
    Dim w As Object, rP As Object, rA As Object, p As Long, s As Long, ns As Long, k As Long, c As Long, n As Long, m As Variant, lc As String, sP As Long, sA As Long
    lc = lcN & "(ST)"
    sP = IIf(dirn = "X", SER_PX, SER_PY): sA = IIf(dirn = "X", SER_AX, SER_AY)
    Set w = TabVals("DISPLACEMENTG", "D" & dirn, 0, lc, 0)
    Set rP = TabVals("REACTIONG", "F" & dirn, sP, lc, 0)
    Set rA = TabVals("REACTIONG", "F" & dirn, sA, lc, 0)
    NeedAll w, nPN, lcN, "pile displacements D" & dirn
    NeedAll rP, nPN, lcN, "passive reactions F" & dirn
    NeedAll rA, nPN, lcN, "active reactions F" & dirn
    LawReset
    ns = nPN \ nP - 1
    For p = 1 To nP
        For s = 0 To ns
            n = n + 1: m = gnMeta(n): k = pNode(p, s): c = m(2)
            LawTest Abs(rP(sP + k)), LawAt(pyY, pyP, c, pyNp(c), w(k)) * m(IIf(dirn = "X", 3, 4)) * segL, Peak(pyP, c, pyNp(c)) * segL, "passive p-y node " & k & " (" & dirn & ")"
            LawTest Abs(rA(sA + k)), LawAt(pyY, pyP, c, pyNp(c), -w(k)) * segL, Peak(pyP, c, pyNp(c)) * segL, "active p-y node " & k & " (" & dirn & ")"
        Next s
    Next p
    LawStop lcN
End Sub

' t-z and Q-z reactions of one case: in balance with the head loads (0.5 %) and on their laws
Private Function CheckVertical(ByVal lcN As String) As String
    Dim dz As Object, rt As Object, rq As Object, p As Long, s As Long, ns As Long, k As Long, L As Long, w As Double, st As Double, sq As Double, tip As Long, f As Double
    Set dz = TabVals("DISPLACEMENTG", "DZ", 0, lcN & "(ST)", 0)
    NeedAll dz, nPN, lcN, "displacements DZ"
    If tzN > 0 Then
        Set rt = TabVals("REACTIONG", "FZ", SER_TZ, lcN & "(ST)", 0)
        NeedAll rt, nPN, lcN, "t-z reactions"
    End If
    Set rq = TabVals("REACTIONG", "FZ", SER_QZ, lcN & "(ST)", 2)
    NeedAll rq, nP, lcN, "Q-z reactions"
    LawReset
    ns = nPN \ nP - 1
    For p = 1 To nP
        For s = 0 To ns
            k = pNode(p, s): w = -dz(k)
            If tzN > 0 Then
                L = TzLayer(pDep(p, s))
                f = LawAt(tzZ, tzT, L, tzNp(L), Abs(w)) * segL * Sgn(w)
                LawTest rt(SER_TZ + k), f, Peak(tzT, L, tzNp(L)) * segL, "t-z node " & k
                st = st + rt(SER_TZ + k)
            End If
        Next s
        tip = pNode(p, ns)
        LawTest rq(SER_QZ + tip), LawAt(qzZ, qzQ, 1, qzNp, -dz(tip)), Peak(qzQ, 1, qzNp), "Q-z node " & tip
        sq = sq + rq(SER_QZ + tip)
    Next p
    LawStop lcN
    If Abs(st + sq + SumP()) > 0.005 * Abs(SumP()) + 1 Then Err.Raise vbObjectError + 44, , UnitText(curU) & ", " & lcN & ": t-z + Q-z reactions " & Format$(st + sq, "0.0") & " kN against " & Format$(-SumP(), "0.0") & " kN of head loads: not in balance, nothing was written for it."
    CheckVertical = lcN & ": t-z " & Format$(st, "0.0") & " + Q-z " & Format$(sq, "0.0") & " = " & Format$(st + sq, "0.0") & " kN (head loads " & Format$(-SumP(), "0.0") & ")"
End Function

Private Sub NeedAll(d As Object, ByVal n As Long, ByVal lcN As String, ByVal what As String)
    If d.Count <> n Then Err.Raise vbObjectError + 41, , UnitText(curU) & ", " & lcN & ": " & d.Count & " of " & n & " " & what & " (analysis without results?)."
End Sub

' link forces against their laws at the solved displacements: a run that did not converge shows here
Private Sub LawReset()
    lawN = 0: lawBad = 0: lawW = 0: lawT = ""
End Sub

Private Sub LawTest(ByVal got As Double, ByVal want As Double, ByVal pk As Double, ByVal what As String)
    Dim e As Double
    lawN = lawN + 1
    e = Abs(got - want)
    If e > LAW_TOL * pk + 1 Then
        lawBad = lawBad + 1
        If e > lawW Then lawW = e: lawT = what & " " & Format$(got, "0.0") & " kN, its law gives " & Format$(want, "0.0") & " kN"
    End If
End Sub

Private Sub LawStop(ByVal lcN As String)
    If lawBad > 0 Then Err.Raise vbObjectError + 44, , UnitText(curU) & ", " & lcN & ": " & lawBad & " of " & lawN & " link forces are off their law (worst: " & lawT & "). The analysis did not converge; nothing was written for it."
End Sub

' displacements of the pile nodes and reactions of the ground nodes in the case DL + push
Private Function ReadPush(ByVal dirn As String) As String
    Dim lcN As String, lc As String, w As Object, rP As Object, rA As Object, sa As Double, sp As Double, wm As Double, ser As Long, serA As Long
    Dim p As Long, s As Long, ns As Long, k As Long, c As Long, m As Variant, n As Long
    stage = "ReadPush " & dirn
    lcN = IIf(dirn = "X", LC_X, LC_Y)
    lc = lcN & "(ST)"
    ser = IIf(dirn = "X", SER_PX, SER_PY): serA = IIf(dirn = "X", SER_AX, SER_AY)
    Set w = TabVals("DISPLACEMENTG", "D" & dirn, 0, lc, 0)
    Set rP = TabVals("REACTIONG", "F" & dirn, ser, lc, 0)
    Set rA = TabVals("REACTIONG", "F" & dirn, serA, lc, 0)
    NeedAll w, nPN, lcN, "pile displacements"
    NeedAll rP, nPN, lcN, "passive reactions"
    NeedAll rA, nPN, lcN, "active reactions"
    LawReset
    ns = nPN \ nP - 1
    For p = 1 To nP
        For s = 0 To ns
            n = n + 1: m = gnMeta(n): k = pNode(p, s): c = m(2)
            sa = sa + rA(serA + k): sp = sp + rP(ser + k)
            LawTest Abs(rP(ser + k)), LawAt(pyY, pyP, c, pyNp(c), w(k)) * m(IIf(dirn = "X", 3, 4)) * segL, Peak(pyP, c, pyNp(c)) * segL, "passive p-y node " & k
            LawTest Abs(rA(serA + k)), LawAt(pyY, pyP, c, pyNp(c), m(IIf(dirn = "X", 5, 6)) - w(k)) * segL, Peak(pyP, c, pyNp(c)) * segL, "active p-y node " & k
            resR(dirn & "|" & k) = rP(ser + k)
            resW(dirn & "|" & k) = w(k)
            If Abs(w(k)) > Abs(wm) Then wm = w(k)
        Next s
    Next p
    LawStop lcN
    If Abs(sa + sp) > 0.005 * Abs(sa) + 1 Then Err.Raise vbObjectError + 44, , UnitText(curU) & ", " & lcN & ": active and passive reactions " & Format$(sa, "0.0") & " / " & Format$(sp, "0.0") & " kN do not cancel: not in balance, nothing was written for it."
    resW("max" & dirn) = JN(Round(wm * 1000#, 2)): resR("sum" & dirn) = Format$(sa, "0.0") & " / " & Format$(sp, "0.0")
    CheckLateral lcN, IIf(dirn = "X", "Y", "X")      ' no profile across the push
    ReadPush = CheckVertical(lcN) & "; largest pile displacement " & Format$(wm * 1000#, "0.00") & " mm, active / passive reactions " & _
               Format$(sa, "0.0") & " / " & Format$(sp, "0.0") & " kN"
End Function

' pile-head forces of one push: case DL + push minus case DL (owner 2026-12-18: the 7.4.3 combination takes the increment)
Private Function ReadHead(ByVal dirn As String) As String
    Dim p As Long, pu As Object, k As String, a As Variant, b As Variant, sN As Double, sAbs As Double, lcN As String
    stage = "ReadHead " & dirn
    lcN = IIf(dirn = "X", LC_X, LC_Y)
    Set pu = HeadVals(lcN & "(ST)")
    For p = 1 To nP
        k = pElem(p, 0) & "|" & pHead(p)
        If Not pu.Exists(k) Then Err.Raise vbObjectError + 43, , lcN & ": no beam force of element " & pElem(p, 0) & " at its head node " & pHead(p) & "."
        a = pu(k): b = hvDL(k)
        resF(dirn & "|" & p) = Array(a(0) - b(0), a(1) - b(1), a(2) - b(2), a(3) - b(3), a(4) - b(4), a(5) - b(5), b(0), a(6))
        sN = sN + a(0) - b(0): sAbs = sAbs + Abs(a(0) - b(0))
    Next p
    If Abs(sN) > 0.01 * sAbs + 1 Then Warn UnitText(curU) & ", push " & dirn & ": the head axial increments sum to " & Format$(sN, "0.0") & " kN, not near 0 (a push adds no vertical load; the t-z of the head nodes takes a small part)."
    ReadHead = "head axial increments: sum " & Format$(sN, "0.0") & " kN (near 0 expected)"
End Function

' beam forces of the head elements of the selected pier for one static case (kinematic model: the last load step):
' "elem|node" (node of the Part text I[n] / J[n]) -> Array(N, Vy, Vz, T, My, Mz, Part text)
Private Function HeadVals(ByVal lc As String) As Object
    Dim d As Object, body As String, resp As String, dat As Variant, nr As Long, i As Long, k As String, q As Long, keys As String, p As Long
    For p = 1 To nP
        keys = keys & IIf(p = 1, "", ",") & pElem(p, 0)
    Next p
    Set d = CreateObject("Scripting.Dictionary")
    body = "{""Argument"":{""TABLE_NAME"":""F"",""TABLE_TYPE"":""BEAMFORCE"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""}," & _
           """STYLES"":{""FORMAT"":""Scientific"",""PLACE"":7},""COMPONENTS"":[""Elem"",""Load""," & IIf(stepped, """Step"",", "") & """Part"",""Axial"",""Shear-y"",""Shear-z"",""Torsion"",""Moment-y"",""Moment-z""]," & _
           """NODE_ELEMS"":{""KEYS"":[" & keys & "]},""LOAD_CASE_NAMES"":[" & QS(lc) & "],""PARTS"":[""PartI"",""PartJ""]}}"
    If Not PostTable(body, resp) Then Err.Raise vbObjectError + 42, , "post/TABLE BEAMFORCE " & lc & ": " & Left$(resp, 300) & " (is the model analysed, and is " & lc & " one of its static cases?)"
    resp = Compact(resp)
    dat = TableData(resp, Array("Elem", IIf(stepped, "Step", "Load"), "Part", "Axial", "Shear-y", "Shear-z", "Torsion", "Moment-y", "Moment-z"), nr)
    If nr = 0 Then Err.Raise vbObjectError + 42, , "post/TABLE BEAMFORCE " & lc & ": no rows (analysis not run, or the case has no results)."
    For i = 1 To nr
        If Not LastStep(dat(i, 1)) Then GoTo NextRow
        q = InStr(1, dat(i, 2), "[", vbBinaryCompare)
        If q = 0 Then Err.Raise vbObjectError + 42, , "post/TABLE BEAMFORCE " & lc & ": Part '" & dat(i, 2) & "' has no node in brackets."
        k = CLng(Val(dat(i, 0))) & "|" & CLng(Val(Mid$(dat(i, 2), q + 1)))
        If d.Exists(k) Then Err.Raise vbObjectError + 42, , "post/TABLE BEAMFORCE " & lc & ": element / node " & k & " twice (results with steps where none are expected, or the other way round)."
        d(k) = Array(Val(dat(i, 3)), Val(dat(i, 4)), Val(dat(i, 5)), Val(dat(i, 6)), Val(dat(i, 7)), Val(dat(i, 8)), dat(i, 2))
NextRow:
    Next i
    Set HeadVals = d
End Function

' True for the row to read: the last load step nl_<nStep> of the kinematic model (not nl_max / nl_min), every row of a model without steps
Private Function LastStep(ByVal s As String) As Boolean
    LastStep = True
    If stepped Then LastStep = (StrComp(Trim$(s), "nl_" & Format$(nStep, "000"), vbTextCompare) = 0)
End Function

' kuvvet_<group>.csv: stamp line, header, one row per pier, pile and push; MIDAS signs (axial + = tension); forces = increment
' of the push, N_DL = DL state, N_total = both (information). Written again after each pier; stamp piers = the piers in it.
' A pier's X / Y are in its own frame; No = MIDAS_TEMEL's pile number (nY x i + j + 1), a typed pile group: order by X, then Y
Private Function WriteHeads(ByVal u As Long) As String
    Dim p As Long, dd As Variant, f As Variant, fn As String, i As Long, t As String, s As String, n As Long, uu As Long, c As Variant
    stage = "WriteHeads"
    For Each dd In Array("X", "Y")
        For p = 1 To nP
            If resF.Exists(dd & "|" & p) Then
                f = resF(dd & "|" & p)
                t = grpName & ";" & dd & ";" & pElem(p, 0) & ";" & pHead(p) & ";" & f(7) & ";" & JN(pX(p)) & ";" & JN(pY(p))
                For i = 0 To 5
                    t = t & ";" & JN(Round(f(i), 4))
                Next i
                kuvL.Add t & ";" & JN(Round(f(6), 4)) & ";" & JN(Round(f(0) + f(6), 4)) & ";" & uName(u) & ";" & _
                         IIf(pierRoute, pI(p) * (UBound(rowY) + 1) + pJ(p) + 1, p)
                n = n + 1
            End If
        Next p
    Next dd
    For uu = 1 To u: s = s & IIf(uu = 1, "", ",") & uName(uu): Next uu
    t = "# model=" & snapName & "; kin=" & unitMcbF & "; date=" & Format$(Now, "yyyy-mm-ddThh:nn:ss") & "; route=" & IIf(geoGrid, "grid", "model") & _
        "; DL first=yes; steps=" & nStep & "; piers=" & s & "; of=" & nU & "; axes=" & IIf(pierRoute, "pier", "model") & "; profile=" & prLabel & "; module=" & SCRIPT_ID & " " & SCRIPT_VERSION & vbLf & KUV_HEAD & vbLf
    For Each c In kuvL: t = t & c & vbLf: Next c
    fn = SnapFolder() & "\kuvvet_" & SafeName(grpName) & ".csv"
    WriteUtf8NoBom fn, t
    WriteHeads = "Pile-head forces: " & n & " rows (" & nP & " piles x pushes) in " & fn & "." & vbCrLf
End Function

' one component of a result table for one static case: node (with the series) -> value;
' which: 0 all pile nodes, 1 the heads, 2 the tips, 3 all but the heads
Private Function TabVals(ByVal tt As String, ByVal comp As String, ByVal ser As Long, ByVal lc As String, ByVal which As Long) As Object
    Dim d As Object, p As Long, s As Long, keys As String, body As String, resp As String, dat As Variant, nr As Long, i As Long, ns As Long, cnt As Long
    Dim s0 As Long, s1 As Long, k As Long
    Set d = CreateObject("Scripting.Dictionary")
    ns = nPN \ nP - 1
    s0 = IIf(which = 2, ns, IIf(which = 3, 1, 0)): s1 = IIf(which = 1, 0, ns)
    For p = 1 To nP
        For s = s0 To s1
            keys = keys & IIf(keys = "", "", ",") & (pNode(p, s) + ser)
            cnt = cnt + 1
            If cnt = 2000 Or (p = nP And s = s1) Then
                body = "{""Argument"":{""TABLE_NAME"":""T"",""TABLE_TYPE"":" & QS(tt) & ",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""}," & _
                       """STYLES"":{""FORMAT"":""Scientific"",""PLACE"":7},""COMPONENTS"":[""Node"",""Load""," & IIf(stepped, """Step"",", "") & QS(comp) & "]," & _
                       """NODE_ELEMS"":{""KEYS"":[" & keys & "]},""LOAD_CASE_NAMES"":[" & QS(lc) & "]}}"
                If Not PostTable(body, resp) Then Err.Raise vbObjectError + 42, , "post/TABLE " & tt & " " & lc & ": " & Left$(resp, 300)
                resp = Compact(resp)
                dat = TableData(resp, Array("Node", IIf(stepped, "Step", "Load"), comp), nr)
                For i = 1 To nr
                    If IsNumeric(dat(i, 0)) And LastStep(dat(i, 1)) Then
                        k = CLng(Val(dat(i, 0)))
                        If d.Exists(k) Then Err.Raise vbObjectError + 42, , "post/TABLE " & tt & " " & lc & ": node " & k & " twice (results with steps where none are expected, or the other way round)."
                        d(k) = Val(dat(i, 2))
                    End If
                Next i
                keys = "": cnt = 0
            End If
        Next s
    Next p
    Set TabVals = d
End Function

' files of the selected pier: sonuc_<tag>.csv (the results list of the sheet, shown by ShowUnit) and the k_eq file (plan section 9)
Private Function WriteResults() As String
    Dim p As Long, s As Long, n As Long, m As Variant, k As Long, c As Long, w As Double, f As Double, ns As Long, i As Long, a As Variant, t1 As String
    Dim kq(1 To 2) As Double, ww(1 To 2) As Double, ff(1 To 2) As Double, dd As Variant, t As Long, note As String, nInit As Long
    Dim lines() As String, ln2() As String, fn As String
    stage = "WriteResults"
    ns = nPN \ nP - 1
    ReDim lines(0 To nPN + 1): ReDim ln2(0 To nPN + 1)
    lines(0) = "# profile=" & prLabel & "; curves=" & curSrc & "; date=" & Format$(Now, "yyyy-mm-ddThh:nn:ss") & "; cap=" & _
               IIf(capPlates, "plates", "rigid") & ", DL first; L=" & JN(segL)
    lines(1) = "group;i;j;s;head_node;X;Y;depth_m;node;keqX;keqY;wX_mm;wY_mm"
    ln2(0) = "# unit=" & uName(curU) & "; model=" & snapName & "; kin=" & unitMcbF & "; date=" & Format$(Now, "yyyy-mm-dd hh:nn:ss") & "; dl=" & JN(Round(-SumP(), 1)) & _
             "; cnt=" & IIf(pierRoute, uName(curU) & ": ", "") & nP & " / " & nPN & "; wX=" & resW("maxX") & "; wY=" & resW("maxY") & "; rX=" & resR("sumX") & "; rY=" & resR("sumY") & "; module=" & SCRIPT_ID & " " & SCRIPT_VERSION
    ln2(1) = SON_HEAD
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
            a = Array(n, pI(p), pJ(p), CLng(Round(pDep(p, s) / segL)), pHead(p), pX(p), pY(p), pDep(p, s), k, pyD(c), m(3), m(4), m(5), m(6), _
                      ww(1) * 1000#, ww(2) * 1000#, ff(1), ff(2), kq(1), kq(2), m(7))
            t1 = ""
            For i = 0 To UBound(a): t1 = t1 & JN(CDbl(a(i))) & ";": Next i
            ln2(n + 1) = t1 & note
            lines(n + 1) = grpName & ";" & pI(p) & ";" & pJ(p) & ";" & a(3) & ";" & pHead(p) & ";" & JN(pX(p)) & ";" & JN(pY(p)) & ";" & _
                           JN(pDep(p, s)) & ";" & k & ";" & JN(Round(kq(1), 3)) & ";" & JN(Round(kq(2), 3)) & ";" & _
                           JN(Round(ww(1) * 1000#, 4)) & ";" & JN(Round(ww(2) * 1000#, 4))
        Next s
    Next p
    WriteUtf8NoBom SonucFile(UnitTag(curU)), Join(ln2, vbLf) & vbLf
    fn = SnapFolder() & "\keq_" & UnitTag(curU) & ".csv"
    WriteUtf8NoBom fn, Join(lines, vbLf) & vbLf
    WriteResults = "Results: " & nPN & " rows, " & nInit & " node directions with y ~ 0 (initial x Pm); k_eq file " & fn & "." & vbCrLf
End Function

Private Function SonucFile(ByVal tag As String) As String
    SonucFile = SnapFolder() & "\sonuc_" & tag & ".csv"
End Function

' rows of a results file (1 To n, 1 To NRC); hdr = its stamp line
Private Function ReadSonuc(ByVal fn As String, ByRef hdr As String) As Variant
    Dim ln As Variant, i As Long, j As Long, f As Variant, o() As Variant, n As Long
    If Len(Dir$(fn)) = 0 Then Err.Raise vbObjectError + 80, , "No kinematic results (" & fn & "): run step 2 first."
    ln = Split(Replace(ReadUtf8(fn), vbCr, ""), vbLf)
    If UBound(ln) < 3 Then Err.Raise vbObjectError + 80, , fn & " holds no results."
    If ln(1) <> SON_HEAD Then Err.Raise vbObjectError + 80, , fn & ": unknown header."
    hdr = ln(0)
    n = UBound(ln) - 2
    ReDim o(1 To n, 1 To NRC)
    For i = 1 To n
        f = Split(ln(i + 1), ";")
        If UBound(f) <> NRC - 1 Then Err.Raise vbObjectError + 80, , fn & ": row " & i & " is cut short."
        For j = 0 To NRC - 2: o(i, j + 1) = Val(f(j)): Next j
        o(i, NRC) = f(NRC - 1)
    Next i
    ReadSonuc = o
End Function

' step 4 and the end of step 2: saved results of one pier on the KKZE sheet (no analysis); "" = the typed pile group
Private Function ShowUnit(ByVal pick As String) As String
    Dim fn As String, hdr As String, v As Variant, r0 As Range, q As Variant
    stage = "ShowUnit"
    fn = SonucFile(SafeName(grpName) & "_" & pick)
    If pick = "" Then
        fn = SonucFile(SafeName(grpName))
    ElseIf Len(Dir$(fn)) = 0 Then
        If UCase$(pick) <> UCase$(grpName) Then Err.Raise vbObjectError + 80, , "No kinematic results of " & pick & " (" & fn & "): run step 2 first, or pick a pier of this group."
        fn = SonucFile(SafeName(grpName))
    End If
    v = ReadSonuc(fn, hdr)
    Set r0 = SonucRow()
    ClearResults r0
    r0.Resize(UBound(v, 1), NRC).Value = v
    Av(K_DLMOD) = Val(Stamp(hdr, "dl"))
    Av(K_S_CNT) = Stamp(hdr, "cnt")
    Av(K_S_KIN) = Stamp(hdr, "kin")
    Av(K_S_KINT) = CDate(Stamp(hdr, "date"))
    For Each q In Array(Array(K_S_WX, "wX"), Array(K_S_WY, "wY"))
        If Stamp(hdr, q(1)) = "" Then Av(q(0)) = "" Else Av(q(0)) = Val(Stamp(hdr, q(1)))
    Next q
    Av(K_S_RX) = Stamp(hdr, "rX"): Av(K_S_RY) = Stamp(hdr, "rY")
    RefreshPages
    ShowUnit = ws.Name & " shows " & Stamp(hdr, "unit") & ": " & UBound(v, 1) & " rows of " & fn & " (" & Stamp(hdr, "date") & ")."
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
