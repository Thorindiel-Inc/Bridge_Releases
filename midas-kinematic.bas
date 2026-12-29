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
'    M_KIN_DONATI pile steel for the hinges, M48:M55: bar count, bar mm, spiral mm, spacing top mm, spacing deeper mm,
'                 cover to the spiral mm, concrete class, steel class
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
'      into dl_<group>.csv, and the dead loads on the cap into cap_<group>.csv (owner 2026-12-20): forces of the walls / columns at their
'      feet, pressures and nodal loads of the model on the cap plates, unit weight of the cap; the sum must agree with the pile heads;
'      checks of sX, sY, D and of one layout in the group
'    2 kinematic model per pier: new file next to the inertial model, piles (0.5 EI), cap = the model's footing plates +
'      a stiff elastic link from the plate node above to each head (or one rigid master), nothing above the cap; per pile node 4
'      one-sided multilinear links to ground nodes 0.1 m away (active behind, passive in front, Pm on the passive links only,
'      K22), a multilinear t-z link to a ground node below, at the tip also Q-z (compression only) on its own ground node
'      (TKDY 7.2.3.2). Dead loads on the cap (owner 2026-12-20): foot forces of the walls on the cap nodes along the wall lines, one load
'      node per pier column with its rigid link to the cap nodes under it, FZ + MX, MY (no sideways force); fill as pressure; self weight
'      of the cap plates, piles weightless. Typed grid and rigid cap: the pile head loads as before. Front factor on the passive links min(sheet, 0.90), said in the report when it acts.
'      Fiber hinges in every pile (TKDY 7.2.4, Annex 5A; steel from M_KIN_DONATI): at the top, at every t-z boundary and
'      where the ground movement jumps; the pile elements are split there (nodes and elements from 700000).
'      One nonlinear static time history case per direction (SX, SY): the dead loads (DL) in the first half of the steps, then
'      the free-field profile on the active ground nodes (PUSHX / PUSHY, +X / +Y, K23); row 'adim sayisi' = steps of each half.
'      Material nonlinear only, no P-delta (2026-12-20: 36 piles converge in 20 + 20 steps, 40 s per case).
'      Results: displacements of every step from the .krnl file beside the model (three heads compared over the API), forces
'      from them: elastic pieces from their stiffness, hinge pieces by balance from the springs below. Checks at every step:
'      pile forces against the springs, balance with the head loads, no ERROR in the solver log, stability (each pile condensed
'      to its head, rigid cap); a failed check stops before anything is written for that pier. Said in the report: hinges over
'      first yield, moments over first yield without a hinge, a hinge past its largest moment, larger increments between the
'      steps. k_eq = passive reaction / L / pile displacement at the last step.
'      Files per pier: sonuc_<group>[_P<n>].csv (the sheet's results list), keq_<group>[_P<n>].csv; per group
'      mafsal_<group>[_P<n>].json: places and fiber sections of the pile hinges, for the pier push (MIDAS_ITME).
'      kontrol_<group>[_P<n>].csv: the checks of every step. The result files of Civil NX (about 1 GB per push) stay (owner).
'      kuvvet_<group>.csv: pile-head forces, increment = last step - end of the head loads (owner S11-S14, abutment-second-phase-plan.md) with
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
'    MIDAS_KINEMATIK_YAY_PAYLOAD(outDir, sheet, snapDir, gate, vertical, dist, low)   NSPR of step 3 (dist 1 = depth average, 2 = per pile;
'                                                            low = p-y where a node has no k_eq: 1 starting stiffness, 2 typed y_EQ)
'    MIDAS_KINEMATIK_RUN(reportFile, apiKey, sheet, step, gate, vertical, dist, pier, low)  live steps 1-4
'    MIDAS_KINEMATIK_OKU(reportFile, sheet, resBase, snapDir) results of a finished analysis (no Civil NX): resBase = path of
'                                                            the .mcb without its ending; writes the files of step 2
'    MIDAS_KINEMATIK_KEQ_AL(sheet, keqFile)                  results list from a k_eq file
'
'  Needs MIDAS_CORE (key, HTTP, JSON, files) and PANEL (UiLog, UiProgress, UiIdx).
' ============================================================================

Private Const SCRIPT_ID As String = "midas-kinematic"
Private Const SCRIPT_VERSION As String = "2026-12-29a"
Private Const SCRIPT_CHANGELOG As String = "Step 2: every pile head hangs on its own cap plate node by its own stiff elastic link (1E9 kN/m), also under a column (before: a slanted rigid link to the load node of the column). " & _
    "Before: 2026-12-28a the typed pile grid (IZGARA) works again: since 2026-12-19a it had no piles; a rigid cap (RIJIT) works in a new Excel session; steps 1 and 3 say that they need the route MODEL. A model folder or file name with Turkish letters works. " & _
    "Before: 2026-12-26a step 2 writes the places and fiber sections of the pile hinges into mafsal_<group>[_P<n>].json for the pier push (MIDAS_ITME). Before: 2026-12-24a step 2: the read-back check accepts the concrete area without the bars (AREA_CONSIDER_REBAR), which Civil NX may fill in itself. Before: 2026-12-22a step 2 writes the shears and moments of the dead loads at every pile head too (four new columns at the end of kuvvet_<group>.csv); MIDAS_KAZIK 2026-12-22a needs them. Before: 2026-12-20c real dead loads on the cap instead of the pile head loads: forces and moments at the feet of the walls / columns, fill pressure, self weight of the cap. Run step 1 again with the analysed inertial model open (new file cap_<group>.csv). Before: 2026-12-20b fiber hinges in every pile (pile steel in the block L47:N55 of the KKZE sheet), head loads and push in one case per direction, front soil factor at most 0.90, every step checked."
Private Const SCRIPT_NEEDS As String = "midas-core"
Private Const MSG_TITLE As String = "MIDAS_KINEMATIK"
'@TOOL 74|MIDAS modelleri|Kinematik etkile\u015Fim (KKZE-B)|MIDAS_KINEMATIK_AC|KKZE_*|KKZE grup sayfas\u0131: 1 atalet modelini oku, 2 kinematik modeli kur ve \u00E7\u00F6z, 3 yaylar\u0131 yaz, 4 aya\u011F\u0131n sonucunu g\u00F6ster.|islem~\u0130\u015Flem~c~1 Atalet modelinin anl\u0131k g\u00F6r\u00FCnt\u00FCs\u00FC/2 Kinematik model: kur + \u00E7\u00F6z + oku/3 Yaylar\u0131 atalet modeline yaz/4 Aya\u011F\u0131n sonucunu g\u00F6ster;ayak~Ayak (2, 4)~w~MIDAS_KINEMATIK.MIDAS_KINEMATIK_AYAKLAR~islem=2,4;yay~Yay (3)~c~Kinematik k_eq (2. a\u015Fama)/Yaz\u0131lan y_EQ (1. ve 2. a\u015Fama)~islem=3;kdag~k_eq da\u011F\u0131l\u0131m\u0131 (3)~c~Derinlik ortalamas\u0131 (y\u00F6n belirsiz)/Kaz\u0131k baz\u0131nda (+X, +Y itme)~islem=3&yay=1;yhar~Hareketsiz / geri giden d\u00FC\u011F\u00FCm, p-y (3)~c~Ba\u015Flang\u0131\u00E7 rijitli\u011Fi/Yaz\u0131lan y_EQ~islem=3&yay=1;dusey~D\u00FC\u015Fey yaylar (3)~c~Ba\u015Flang\u0131\u00E7 rijitli\u011Fi/Yaz\u0131lan z_EQ~islem=3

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
' pile steel for the hinges (KKZE_SAYFA KS_DONATI): 8 cells in one column
Private Const N_DONATI As String = "M_KIN_DONATI"
Private Const A_DONATI As String = "$M$48:$M$55"
Private Const ESTEEL As Double = 200000000#
Private Const M_PI As Double = 3.14159265358979
Private Const NKG As Long = 162                 ' last curvature of the section tables (0.06 1/m at D = 1.2 m)
Private Const PM_MAX As Double = 0.9            ' front factor of the kinematic run, at most
Private Const CHK_TOL As Double = 5             ' kN: pile force from the displacements against the springs below it
' model numbering (kin_model.py)
Private Const HEAD_K As String = "1000000000,1000000000,1000000000,1000000000,1000000000,1000000000"   ' link cap plate - pile head: kN/m, kNm/rad
Private Const OFF As Double = 0.1
Private Const SER_AX As Long = 100000
Private Const SER_PX As Long = 200000
Private Const SER_AY As Long = 300000
Private Const SER_PY As Long = 400000
Private Const SER_TZ As Long = 500000
Private Const SER_QZ As Long = 600000
Private Const SER_SPLIT As Long = 700000          ' nodes and elements of the pile pieces cut at the hinges
Private Const CHUNK As Long = 1000
' load cases of the kinematic model and the two time history cases that use them (DL first, then the push)
Private Const LC_DL As String = "DL"
Private Const LC_X As String = "PUSHX"
Private Const LC_Y As String = "PUSHY"
Private Const TH_X As String = "SX"
Private Const TH_Y As String = "SY"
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
Private keqLow As Long      ' step 3, gate 1: p-y of a node that hardly moves or moves backwards: 1 starting stiffness, 2 at the typed y_EQ
Private nLow(1 To 4) As Long        ' such nodes: X still, X backwards, Y still, Y backwards
Private dlCases As String       ' dead load cases taken (step 1: typed + found in the model)
Private dlTyped As String       ' the list typed on the sheet
Private sprNow As String       ' step 3: db/NSPR of the open model before the write, compacted
Private pushX As Boolean, pushY As Boolean, zTol As Double
Private sprGroup As String, prLabel As String, curSrc As String, workDir As String, mcbPath As String
' curves
Private pyN As Long, pyD() As Double, pyNp() As Long, pyY() As Double, pyP() As Double, pyYeq() As Double, pyRow() As Long
Private tzN As Long, tzTop() As Double, tzBot() As Double, tzNp() As Long, tzZ() As Double, tzT() As Double, tzZeq() As Double
Private qzNp As Long, qzZ() As Double, qzQ() As Double, qzZeq As Double
Private pmX(1 To 4) As Double, pmY(1 To 4) As Double
' profile
Private pfN As Long, pfD() As Double, pfX() As Double, pfY() As Double
' snapshot
Private snapName As String, snapDirTxt As String
Private sNid As Object, sNX() As Double, sNY() As Double, sNZ() As Double, sNN As Long
Private sEl As Object        ' element id -> Array(type, nodes(), angle, stype, section / thickness, material)
Private sRigd As Object      ' parsed RIGD table
Private nHeadLk As Long      ' stiff elastic links cap plate - pile head of the built model
Private sKazikE As Variant, sCapE As Variant
Private oX() As Double, oY() As Double          ' node coordinates as read (sNX / sNY of a pier are turned into its frame)
' piers of the group (one entry = the typed pile group)
Private nU As Long, curU As Long, uName() As String, uKE() As Variant, uCE() As Variant
Private pierRoute As Boolean, bridgeMdl As Boolean, grpRowTxt As String, unitAng As Double, unitMcbF As String, showPick As String
Private dlP() As Double, dlN() As Double        ' per pile: load of the cap on the head, axial of the head element (dead loads, compression -)
' dead loads on the cap of the selected pier (plates): "F|node" / "C|node" / "N|node" -> Array(FZ, MX, MY), plate -> pressure; unit weight, sum (kN, down -)
Private cpF As Object, cpP As Object, cpW As Double, cpSum As Double
Private rowX() As Double, rowY() As Double
Private kuvL As Collection, kLog As Collection
Private nStep As Long       ' load steps of each half: head loads, ground push
' pile steel, section curves (1 top, 2 deeper) and section tables
Private stNB As Long, stDB As Double, stDS As Double, stCV As Double, stFck As Double, stFy As Double, stFu As Double, stDo As Double, stFco As Double, stEc As Double, nSec As Long
Private scS(1 To 2) As Double, scRho(1 To 2) As Double, scKe(1 To 2) As Double, scFl(1 To 2) As Double, scFcc(1 To 2) As Double, scEcc(1 To 2) As Double, scEcu(1 To 2) As Double
Private fbN As Long, fbA() As Double, fbZ() As Double, fbM() As Long
Private tbN As Long, tbIx As Object, tbLm() As Long, tbY() As Double, tbM() As Double, tbEA() As Double, tbES() As Double, tbEI() As Double
' layout of a pile of the selected pier: nodes 0 To nL (depth, model node index or -1 = cut), pieces 1 To nL (hinge section, 0 = elastic)
Private nL As Long, zL() As Double, sL() As Long, hL() As Long, zoA() As Double, zoB() As Double, hzTxt As String, hzN As Long
Private eNode() As Long, eElem() As Long, eUp() As Boolean
Private ndC() As Long, ndT() As Long, ndG() As Double     ' per layout node: p-y curve, t-z layer, ground movement X / Y
Private kU() As Double      ' displacements of one push (dof 0-5, step, layout node, pile)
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
Private Const KUV_HEAD As String = "group;dir;elem;head_node;part;X;Y;N;Vy;Vz;T;My;Mz;N_DL;N_total;pier;no;Vy_DL;Vz_DL;My_DL;Mz_DL"   ' read by MIDAS_KAZIK (KIN_HEAD & 2 & 3)
Private Const DL_HEAD As String = "unit;elem;head_node;N_elem;N_spring;N_head"
Private Const CAP_HEAD As String = "unit;kind;id;FZ;MX;MY;FX;FY;MZ"   ' kind F wall foot, C column foot (load node), N nodal load of the model: kN, kNm on the cap; P pressure of a plate (local z, kN/m2); W unit weight of the cap (kN/m3)
Private Const SON_HEAD As String = "no;i;j;s;head_node;X;Y;depth_m;node;curve_m;PmX;PmY;uX_m;uY_m;wX_mm;wY_mm;FX_kN;FY_kN;kX;kY;kz;note"

Private Const ORDER_T As String = "UNIT,MATL,SECT,THIK,BNGR,NODE,ELEM,CONS,RIGD,SECF,MLFC,ELNK,STLD,CNLD,PRES,BODF,SDSP,NLCT,FIMP,FIBR,IEHP,IEHG,THGC-M1,THFC,THIS-M1,THSL"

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
    keqLow = IIf(UiIdx("yhar", 1) = 2, 2, 1)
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
    ReadSteel
    If snapDir = "" Then snapDir = SnapFolder()
    LoadSnapshot snapDir
    CheckGroup True
    For u = 1 To nU
        SelectUnit u
        ReadHeadLoads snapDir
        BuildKinematic
        WriteTables outDir & IIf(pierRoute, "\" & uName(u), "")
        WriteHinges outDir
        t = t & UnitText(u) & ": " & nP & " piles, " & nPN & " pile nodes, dead loads " & Format$(-LoadSum(), "0.0") & " kN; " & hzN & " hinge elements per pile: " & hzTxt & vbCrLf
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
                                       Optional ByVal gate As Long = 1, Optional ByVal vert As Long = 1, Optional ByVal dist As Long = 2, Optional ByVal low As Long = 1)
    Dim body As String
    On Error GoTo Fail
    askUser = False: warnText = ""
    keqAvg = (dist = 1): keqLow = low
    Init ThisWorkbook.Worksheets(sheetName)
    ReadSettings
    ReadCurves (gate = 2), (vert = 2)
    If snapDir = "" Then snapDir = SnapFolder()
    LoadSnapshot snapDir
    body = GroupSprings(gate, vert)
    MakeDir outDir
    WriteText outDir & "\NSPR.json", "{""Assign"":{" & body & "}}"
    If gate = 1 Then WriteText outDir & "\low.txt", LowText()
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
                               Optional ByVal pier As String = "", Optional ByVal low As Long = 1)
    Dim rep As String
    On Error GoTo Fail
    askUser = False
    If apiKey <> "" Then McSetKey apiKey
    keqAvg = (dist = 1): keqLow = low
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

' results of a finished analysis from its files, without Civil NX; writes the files of step 2 into snapDir (else the sheet's folder)
Public Sub MIDAS_KINEMATIK_OKU(ByVal reportFile As String, ByVal sheetName As String, ByVal resBase As String, Optional ByVal snapDir As String = "")
    Dim u As Long, t As String, b As String, t0 As Single
    On Error GoTo Fail
    askUser = False: warnText = "": t0 = Timer
    Set kuvL = New Collection: Set kLog = New Collection
    Init ThisWorkbook.Worksheets(sheetName)
    ReadSettings
    If snapDir <> "" Then workDir = snapDir
    ReadCurves False, False
    ReadProfile
    ReadSteel
    LoadSnapshot SnapFolder()
    If geoGrid Then MakeDirs SnapFolder()
    CheckGroup True
    For u = 1 To nU
        SelectUnit u
        ReadHeadLoads SnapFolder()
        BuildKinematic
        b = NoMcb(resBase) & IIf(pierRoute, "_" & uName(u), "")
        unitMcbF = b & ".mcb"
        t = t & UnitText(u) & ", hinges " & hzTxt & vbCrLf & UnitResults(u, b, 0, False)
    Next u
    If warnText <> "" Then t = t & "Warnings:" & vbCrLf & warnText
    WriteText reportFile, t & "Time " & Format$(Timer - t0, "0.0") & " s." & vbCrLf & "OK"
    Exit Sub
Fail:
    Dim em As String
    em = "FAIL: " & Err.Number & ": " & Err.Description & " (step: " & stage & ")"
    On Error Resume Next
    WriteText reportFile, t & em & vbCrLf & warnText
    If kLog.Count > 0 Then WriteControl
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
    If geoGrid Then Err.Raise vbObjectError + 36, , "The typed grid has no model to read: step 1 is for the route MODEL. Nothing was changed."
    If Not GetKey() Then Err.Raise vbObjectError + 60, , "Cancelled: no MAPI key."
    McCloseHttp
    ProgReset 11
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
    DropFile dlF: DropFile CapFile(dirP)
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
    Prog "loads on the cap"
    If capPlates Then msg = msg & CapLoads(dirP)
    ' the sheet shows one pier
    sh = 1
    For iu = 1 To nU
        If uName(iu) = showPick Then sh = iu
    Next iu
    SelectUnit sh
    ReadHeadLoads dirP
    Av(K_DLMOD) = Round(-LoadSum(), 1)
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

' dead loads on the cap (owner 2026-12-20): what the walls / columns give to the cap at their feet, the model's own pressures and
' nodal loads on the cap, and the unit weight of the cap plates. Walls: PLATEFORCEG of the plates that stand on the cap, sign turned
' (measured 2026-12-20: the table leaves out the plates' own weight and pressure, 72 nodes within 0.003 kNm). Columns: beam force at the
' foot, MIDAS_TEMEL BaseToNodal (L0 2026-11-30): FX = -Vz, FY = -Vy, FZ = Axial, MX = -Mz, MY = My, MZ = T in the column's axes.
' The sum is held against the pile heads (dl_<group>.csv): nothing left out, nothing twice
Private Function CapLoads(ByVal dirP As String) As String
    Dim u As Long, c As Variant, lc As String, q As Object, uw() As Collection, uc() As Collection, e As Variant, k As Variant, j As Long, lines As String, msg As String
    Dim bo As Object, mt As Object, tk As Object, pres As String, cn As String, resp As String, a As Variant, gm As Double, den As Double, t As Double
    Dim aSum As Double, pSum As Double, pr As Object, p As Double, sF(0 To 2) As Double, sW As Double, tot As Double, hs As Double, hx As Double, hy As Double, hm As Double, capU As Object, bas As Object, f As Double
    stage = "CapLoads"
    If Not Api("GET", "db/BODF", "", resp) Then Err.Raise vbObjectError + 31, , "db/BODF could not be read. " & Left$(resp, 200)
    Set bo = ParseJson(resp)
    If Not Api("GET", "db/MATL", "", resp) Then Err.Raise vbObjectError + 31, , "db/MATL could not be read. " & Left$(resp, 200)
    Set mt = ParseJson(resp)("MATL")
    If Not Api("GET", "db/THIK", "", resp) Then Err.Raise vbObjectError + 31, , "db/THIK could not be read. " & Left$(resp, 200)
    Set tk = ParseJson(resp)("THIK")
    If Not Api("GET", "db/PRES", "", pres) Then Err.Raise vbObjectError + 31, , "db/PRES could not be read. " & Left$(pres, 200)
    If Not Api("GET", "db/CNLD", "", cn) Then Err.Raise vbObjectError + 31, , "db/CNLD could not be read. " & Left$(cn, 200)
    pres = Compact(pres): cn = Compact(cn)
    FindFeet dirP, uw, uc
    For u = 1 To nU
        SelectUnit u
        ReadHeadLoads dirP, False
        stage = "CapLoads " & UnitText(u)
        Set q = CreateObject("Scripting.Dictionary"): Set pr = CreateObject("Scripting.Dictionary")
        Set capU = CreateObject("Scripting.Dictionary"): Set bas = CreateObject("Scripting.Dictionary")
        For Each e In sCapE
            For Each k In sEl(e)(1)
                If Val(k) <> 0 Then capU(CLng(Val(k))) = 1
            Next k
        Next e
        For Each a In uc(u): bas(a(1)) = 1: Next a
        If uw(u).Count + uc(u).Count = 0 Then Err.Raise vbObjectError + 59, , UnitText(u) & ": no wall plate and no column stands on the cap plates."
        ' unit weight and thickness of the cap plates
        den = -1: aSum = 0: gm = 0
        For Each e In sCapE
            f = MatDen(mt, sEl(e)(5))
            If f < 0 Then Err.Raise vbObjectError + 59, , UnitText(u) & ": material " & sEl(e)(5) & " of the cap plates gives no unit weight (a material from a database): the cap weight cannot be worked out. Use the static or the seismic model."
            If den >= 0 And Abs(f - den) > 0.000001 Then Err.Raise vbObjectError + 59, , UnitText(u) & ": the cap plates have different unit weights (" & JN(den) & " / " & JN(f) & " kN/m3)."
            den = f
            If Not tk.Exists(CStr(sEl(e)(4))) Then Err.Raise vbObjectError + 59, , UnitText(u) & ": thickness " & sEl(e)(4) & " of cap plate " & e & " is not in db/THIK."
            t = tk(CStr(sEl(e)(4)))("T_IN")
            If Abs(t - capT) > 0.001 Then Err.Raise vbObjectError + 59, , UnitText(u) & ": the cap plates are " & JN(t) & " m thick in the model, " & JN(capT) & " m on " & ws.Name & " row " & ayar.Cells(K_CAPT + 1, 1).Row & "."
            aSum = aSum + Abs(PlateArea(e))
        Next e
        For Each c In Split(dlCases, ",")
            If Trim$(c) <> "" Then
                lc = Trim$(c)
                WallFeet u, uw(u), capU, lc & "(ST)", q
                ColumnFeet u, uc(u), lc & "(ST)", q
                ' nodal loads of the model on the cap nodes and on the column load nodes
                For Each k In capU.Keys: NodeLoads cn, CLng(k), lc, q: Next k
                For Each k In bas.Keys: NodeLoads cn, CLng(k), lc, q: Next k
                For Each e In sCapE
                    p = PlatePres(pres, CLng(e), lc)
                    If p <> 0 Then pr(e) = pr(e) + p
                Next e
                If bo.Exists("BODF") Then
                    For Each k In bo("BODF").Keys
                        If bo("BODF")(k)("LCNAME") = lc Then gm = gm - bo("BODF")(k)("FV")(3) * den
                    Next k
                End If
            End If
        Next c
        Erase sF: pSum = 0: hx = 0: hy = 0: hm = 0
        For Each k In q.Keys
            a = q(k)
            j = InStr(1, "FCN", Left$(k, 1), vbBinaryCompare) - 1
            sF(j) = sF(j) + a(2): hx = hx + a(0): hy = hy + a(1)
            f = Sqr(a(0) ^ 2 + a(1) ^ 2): If f > hm Then hm = f
            lines = lines & uName(u) & ";" & Left$(k, 1) & ";" & Mid$(k, 3) & ";" & JN(Round(a(2), 4)) & ";" & JN(Round(a(3), 4)) & ";" & JN(Round(a(4), 4)) & ";" & JN(Round(a(0), 4)) & ";" & JN(Round(a(1), 4)) & ";" & JN(Round(a(5), 4)) & vbLf
        Next k
        For Each e In pr.Keys
            pSum = pSum + pr(e) * PlateArea(e)
            lines = lines & uName(u) & ";P;" & e & ";" & JN(Round(pr(e), 6)) & ";0;0;0;0;0" & vbLf
        Next e
        lines = lines & uName(u) & ";W;0;" & JN(Round(gm, 6)) & ";0;0;0;0;0" & vbLf
        sW = -gm * aSum * capT
        tot = sF(0) + sF(1) + sF(2) + pSum + sW: hs = SumP()
        msg = msg & "  " & UnitText(u) & ": loads on the cap " & Format$(-tot, "0.0") & " kN = " & IIf(uw(u).Count > 0, "wall feet " & Format$(-sF(0), "0.0") & " (" & uw(u).Count & " plates)", "") & _
              IIf(uw(u).Count > 0 And uc(u).Count > 0, " + ", "") & IIf(uc(u).Count > 0, "column feet " & Format$(-sF(1), "0.0") & " (" & uc(u).Count & " columns)", "") & IIf(sF(2) <> 0, " + nodal loads " & Format$(-sF(2), "0.0"), "") & _
              " + fill pressure " & Format$(-pSum, "0.0") & " + cap weight " & Format$(-sW, "0.0") & "; at the pile heads " & Format$(-hs, "0.0") & " kN." & vbCrLf & _
              "    Sideways foot forces are not used: sum " & Format$(Sqr(hx ^ 2 + hy ^ 2), "0.0") & " kN, largest at one node " & Format$(hm, "0.0") & " kN." & vbCrLf
        If Abs(tot - hs) > 0.005 * Abs(hs) Then Err.Raise vbObjectError + 59, , "The loads on the cap do not agree with the pile heads (limit 0.5 %): something is missing or counted twice." & vbCrLf & msg
    Next u
    WriteUtf8NoBom CapFile(dirP), "# model=" & snapName & "; cases=" & dlCases & "; typed=" & dlTyped & "; date=" & Format$(Now, "yyyy-mm-ddThh:nn:ss") & "; module=" & SCRIPT_ID & " " & SCRIPT_VERSION & vbLf & CAP_HEAD & vbLf & lines
    CapLoads = msg
End Function

Private Function CapFile(ByVal dirP As String) As String
    CapFile = dirP & "\cap_" & SafeName(grpName) & ".csv"
End Function

' what stands on the cap of every pier: uw = plates outside the cap that share a node with it, uc = Array(beam, load node, ANGLE) of the beams
' on the master of a rigid link that holds cap nodes. Any other form is not guessed: stop
Private Sub FindFeet(ByVal dirP As String, uw() As Collection, uc() As Collection)
    Dim s As String, p As Long, a As Long, b As Long, q As Long, id As Long, rec As String, typ As String, nd As Variant, i As Long, u As Long, e As Variant, k As Variant, it As Variant, n As Long
    Dim capU As Object, bas As Object, own As Object, uF As Long, n1 As Long, n2 As Long
    Set capU = CreateObject("Scripting.Dictionary"): Set bas = CreateObject("Scripting.Dictionary"): Set own = CreateObject("Scripting.Dictionary")
    ReDim uw(1 To nU): ReDim uc(1 To nU)
    For u = 1 To nU
        Set uw(u) = New Collection: Set uc(u) = New Collection
        For Each e In uKE(u): own(e) = 1: Next e
        For Each e In uCE(u)
            own(e) = 1
            For Each k In sEl(e)(1)
                If Val(k) <> 0 Then capU(CLng(Val(k))) = u
            Next k
        Next e
    Next u
    If Not sRigd Is Nothing Then
        If sRigd.Exists("RIGD") Then
            For Each k In sRigd("RIGD").Keys
                If Not capU.Exists(CLng(k)) Then
                    For Each it In sRigd("RIGD")(k)("ITEMS")
                        If Not IsEmpty(it("S_NODE")) Then
                            For Each e In it("S_NODE")
                                If capU.Exists(CLng(e)) Then bas(CLng(k)) = capU(CLng(e)): Exit For
                            Next e
                        End If
                    Next it
                End If
            Next k
        End If
    End If
    s = Compact(ReadUtf8(dirP & "\ELEM.json"))
    p = 1
    Do
        p = InStr(p, s, ":{""TYPE"":""", vbBinaryCompare)
        If p = 0 Then Exit Do
        a = InStrRev(s, """", p - 2, vbBinaryCompare)
        id = CLng(Val(Mid$(s, a + 1, p - 2 - a)))
        q = InStr(p, s, "}", vbBinaryCompare)
        If Not own.Exists(id) Then
            rec = Mid$(s, p + 1, q - p)
            b = InStr(1, rec, """NODE"":[", vbBinaryCompare)
            nd = Split(Mid$(rec, b + 8, InStr(b, rec, "]", vbBinaryCompare) - b - 8), ",")
            uF = 0: n = 0
            For i = 0 To UBound(nd)
                n1 = CLng(Val(nd(i)))
                If n1 <> 0 Then
                    If capU.Exists(n1) Then uF = capU(n1): n = n1
                    If bas.Exists(n1) Then uF = bas(n1): n = -n1: Exit For
                End If
            Next i
            If uF > 0 Then
                typ = JsonStr(rec, "TYPE")
                If n > 0 And typ = "PLATE" Then
                    uw(uF).Add Array(id, nd)
                ElseIf n < 0 And typ = "BEAM" Then
                    n1 = CLng(Val(nd(0))): n2 = CLng(Val(nd(1)))
                    If n2 <> -n Then Err.Raise vbObjectError + 59, , UnitText(uF) & ": column element " & id & " has its first node at the foot (" & -n & "); the foot force is read at the second node, as MIDAS_KOPRU builds the columns."
                    If Abs(oX(sNid(n1)) - oX(sNid(n2))) > 0.001 Or Abs(oY(sNid(n1)) - oY(sNid(n2))) > 0.001 Then Err.Raise vbObjectError + 59, , UnitText(uF) & ": column element " & id & " on the cap is not vertical."
                    uc(uF).Add Array(id, n2, NumAfter(rec, 1, """ANGLE"":"))
                Else
                    Err.Raise vbObjectError + 59, , UnitText(uF) & ": element " & id & " (" & typ & ") at node " & Abs(n) & " is neither a wall plate on the cap nor a column on a load node linked to it: its force on the cap cannot be read."
                End If
            End If
        End If
        p = q
    Loop
End Sub

' forces of the wall plates on the cap nodes they share with it, one case, added to q("F|node") = Array(FX, FY, FZ, MX, MY, MZ) in the frame of the pier
Private Sub WallFeet(ByVal u As Long, uwU As Collection, capU As Object, ByVal lc As String, q As Object)
    Dim i As Long, j As Long, m As Long, keys As String, cnt As Long, want As Object, w As Variant, k As Variant, resp As String, body As String, dat As Variant, nr As Long, v(1 To 6) As Double, key As String
    If uwU.Count = 0 Then Exit Sub
    Set want = CreateObject("Scripting.Dictionary")
    For i = 1 To uwU.Count
        w = uwU(i)
        keys = keys & IIf(keys = "", "", ",") & w(0): cnt = cnt + 1
        For Each k In w(1)
            If Val(k) <> 0 Then
                If capU.Exists(CLng(Val(k))) Then want(w(0) & "|" & CLng(Val(k))) = 1
            End If
        Next k
        If cnt = 500 Or i = uwU.Count Then
            body = "{""Argument"":{""TABLE_NAME"":""P"",""TABLE_TYPE"":""PLATEFORCEG"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""},""STYLES"":{""FORMAT"":""Scientific"",""PLACE"":9}," & _
                   """COMPONENTS"":[""Elem"",""Load"",""Node"",""FX"",""FY"",""FZ"",""MX"",""MY"",""MZ""],""NODE_ELEMS"":{""KEYS"":[" & keys & "]},""LOAD_CASE_NAMES"":[" & QS(lc) & "]}}"
            If Not PostTable(body, resp) Then Err.Raise vbObjectError + 42, , "post/TABLE PLATEFORCEG " & lc & ": " & Left$(resp, 300)
            resp = Compact(resp)
            dat = TableData(resp, Array("Elem", "Node", "FX", "FY", "FZ", "MX", "MY", "MZ"), nr)
            For j = 1 To nr
                key = CLng(Val(dat(j, 0))) & "|" & CLng(Val(dat(j, 1)))
                If want.Exists(key) Then
                    If want(key) <> 1 Then Err.Raise vbObjectError + 42, , "post/TABLE PLATEFORCEG " & lc & ": plate / node " & key & " twice."
                    want(key) = 2
                    For m = 1 To 6: v(m) = -Val(dat(j, 1 + m)): Next m
                    AddFoot q, "F|" & CLng(Val(dat(j, 1))), v, UnitTurn()
                End If
            Next j
            keys = "": cnt = 0
        End If
    Next i
    For Each k In want.Keys
        If want(k) <> 2 Then Err.Raise vbObjectError + 42, , UnitText(u) & ", " & lc & ": no force of wall plate / cap node " & k & " (post/TABLE PLATEFORCEG)."
    Next k
End Sub

' forces of the columns on their load nodes, one case: q("C|node")
Private Sub ColumnFeet(ByVal u As Long, ucU As Collection, ByVal lc As String, q As Object)
    Dim a As Variant, keys As String, d As Object, f As Variant, v(1 To 6) As Double
    If ucU.Count = 0 Then Exit Sub
    For Each a In ucU: keys = keys & IIf(keys = "", "", ",") & a(0): Next a
    Set d = BeamVals(lc, keys)
    For Each a In ucU
        If Not d.Exists(a(0) & "|" & a(1)) Then Err.Raise vbObjectError + 43, , UnitText(u) & ", " & lc & ": no beam force of column element " & a(0) & " at its foot node " & a(1) & "."
        f = d(a(0) & "|" & a(1))           ' N, Vy, Vz, T, My, Mz
        v(1) = -f(2): v(2) = -f(1): v(3) = f(0): v(4) = -f(5): v(5) = f(4): v(6) = f(3)
        AddFoot q, "C|" & a(1), v, UnitTurn() + a(2)
    Next a
End Sub

' nodal loads of one case on one node: q("N|node"), of the model (global axes)
Private Sub NodeLoads(ByRef s As String, ByVal node As Long, ByVal lc As String, q As Object)
    Dim it As Variant, i As Long, j As Long, t As String, v(1 To 6) As Double
    it = NodeItems(s, node)
    For i = 1 To UBound(it)
        t = it(i)
        If JsonStr(t, "LCNAME") = lc Then
            For j = 1 To 6
                v(j) = NumAfter(t, 1, """" & Array("FX", "FY", "FZ", "MX", "MY", "MZ")(j - 1) & """:")
            Next j
            AddFoot q, "N|" & node, v, UnitTurn()
        End If
    Next i
End Sub

' angle of the pier frame (degrees); 0 = the axes of the model
Private Function UnitTurn() As Double
    If pierRoute Then UnitTurn = unitAng
End Function

' adds forces to q(key), seen from axes turned by ang degrees
Private Sub AddFoot(q As Object, ByVal key As String, v() As Double, ByVal ang As Double)
    Dim a As Variant, f As Double, c As Double, s As Double
    f = ang * Atn(1) / 45#: c = Cos(f): s = Sin(f)
    If q.Exists(key) Then a = q(key) Else a = Array(0#, 0#, 0#, 0#, 0#, 0#)
    a(0) = a(0) + v(1) * c + v(2) * s: a(1) = a(1) - v(1) * s + v(2) * c: a(2) = a(2) + v(3)
    a(3) = a(3) + v(4) * c + v(5) * s: a(4) = a(4) - v(4) * s + v(5) * c: a(5) = a(5) + v(6)
    q(key) = a
End Sub

' pressure of one case on one cap plate, along its local z (the plate is copied with the same node order)
Private Function PlatePres(ByRef s As String, ByVal e As Long, ByVal lc As String) As Double
    Dim it As Variant, i As Long, j As Long, f As Variant, p As Long, t As String, v As Double
    it = NodeItems(s, e)
    For i = 1 To UBound(it)
        t = it(i)
        If JsonStr(t, "LCNAME") = lc Then
            p = InStr(1, t, """FORCES"":[", vbBinaryCompare)
            If p = 0 Or JsonStr(t, "CMD") <> "PRES" Or JsonStr(t, "FACE_EDGE_TYPE") <> "FACE" Then Err.Raise vbObjectError + 59, , UnitText(curU) & ", " & lc & ": the pressure on cap plate " & e & " is not a uniform face pressure."
            f = Split(Mid$(t, p + 10, InStr(p, t, "]", vbBinaryCompare) - p - 10), ",")
            v = Val(f(0))
            For j = 1 To UBound(f)
                If Val(f(j)) <> 0 And Abs(Val(f(j)) - v) > 0.000001 Then Err.Raise vbObjectError + 59, , UnitText(curU) & ", " & lc & ": the pressure on cap plate " & e & " is not uniform."
            Next j
            Select Case JsonStr(t, "DIRECTION")
                Case "LZ": PlatePres = PlatePres + v
                Case "GZ": PlatePres = PlatePres + v * Sgn(PlateArea(e))
                Case Else: Err.Raise vbObjectError + 59, , UnitText(curU) & ", " & lc & ": the pressure on cap plate " & e & " acts along " & JsonStr(t, "DIRECTION") & ", not along Z."
            End Select
        End If
    Next i
End Function

' plan area of a cap plate, + when its local z points up
Private Function PlateArea(ByVal e As Variant) As Double
    Dim nd As Variant, i As Long, n As Long, k() As Long, j As Long
    nd = sEl(e)(1)
    ReDim k(0 To UBound(nd))
    For i = 0 To UBound(nd)
        If Val(nd(i)) <> 0 Then k(n) = sNid(CLng(Val(nd(i)))): n = n + 1
    Next i
    For i = 0 To n - 1
        j = (i + 1) Mod n
        PlateArea = PlateArea + (sNX(k(i)) * sNY(k(j)) - sNX(k(j)) * sNY(k(i))) / 2#
    Next i
End Function

' unit weight of a user material (kN/m3); -1 = not in the answer
Private Function MatDen(mt As Object, ByVal id As Long) As Double
    Dim it As Variant
    MatDen = -1
    If Not mt.Exists(CStr(id)) Then Exit Function
    For Each it In mt(CStr(id))("PARAM")
        If it.Exists("DEN") Then MatDen = it("DEN")
        Exit For
    Next it
End Function

' cap loads of the selected pier from the file of step 1
Private Sub ReadCapLoads(ByVal dirP As String)
    Dim fn As String, ln As Variant, i As Long, f As Variant, ar As Double, e As Variant
    stage = "ReadCapLoads"
    Set cpF = CreateObject("Scripting.Dictionary"): Set cpP = CreateObject("Scripting.Dictionary"): cpW = 0: cpSum = 0
    fn = CapFile(dirP)
    If Not HasFile(fn) Then Err.Raise vbObjectError + 36, , "No loads on the cap (" & fn & "; new in version 2026-12-20c): run step 1 again with the analysed inertial model open."
    ln = Split(Replace(ReadUtf8(fn), vbCr, ""), vbLf)
    If Stamp(ln(0), "model") <> snapName Or Stamp(ln(0), "typed") <> dlTyped Or Stamp(ln(0), "cases") <> dlCases Then Err.Raise vbObjectError + 36, , "The loads on the cap are of " & Stamp(ln(0), "model") & ", cases " & Stamp(ln(0), "cases") & "; the snapshot is of " & snapName & ", cases " & dlCases & ": run step 1 again."
    If ln(1) <> CAP_HEAD Then Err.Raise vbObjectError + 36, , fn & ": unknown header."
    For i = 2 To UBound(ln)
        If ln(i) <> "" Then
            f = Split(ln(i), ";")
            If f(0) = uName(curU) Then
                Select Case f(1)
                    Case "F", "C", "N": cpF(f(1) & "|" & f(2)) = Array(Val(f(3)), Val(f(4)), Val(f(5))): cpSum = cpSum + Val(f(3))
                    Case "P"
                        If Not sEl.Exists(CLng(f(2))) Then Err.Raise vbObjectError + 36, , fn & ": plate " & f(2) & " is not in the snapshot: run step 1 again."
                        cpP(CLng(f(2))) = Val(f(3)): cpSum = cpSum + Val(f(3)) * PlateArea(CLng(f(2)))
                    Case "W": cpW = Val(f(3))
                    Case Else: Err.Raise vbObjectError + 36, , fn & ": unknown row '" & ln(i) & "'."
                End Select
            End If
        End If
    Next i
    If cpF.Count = 0 Then Err.Raise vbObjectError + 36, , fn & ": no loads of " & UnitText(curU) & ": run step 1 again."
    For Each e In sCapE: ar = ar + Abs(PlateArea(e)): Next e
    cpSum = cpSum - cpW * ar * capT
    If Abs(cpSum - SumP()) > 0.005 * Abs(SumP()) Then Err.Raise vbObjectError + 36, , UnitText(curU) & ": the loads on the cap sum to " & Format$(-cpSum, "0.0") & " kN, the pile heads to " & Format$(-SumP(), "0.0") & " kN: run step 1 again."
End Sub

' dead load that acts in the kinematic model (kN, down -): the loads on the cap, or the pile head loads (rigid cap, typed grid)
Private Function LoadSum() As Double
    If capPlates Then LoadSum = cpSum Else LoadSum = SumP()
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
Private Function PostTable(ByVal body As String, ByRef resp As String, Optional ByVal ep As String = "post/TABLE") As Boolean
    Dim sw As String, f As String
    PostTable = McApi("POST", ep, body, resp, 3)
    If PostTable Or InStr(1, resp, "no analysis result", vbTextCompare) = 0 Then Exit Function
    f = Environ$("TEMP") & "\Bridge_KIN_post.png"
    If Not Api("POST", "view/CAPTURE", "{""Argument"":{""EXPORT_PATH"":" & QS(f) & ",""SET_MODE"":""post"",""SET_HIDDEN"":true}}", sw) Then Exit Function
    PostTable = McApi("POST", ep, body, resp, 3)
End Function

Private Function HeadFile(ByVal dirP As String) As String
    HeadFile = dirP & "\dl_" & SafeName(grpName) & ".csv"
End Function

' head loads of the selected pier: file of step 1, or the typed cap load shared equally (typed grid, rigid cap)
Private Sub ReadHeadLoads(ByVal dirP As String, Optional ByVal withCap As Boolean = True)
    Dim fn As String, ln As Variant, i As Long, f As Variant, d As Object, p As Long, k As String
    stage = "ReadHeadLoads"
    ReDim dlP(1 To nP): ReDim dlN(1 To nP)
    If geoGrid Then
        For p = 1 To nP: dlP(p) = -DeadLoad() / nP: dlN(p) = dlP(p): Next p
        Exit Sub
    End If
    fn = HeadFile(dirP)
    If Not HasFile(fn) Then Err.Raise vbObjectError + 36, , "No pile head loads (" & fn & "): run step 1 with the analysed inertial model open."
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
    If CellTxt(Av(K_DLTYP)) <> "" Then Warn "The typed cap load is not used: the loads come from step 1."
    If capPlates And withCap Then ReadCapLoads dirP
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
    Dim pj As String, nm As String, resp As String, msg As String, old As String, lst As String, iu As Long, n As Long, t0 As Single, tA As Single, tRun As Date
    stage = "StepKinematic"
    Set kuvL = New Collection
    ReadCurves False, False
    ReadProfile
    ReadSteel
    LoadSnapshot SnapFolder()
    If geoGrid Then MakeDirs SnapFolder()
    CheckGroup True
    ' every model is built before the open one is closed: a wrong input stops here
    For iu = 1 To nU
        SelectUnit iu
        ReadHeadLoads SnapFolder()
        BuildKinematic
        n = n + TableChunks()
        lst = lst & UnitMcb(iu) & vbCrLf
        If HasFile(UnitMcb(iu)) Then old = old & UnitMcb(iu) & vbCrLf
    Next iu
    If Not GetKey() Then Err.Raise vbObjectError + 60, , "Cancelled: no MAPI key."
    McCloseHttp
    If Not Api("GET", "db/PJCF", "", pj) Then Err.Raise vbObjectError + 31, , "Civil NX does not answer (db/PJCF). " & Left$(pj, 200)
    nm = JsonStr(pj, "FILE_NAME")
    If askUser Then
        If UiMsg(U("A\u00E7\u0131k model (") & nm & U(") kapat\u0131lacak, kaydedilmemi\u015F de\u011Fi\u015Fiklikler kaybolur.") & vbCrLf & _
                 U("Kinematik model yeni dosyada kurulup \u00E7\u00F6z\u00FClecek (\u00F6nce d\u00FC\u015Fey y\u00FCk, sonra itme; kaz\u0131klarda mafsal). Civil NX her itme y\u00F6n\u00FC i\u00E7in yakla\u015F\u0131k 1 GB sonu\u00E7 dosyas\u0131 b\u0131rak\u0131r; makro bunlar\u0131 silmez:") & vbCrLf & lst & U("Devam edilsin mi?"), vbYesNo + vbExclamation, MSG_TITLE) <> vbYes Then
            StepKinematic = "STOPPED: cancelled.": Exit Function
        End If
        If old <> "" Then
            If UiMsg(U("Dosya var, \u00FCzerine yaz\u0131ls\u0131n m\u0131?") & vbCrLf & old, vbYesNo + vbQuestion, MSG_TITLE) <> vbYes Then StepKinematic = "STOPPED: cancelled.": Exit Function
        End If
    End If
    ' old results of the group go first: a run that stops half way must not leave two runs side by side
    For iu = 1 To nU
        DropFile SonucFile(UnitTag(iu)): DropFile SnapFolder() & "\keq_" & UnitTag(iu) & ".csv": DropFile SnapFolder() & "\kontrol_" & UnitTag(iu) & ".csv": DropFile SnapFolder() & "\mafsal_" & UnitTag(iu) & ".json"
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
        msg = msg & UnitText(iu) & " " & unitMcbF & ": " & nP & " piles, " & tbl("NODE").Count & " nodes, " & tbl("ELNK").Count & " links, " & tbl("MLFC").Count & " laws, " & tbl("IEHG").Count & " hinge elements, sent in " & Format$(Timer - t0, "0") & " s." & vbCrLf & "  Hinges in every pile: " & hzTxt & "." & vbCrLf
        Prog UnitText(iu) & " read back"
        resp = ReadBackCounts() & "  " & ReadBackValues() & "  " & IterNote() & vbCrLf
        msg = msg & "  " & resp
        If InStr(1, resp, "FAIL", vbBinaryCompare) > 0 Then StepKinematic = msg: Exit Function
        Prog UnitText(iu) & " analysis"
        tRun = DateAdd("s", -2, Now)
        tA = Analyse()
        msg = msg & "  Analysis " & Format$(tA, "0") & " s." & vbCrLf & BigFiles(NoMcb(unitMcbF))
        Prog UnitText(iu) & " results"
        msg = msg & UnitResults(iu, NoMcb(unitMcbF), tRun, True)
    Next iu
    n = 1
    For iu = 1 To nU
        If uName(iu) = showPick Then n = iu
    Next iu
    msg = msg & ShowUnit(uName(n)) & vbCrLf
    StepKinematic = "Kinematic models: " & nU & "." & vbCrLf & msg & "OK"
End Function

' results of one pier: every push read and checked, then its files
Private Function UnitResults(ByVal u As Long, ByVal base As String, ByVal t0 As Date, ByVal live As Boolean) As String
    Dim msg As String
    Set resF = CreateObject("Scripting.Dictionary"): Set resW = CreateObject("Scripting.Dictionary"): Set resR = CreateObject("Scripting.Dictionary")
    Set kLog = New Collection
    If pushX Then msg = msg & "  " & EvalCase("X", base, t0, live) & vbCrLf
    If pushY Then msg = msg & "  " & EvalCase("Y", base, t0, live) & vbCrLf
    msg = msg & "  " & DeadCheck() & vbCrLf
    UnitResults = msg & "  " & WriteResults() & "  " & WriteHeads(u)
    WriteControl
    WriteHinges SnapFolder()
End Function

' places and fiber sections of the pile hinges for the pier push: depths below the pile head. The cover gets the curve that fades out (last
' strain 0.08): the one that drops to zero at 0.005 stops a push when many pile heads spall in one step (measured 2026-12-24)
Private Sub WriteHinges(ByVal dirP As String)
    Dim i As Long, z As String, m As String, b As String, k As Variant
    For i = 0 To UBound(zoA)
        z = z & IIf(i > 0, ",", "") & "[" & JN(zoA(i)) & "," & JN(zoB(i)) & ",""PILE" & SecTag(IIf(i = 0 Or nSec = 1, 1, 2)) & """]"
    Next i
    For Each k In tbl("FIMP")
        If InStr(1, k, """NAME"":""COVER""", vbBinaryCompare) > 0 Then k = Replace(k, """USE_EPSILON_CU"":true,""EPSILON_CU"":0.005}", """USE_EPSILON_CU"":true,""EPSILON_CU"":0.08}")
        m = m & IIf(m = "", "", ",") & k
    Next k
    For Each k In tbl("FIBR"): b = b & IIf(b = "", "", ",") & k: Next k
    WriteUtf8NoBom dirP & "\mafsal_" & UnitTag(curU) & ".json", "{""zones"":[" & z & "],""FIMP"":{" & m & "},""FIBR"":{" & b & "}}"
End Sub

' checks of every step (kN, kNm, mrad)
Private Sub WriteControl()
    Dim c As Variant, s As String
    s = "# unit=" & uName(curU) & "; kin=" & unitMcbF & "; steps=" & nStep & "+" & nStep & "; module=" & SCRIPT_ID & " " & SCRIPT_VERSION & vbLf & _
        "dir;step;pile_force_gap_kN;pile_moment_gap_kNm;sum_X_kN;sum_Y_kN;sum_Z_gap_kN;stable;hinges_past_peak;hinge_moment_max_kNm;hinge_rot_civil_mrad;hinge_rot_own_mrad;no_hinge_M_to_yield" & vbLf
    For Each c In kLog: s = s & c & vbLf: Next c
    WriteUtf8NoBom SnapFolder() & "\kontrol_" & UnitTag(curU) & ".csv", s
End Sub

' analysis control of the new model, for the report: the link iteration may depend on it (not measured)
Private Function IterNote() As String
    Dim resp As String
    If Api("GET", "db/ACTL", "", resp) Then IterNote = "Analysis control: " & Left$(Compact(resp), 300) Else IterNote = "Analysis control: program default (db/ACTL is empty)."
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
    Av(K_S_YAY) = nm & " | " & Format$(Now, "yyyy-mm-dd hh:nn") & " | " & IIf(gate = 1, IIf(keqAvg, "k_eq ort.", "k_eq") & IIf(keqLow = 2 And nLow(1) + nLow(2) + nLow(3) + nLow(4) > 0, " (hareketsiz y_EQ)", ""), "y_EQ") & " | " & IIf(vert = 1, "z0", "z_EQ")
    StepSprings = "Springs into " & nm & IIf(pierRoute, " (" & UnitList() & ", each its own)", "") & ": " & n & " pile nodes, gate " & gate & IIf(gate = 1, IIf(keqAvg, " (kinematic k_eq, depth average on every pile)", " (kinematic k_eq per pile)"), " (typed y_EQ)") & _
                  ", vertical " & IIf(vert = 1, "initial", "typed z_EQ") & "." & vbCrLf & IIf(gate = 1, LowText() & vbCrLf, "") & msg & vbCrLf & _
                  "The model is not saved: save it in Civil NX after checking." & vbCrLf & IIf(InStr(1, msg, "FAIL", vbBinaryCompare) > 0, "", "OK")
End Function

' springs of every pier of the group; gate 1 takes the sheet's results (one pile group) or each pier's own results file
Private Function GroupSprings(ByVal gate As Long, ByVal vert As Long) As String
    Dim u As Long, s As String, v As Variant, r0 As Range
    If geoGrid Then Err.Raise vbObjectError + 36, , "The springs go to the piles of the open model, the typed grid has its own node numbers: set " & ws.Name & "!" & ayar.Cells(K_GEO + 1, 1).Address(False, False) & " to MODEL and run step 3 again. Nothing was written."
    Erase nLow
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
    Dim sdx As Double, sdy As Double, kz As Double, d As Double, c As Long, buf() As String, nb As Long, rx As Long, ry As Long, s0 As String
    stage = "SpringBody"
    Set kx = CreateObject("Scripting.Dictionary"): Set ky = CreateObject("Scripting.Dictionary")
    If gate = 1 Then
        For i = 1 To UBound(v, 1)
            key = CLng(v(i, 2)) & "|" & CLng(v(i, 3)) & "|" & CLng(v(i, 4))
            kx(key) = CDbl(v(i, 19)): ky(key) = CDbl(v(i, 20))
            ' a node without a k_eq of its own (note of step 2) takes the picked stiffness (LowK), before any averaging
            s0 = CStr(v(i, 22))
            If InStr(1, s0, "X: ", vbBinaryCompare) > 0 Then
                kx(key) = LowK(CDbl(v(i, 8)), pmX(Min4(UBound(rowX) - CLng(v(i, 2)) + 1)))
                If InStr(1, s0, "X: back", vbBinaryCompare) > 0 Then nLow(2) = nLow(2) + 1 Else nLow(1) = nLow(1) + 1
            End If
            If InStr(1, s0, "Y: ", vbBinaryCompare) > 0 Then
                ky(key) = LowK(CDbl(v(i, 8)), pmY(Min4(UBound(rowY) - CLng(v(i, 3)) + 1)))
                If InStr(1, s0, "Y: back", vbBinaryCompare) > 0 Then nLow(4) = nLow(4) + 1 Else nLow(3) = nLow(3) + 1
            End If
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

' p-y stiffness (kN/m2) of a node without k_eq: starting stiffness x the front factor of step 2 (0.90 at most),
' or the curve at its typed y_EQ x the front factor of the sheet
Private Function LowK(ByVal d As Double, ByVal f As Double) As Double
    Dim c As Long
    c = NearestCurve(d)
    If keqLow = 2 Then
        If pyYeq(c) <= 0 Then pyYeq(c) = PyNumC(ws.Cells(pyRow(c) + 1, PYC + 3), "y_EQ of the p-y curve at " & JN(pyD(c)) & " m", True)
        LowK = CurveSecant(c, pyYeq(c)) * f
    Else
        LowK = CurveInitial(c) * PmUse(f)
    End If
End Function

Private Function LowText() As String
    LowText = "p-y of nodes without k_eq (" & IIf(keqLow = 2, "typed y_EQ", "starting stiffness") & " x Pm): hardly moving " & nLow(1) & " (X), " & nLow(3) & " (Y); moving backwards " & nLow(2) & " (X), " & nLow(4) & " (Y)."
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
    If nStep < 1 Or nStep > 500 Then Err.Raise vbObjectError + 35, , ws.Name & ": the number of load steps must be 1 to 500 (20 = 20 for the head loads + 20 for the ground push)."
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
    If HasFile(SnapFolder() & "\PJCF.json") Then t = JsonStr(ReadUtf8(SnapFolder() & "\PJCF.json"), "DIR")      ' the typed grid has no step 1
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
    ReDim pyD(1 To PY_NC): ReDim pyNp(1 To PY_NC): ReDim pyY(1 To PY_NC, 1 To PY_NPT): ReDim pyP(1 To PY_NC, 1 To PY_NPT): ReDim pyYeq(1 To PY_NC): ReDim pyRow(1 To PY_NC)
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
            pyN = pyN + 1: pyD(pyN) = dep: lastD = dep: pyNp(pyN) = np: pyRow(pyN) = r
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
        Call GridPiles: curU = 1        ' without Call the name is a line label (18c to 26a: no piles)
        Exit Sub
    End If
    If Not HasFile(dirP & "\NODE.json") Then Err.Raise vbObjectError + 38, , "No snapshot in " & dirP & ": run step 1 with the inertial model open."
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
            sEl(id) = Array(typ, nd, NumAfter(rec, 1, """ANGLE"":"), NumAfter(rec, 1, """STYPE"":"), CLng(NumAfter(rec, 1, """SECT"":")), CLng(NumAfter(rec, 1, """MATL"":")))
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
    If HasFile(dirP & "\RIGD.json") Then Set sRigd = ParseJson(ReadUtf8(dirP & "\RIGD.json"))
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
    Dim offX As Double, offY As Double, gapX As Double, gapY As Double, capTxt As String
    If Not geoGrid Then
        If HasFile(snapDirTxt & "\SECT.json") Then sec = Compact(ReadUtf8(snapDirTxt & "\SECT.json"))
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
        capTxt = "rigid": If capPlates Then capTxt = UBound(sCapE) + 1 & " plates"      ' no IIf: it works out both, there are no plates on a rigid cap
        CheckGroup = CheckGroup & "  " & UnitText(u) & ": " & nP & " piles (" & nx & " x " & ny & "), " & nPN & " pile nodes, segment " & JN(Round(segL, 4)) & " m, length " & JN(pDep(1, nPN \ nP - 1)) & " m, cap " & _
                     capTxt & IIf(pierRoute, ", turned " & JN(Round(unitAng, 3)) & " deg", "") & "." & vbCrLf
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
'  pile hinges: steel of the pile, places, fiber section (TKDY 7.2.4, Annex 5A)
' ============================================================================
' steel block of the sheet (M_KIN_DONATI); curves with the expected strengths 1.3 fck / 1.2 fyk (5.4.1.5)
Private Sub ReadSteel()
    Dim r As Range, v(0 To 7) As Variant, k As Long, nm As Variant, s As String, rb As Double, t As Long, sp As Double, fe As Double, x As Double, ac As Double
    stage = "ReadSteel"
    nm = Array("bar count", "bar diameter (mm)", "spiral diameter (mm)", "spiral spacing top (mm)", "spiral spacing deeper (mm)", "clear cover to the spiral (mm)", "concrete class (C30)", "steel class (B420C / B500C)")
    Set r = McAnchor(ws, N_DONATI, A_DONATI, True)
    If r.Cells.Count < 8 Then Err.Raise vbObjectError + 59, , "Name " & N_DONATI & " on " & ws.Name & " must hold 8 cells."
    For k = 0 To 7
        v(k) = r.Cells(k + 1, 1).Value
        If CellTxt(v(k)) = "" Then Err.Raise vbObjectError + 59, , ws.Name & "!" & r.Cells(k + 1, 1).Address(False, False) & ": type the pile steel, " & nm(k) & ". The kinematic run has hinges in every pile and needs it."
        If k < 6 Then
            If Not IsNumeric(v(k)) Then Err.Raise vbObjectError + 59, , ws.Name & "!" & r.Cells(k + 1, 1).Address(False, False) & " (" & nm(k) & ") must be a number."
            If CDbl(v(k)) <= 0 Then Err.Raise vbObjectError + 59, , ws.Name & "!" & r.Cells(k + 1, 1).Address(False, False) & " (" & nm(k) & ") must be > 0."
        End If
    Next k
    stNB = CLng(v(0)): stDB = v(1) / 1000#: stDS = v(2) / 1000#: stCV = v(5) / 1000#
    s = Fold(CellTxt(v(6)))
    If Left$(s, 1) = "C" Then s = Mid$(s, 2)
    stFck = Val(s)
    If stFck < 16 Or stFck > 60 Then Err.Raise vbObjectError + 59, , ws.Name & ": concrete class '" & CellTxt(v(6)) & "' of the pile is not read (C30)."
    Select Case Fold(CellTxt(v(7)))
        Case "B420C": stFy = 1.2 * 420000#: stFu = 1.2 * 550000#       ' fsu of Table 5A.1, raised like fsy (owner 2026-12-20)
        Case "B500C": stFy = 1.2 * 500000#: stFu = 1.2 * 650000#
        Case Else: Err.Raise vbObjectError + 59, , ws.Name & ": steel class '" & CellTxt(v(7)) & "' of the pile is not B420C or B500C (TKDY Table 5A.1)."
    End Select
    stDo = gD - 2 * stCV - stDS: rb = gD / 2 - stCV - stDS - stDB / 2
    If CDbl(v(0)) <> stNB Or stNB < 6 Or rb <= stDB Then Err.Raise vbObjectError + 59, , ws.Name & ": the pile steel does not fit D = " & JN(gD) & " m (at least 6 bars, inside the cover)."
    If 2 * M_PI * rb / stNB <= stDB Then Err.Raise vbObjectError + 59, , ws.Name & ": " & stNB & " bars of " & JN(CDbl(v(1))) & " mm do not fit on one ring."
    stFco = 1300# * stFck: stEc = 5000# * Sqr(1.3 * stFck) * 1000#
    nSec = IIf(Abs(v(3) - v(4)) < 0.001, 1, 2)
    For t = 1 To 2
        sp = v(2 + t) / 1000#
        If sp >= stDo Then Err.Raise vbObjectError + 59, , ws.Name & ": the spiral spacing is larger than the spiral."
        ac = stNB * M_PI * stDB ^ 2 / 4 / (M_PI * stDo ^ 2 / 4)
        scS(t) = sp
        scRho(t) = 4 * M_PI * stDS ^ 2 / 4 / (stDo * sp)                              ' (5A.9)
        scKe(t) = (1 - sp / 2 / stDo) / (1 - ac)                                    ' (5A.10b)
        If scKe(t) > 1 Then Warn "Spiral spacing " & JN(CDbl(v(2 + t))) & " mm: ke of TKDY (5A.10b) is " & Format$(scKe(t), "0.000") & " (over 1)."
        fe = 0.5 * scKe(t) * scRho(t) * stFy: scFl(t) = fe                          ' (5A.8)
        x = 2.254 * Sqr(1 + 7.94 * fe / stFco) - 2 * fe / stFco - 1.254             ' (5A.7)
        scFcc(t) = x * stFco: scEcc(t) = 0.002 * (1 + 5 * (x - 1))
        scEcu(t) = 0.0035 + 0.07 * Sqr(scKe(t) * scRho(t) * stFy / stFco)           ' (5.4b)
    Next t
    SectionFibers rb
End Sub

' fibers of the own section calculation: 44 sectors x (1 cover ring + 8 core rings) and the bars; pairs of equal height are one fiber
Private Sub SectionFibers(ByVal rb As Double)
    Dim i As Long, j As Long, n As Long, r0 As Double, r1 As Double, h As Double, c As Double, rc As Double
    rc = stDo / 2: h = M_PI / 44
    fbN = 9 * 22 + stNB \ 2 + 1
    ReDim fbA(1 To fbN): ReDim fbZ(1 To fbN): ReDim fbM(1 To fbN)
    For i = 0 To 8
        If i = 0 Then r0 = rc: r1 = gD / 2 Else r0 = rc * (i - 1) / 8: r1 = rc * i / 8
        c = 2 / 3 * (r1 ^ 3 - r0 ^ 3) / (r1 ^ 2 - r0 ^ 2) * Sin(h) / h
        For j = -11 To 10
            n = n + 1
            fbA(n) = 2 * (r1 ^ 2 - r0 ^ 2) * h: fbZ(n) = c * Sin((2 * j + 1) * h): fbM(n) = IIf(i = 0, 1, 2)
        Next j
    Next i
    For i = 0 To stNB \ 2
        n = n + 1
        fbA(n) = M_PI * stDB ^ 2 / 4 * IIf(i = 0 Or 2 * i = stNB, 1, 2): fbZ(n) = rb * Cos(2 * M_PI * i / stNB): fbM(n) = 0
    Next i
    Set tbIx = CreateObject("Scripting.Dictionary")
    tbN = 0
    ReDim tbM(0 To NKG, 1 To 40): ReDim tbEA(0 To NKG, 1 To 40): ReDim tbES(0 To NKG, 1 To 40): ReDim tbEI(0 To NKG, 1 To 40)
    ReDim tbLm(1 To 40): ReDim tbY(1 To 40)
End Sub

' stress and tangent of a fiber (material 0 steel, 1 cover, 2 core of section t); compression +
Private Sub FiberLaw(ByVal m As Long, ByVal t As Long, ByVal e As Double, ByRef f As Double, ByRef et As Double)
    Dim a As Double, q As Double
    f = 0: et = 0
    If m = 0 Then
        a = Abs(e)
        If a <= stFy / ESTEEL Then
            f = ESTEEL * a: et = ESTEEL
        ElseIf a <= 0.008 Then
            f = stFy
        ElseIf a <= 0.08 Then
            q = (0.08 - a) / 0.072
            f = stFu - (stFu - stFy) * q * q: et = 2 * (stFu - stFy) * q / 0.072
        End If
        If e < 0 Then f = -f
    ElseIf e > 0 Then
        If m = 2 Then
            If e <= scEcu(t) Then Mander e, scFcc(t), scEcc(t), f, et
        ElseIf e <= 0.004 Then
            Mander e, stFco, 0.002, f, et
        ElseIf e < 0.005 Then                       ' cover: straight to zero between 0.004 and 0.005
            Mander 0.004, stFco, 0.002, f, et
            et = -f / 0.001: f = f * (0.005 - e) / 0.001
        End If
    End If
End Sub

Private Sub Mander(ByVal e As Double, ByVal fcc As Double, ByVal ecc As Double, ByRef f As Double, ByRef et As Double)
    Dim r As Double, x As Double, xr As Double, d As Double
    r = stEc / (stEc - fcc / ecc): x = e / ecc: xr = x ^ r: d = r - 1 + xr
    f = fcc * x * r / d: et = fcc * r * (r - 1) * (1 - xr) / d ^ 2 / ecc
End Sub

' moment at axial force N (compression +) and curvature k: e0 goes in and out; tangents, largest bar strain; True = converged
Private Function SecMK(ByVal t As Long, ByVal n As Double, ByVal k As Double, ByRef e0 As Double, ByRef m As Double, ByRef ea As Double, ByRef es As Double, ByRef ei As Double, ByRef eb As Double) As Boolean
    Dim it As Long, i As Long, e As Double, f As Double, et As Double, r As Double, x As Double
    For it = 1 To 300
        r = n: m = 0: ea = 0: es = 0: ei = 0: eb = 0
        For i = 1 To fbN
            e = e0 + k * fbZ(i)
            FiberLaw fbM(i), t, e, f, et
            x = f * fbA(i): r = r - x: m = m + x * fbZ(i)
            x = et * fbA(i): ea = ea + x: x = x * fbZ(i): es = es + x: ei = ei + x * fbZ(i)
            If fbM(i) = 0 Then If Abs(e) > eb Then eb = Abs(e)
        Next i
        If Abs(r) < 0.000001 Then SecMK = True: Exit Function
        x = r / IIf(ea > 100000#, ea, 100000#)
        If x > 0.0002 Then x = 0.0002
        If x < -0.0002 Then x = -0.0002
        e0 = e0 + x
    Next it
End Function

Private Function KappaG(ByVal j As Long) As Double
    If j <= 70 Then KappaG = j * 0.0002 Else KappaG = 0.014 + 0.0005 * (j - 70)
    KappaG = KappaG * 1.2 / gD
End Function

' moment table of section t at N rounded to 100 kN: rows up to the first fall of the moment, first yield moment (bar strain fy / Es)
Private Function SecTab(ByVal t As Long, ByVal n As Double) As Long
    Dim i As Long, key As Long, j As Long, e0 As Double, m As Double, ea As Double, es As Double, ei As Double, eb As Double, m0 As Double, eb0 As Double, y As Double, ended As Boolean, at As Double
    i = Int(n / 100# + 0.5): key = t * 1000000 + i
    If tbIx.Exists(key) Then SecTab = tbIx(key): Exit Function
    If tbN = UBound(tbLm) Then
        j = tbN + 40
        ReDim Preserve tbM(0 To NKG, 1 To j): ReDim Preserve tbEA(0 To NKG, 1 To j): ReDim Preserve tbES(0 To NKG, 1 To j): ReDim Preserve tbEI(0 To NKG, 1 To j)
        ReDim Preserve tbLm(1 To j): ReDim Preserve tbY(1 To j)
    End If
    tbN = tbN + 1: SecTab = tbN: tbIx(key) = tbN
    For j = 1 To fbN: at = at + fbA(j): Next j
    e0 = i * 100# / (at * 30000000#): y = -1: tbLm(tbN) = -1
    For j = 0 To NKG
        If Not SecMK(t, i * 100#, KappaG(j), e0, m, ea, es, ei, eb) Then Exit For
        If j > 0 And Not ended Then ended = (m <= m0)
        If y < 0 And j > 0 And eb >= stFy / ESTEEL Then y = m0 + (m - m0) * (stFy / ESTEEL - eb0) / (eb - eb0)
        If Not ended Then tbLm(tbN) = j: tbM(j, tbN) = m: tbEA(j, tbN) = ea: tbES(j, tbN) = es: tbEI(j, tbN) = ei
        If ended And y >= 0 Then Exit For
        m0 = m: eb0 = eb
    Next j
    If tbLm(tbN) < 0 Then Err.Raise vbObjectError + 46, , UnitText(curU) & ": a pile axial force of " & i * 100 & " kN (compression +) is more than the pile section with the typed steel can carry."
    m = tbM(tbLm(tbN), tbN)
    If y < 0 Or y > m Then y = m
    tbY(tbN) = y
End Function

' places of the hinges along a pile of the selected pier (the same in every pile) and the node / element layout:
' top Lp / 2 with Lp = 0.044 fye db (7.2.4.2); D at every t-z boundary (7.2.4.3) and where the ground movement jumps
' (over 10 % of the head movement and 5 mm within one metre, the steepest metre; foundations.md 2026-12-20)
Private Sub PileLayout()
    Dim zn As Collection, z As Variant, L As Long, tip As Double, a As Double, b As Double, lt As Double, i As Long, j As Long, p As Long, q As Long, s As Long, ns As Long
    Dim ja() As Double, jd() As Double, nJ As Long, dd As Long, t As Double, cut() As Double, nc As Long, best As Long, hit As Boolean, id As Long
    stage = "PileLayout " & UnitText(curU)
    ns = nPN \ nP - 1: tip = pDep(1, ns)
    For p = 1 To nP
        For s = 1 To ns
            If Abs(sNX(sNid(pNode(p, s))) - pX(p)) > 0.001 Or Abs(sNY(sNid(pNode(p, s))) - pY(p)) > 0.001 Then Err.Raise vbObjectError + 53, , "Pile " & pHead(p) & " is not vertical: the kinematic run with hinges is for vertical piles."
        Next s
    Next p
    lt = Round(0.044 * stFy / 1000# * stDB * 1000# / 2000#, 3)
    Set zn = New Collection
    hzTxt = "top " & JN(lt) & " m"
    ' t-z boundaries; two that touch are one longer hinge
    a = -1: b = -1
    For L = 1 To tzN
        If L < tzN And tzBot(L) < tip - 0.001 Then
            If tzBot(L) - gD / 2 < b - EPS Then
                b = tzBot(L) + gD / 2
            Else
                If b > 0 Then AddZone zn, a, b, lt, tip, "t-z"
                a = tzBot(L) - gD / 2: b = tzBot(L) + gD / 2
            End If
        End If
    Next L
    If b > 0 Then AddZone zn, a, b, lt, tip, "t-z"
    ' jumps of the ground movement, the steepest first
    ReDim ja(1 To 4 * pfN + 4): ReDim jd(1 To 4 * pfN + 4)
    For dd = 1 To 2
        If (dd = 1 And pushX) Or (dd = 2 And pushY) Then JumpMetres dd, tip, ja, jd, nJ
    Next dd
    Do
        best = 0
        For i = 1 To nJ
            If jd(i) > 0 Then
                If best = 0 Then
                    best = i
                ElseIf jd(i) > jd(best) + 0.000000000001 Then
                    best = i
                End If
            End If
        Next i
        If best = 0 Then Exit Do
        jd(best) = 0
        a = ja(best) + 0.5 - gD / 2: b = ja(best) + 0.5 + gD / 2: hit = (a < lt - EPS)
        For Each z In zn
            If a < z(1) - EPS And b > z(0) + EPS Then hit = True
        Next z
        If Not hit Then AddZone zn, a, b, lt, tip, "ground movement"
    Loop
    ' cuts of the elements; one closer than 0.05 m to a node of the model takes the node
    nc = 0: ReDim cut(0 To 2 * zn.Count + 1)
    cut(0) = SnapCut(lt, tip)
    ReDim zoA(0 To zn.Count): ReDim zoB(0 To zn.Count)
    zoA(0) = 0: zoB(0) = cut(0)
    For i = 1 To zn.Count
        zoA(i) = SnapCut(zn(i)(0), tip): zoB(i) = SnapCut(zn(i)(1), tip)
        cut(2 * i - 1) = zoA(i): cut(2 * i) = zoB(i): nc = 2 * i
    Next i
    ' layout: nodes of the model and cuts by depth
    ReDim zL(0 To ns + nc + 1): ReDim sL(0 To ns + nc + 1)
    nL = -1
    For s = 0 To ns
        nL = nL + 1: zL(nL) = pDep(1, s): sL(nL) = s
    Next s
    For i = 0 To nc
        hit = False
        For j = 0 To nL
            If Abs(zL(j) - cut(i)) < 0.0005 Then hit = True
        Next j
        If Not hit Then
            j = nL
            Do While zL(j) > cut(i): zL(j + 1) = zL(j): sL(j + 1) = sL(j): j = j - 1: Loop
            zL(j + 1) = cut(i): sL(j + 1) = -1: nL = nL + 1
        End If
    Next i
    ReDim hL(0 To nL): hzN = 0
    For q = 1 To nL
        t = (zL(q - 1) + zL(q)) / 2
        For i = 0 To zn.Count
            If t > zoA(i) And t < zoB(i) Then hL(q) = IIf(i = 0 Or nSec = 1, 1, 2)
        Next i
        If hL(q) > 0 Then hzN = hzN + 1
    Next q
    ReDim eNode(1 To nP, 0 To nL): ReDim eElem(1 To nP, 0 To nL): ReDim eUp(1 To nP, 0 To nL)
    id = 0
    For p = 1 To nP
        s = -1
        For q = 0 To nL
            If sL(q) >= 0 Then
                s = sL(q): eNode(p, q) = pNode(p, s)
            Else
                eNode(p, q) = SER_SPLIT + id: id = id + 1
            End If
        Next q
        For q = 1 To nL
            If sL(q - 1) >= 0 Then s = sL(q - 1): eElem(p, q) = pElem(p, s) Else eElem(p, q) = eNode(p, q - 1)
            If pElem(p, s) >= SER_SPLIT Then Err.Raise vbObjectError + 58, , "Pile element " & pElem(p, s) & " is " & SER_SPLIT & " or more: the split elements take these numbers."
            eUp(p, q) = (CLng(Val(sEl(pElem(p, s))(1)(0))) <> pNode(p, s))        ' the element runs upward
        Next q
    Next p
End Sub

' one deeper hinge: under the top hinge, above the tip; its text for the report
Private Sub AddZone(zn As Collection, ByVal a As Double, ByVal b As Double, ByVal lt As Double, ByVal tip As Double, ByVal what As String)
    If a < lt Then Warn UnitText(curU) & ": the hinge at " & JN(Round((a + b) / 2, 3)) & " m (" & what & ") touches the top hinge: it starts under it.": a = lt
    If b > tip Then b = tip
    If b - a < 0.05 Then Exit Sub
    zn.Add Array(Round(a, 3), Round(b, 3))
    hzTxt = hzTxt & ", " & JN(Round(a, 3)) & "-" & JN(Round(b, 3)) & " m (" & what & ")"
End Sub

Private Function SnapCut(ByVal z As Double, ByVal tip As Double) As Double
    Dim s As Long
    s = CLng(Round(z / segL))
    SnapCut = Round(z, 3)
    If Abs(z - s * segL) < 0.05 Then SnapCut = Round(s * segL, 6)
    If SnapCut > tip Then SnapCut = tip
End Function

' metres [a, a + 1] where the ground movement changes by more than 10 % of the head value and 5 mm; metres that follow each other give one, the steepest
Private Sub JumpMetres(ByVal dd As Long, ByVal tip As Double, ja() As Double, jd() As Double, ByRef jn As Long)
    Dim c() As Double, n As Long, i As Long, j As Long, t As Double, u0 As Double, du As Double, runOn As Boolean, lastA As Double
    ReDim c(1 To 2 * pfN)
    For i = 1 To pfN
        For j = 0 To 1
            t = pfD(i) - j
            If t >= -EPS And t + 1 <= tip + EPS And t + 1 <= pfD(pfN) + EPS Then n = n + 1: c(n) = t
        Next j
    Next i
    For i = 2 To n
        t = c(i): j = i - 1
        Do While j >= 1
            If c(j) > t Then c(j + 1) = c(j): j = j - 1 Else Exit Do
        Loop
        c(j + 1) = t
    Next i
    u0 = Abs(ProfileAt(0, dd))
    For i = 1 To n
        du = Abs(ProfileAt(c(i) + 1, dd) - ProfileAt(c(i), dd))
        If du > 0.1 * u0 And du >= 0.005 Then
            If runOn And c(i) - lastA <= 1 + EPS Then
                If du > jd(jn) + 0.000000000001 Then ja(jn) = c(i): jd(jn) = du
            Else
                jn = jn + 1: ja(jn) = c(i): jd(jn) = du
            End If
            runOn = True: lastA = c(i)
        Else
            runOn = False
        End If
    Next i
End Sub

' materials, fiber section(s), hinge property and its elements; bodies: tools/kinematic/measure/one_pile_fiber_th.json and
' midas-nx/fixtures/fimp_article_examples.json (MANDER, PARKMD)
Private Sub HingeTables()
    Dim t As Long, p As Long, q As Long, fc As String, nm As String, k As String, pr As String, pk As String, rc As Double
    stage = "HingeTables"
    TAdd "FIMP", "1", "{""NAME"":""ST"",""MATL_TYPE"":""STEEL"",""HYS_MODEL"":""PM"",""STEEL"":{""PARKMD"":{""FY"":" & JN(stFy) & ",""FU"":" & JN(stFu) & ",""ES"":" & JN(ESTEEL) & ",""EPSILON_SH"":0.008,""EPSILON_SU"":0.08}}}"
    ' cover: entered as confined concrete without confinement and a last strain of 0.005, which gives the TKDY curve; as unconfined
    ' concrete Civil NX follows the tangent at 0.004 down to 0.0076 and does not use EPSILON_SP (measured 2026-12-20)
    TAdd "FIMP", "2", "{""NAME"":""COVER"",""MATL_TYPE"":""CONC"",""HYS_MODEL"":""MANDER"",""CONC"":{""MANDER"":{""CONC_TYPE"":1," & _
        """KE"":{""SC_REBAR_TYPE"":0,""OPT_ACC"":true,""ACC"":0,""OPT_AE"":true,""AE"":0,""OPT_KE"":true,""KE"":1,""OPT_FL"":true,""FL"":0.001}," & _
        """CCS"":{""OPT_FCC"":true,""FCC"":" & JN(stFco) & ",""OPT_EPSILON_CC"":true,""EPSILON_CC"":0.002,""OPT_EPSILON_CY"":false,""EPSILON_CY"":0.002,""OPT_ENABLE_EPSILON_CU"":true,""USE_RHO_S"":false,""RHO_S"":0,""IDX_STEEL_MATERIAL"":0,""USE_EPSILON_CU"":true,""EPSILON_CU"":0.005}," & _
        UcdJson() & "," & Field2(0) & "}}}"
    rc = M_PI * stDo ^ 2 / 4
    For t = 1 To nSec
        TAdd "FIMP", CStr(2 + t), "{""NAME"":""CORE" & SecTag(t) & """,""MATL_TYPE"":""CONC"",""HYS_MODEL"":""MANDER"",""CONC"":{""MANDER"":{""CONC_TYPE"":1," & _
            """KE"":{""SC_REBAR_TYPE"":3,""OPT_ACC"":false,""ACC"":" & JN(rc - stNB * M_PI * stDB ^ 2 / 4) & ",""OPT_AE"":false,""AE"":" & JN(rc * (1 - scS(t) / 2 / stDo)) & _
            ",""OPT_KE"":true,""KE"":" & JN(scKe(t)) & ",""OPT_FL"":true,""FL"":" & JN(scFl(t)) & "}," & _
            """CCS"":{""OPT_FCC"":true,""FCC"":" & JN(scFcc(t)) & ",""OPT_EPSILON_CC"":true,""EPSILON_CC"":" & JN(scEcc(t)) & ",""OPT_EPSILON_CY"":false,""EPSILON_CY"":" & JN(scEcc(t)) & _
            ",""OPT_ENABLE_EPSILON_CU"":true,""USE_RHO_S"":false,""RHO_S"":" & JN(scRho(t)) & ",""IDX_STEEL_MATERIAL"":2,""USE_EPSILON_CU"":true,""EPSILON_CU"":" & JN(scEcu(t)) & "}," & _
            UcdJson() & "," & Field2(t) & "}}}"
    Next t
    fc = FiberList()
    For t = 1 To nSec
        nm = """CORE" & SecTag(t) & """"
        TAdd "FIBR", CStr(t), "{""NAME"":""PILE" & SecTag(t) & """,""SECT_KEY"":1,""ASSIGN_TYPE"":0,""FIMP_NAME"":[""ST"",""COVER""," & nm & "," & nm & "," & nm & "," & nm & "]," & _
            """FIMP_COLOR"":[{""R"":200,""G"":60,""B"":60},{""R"":200,""G"":200,""B"":200},{""R"":120,""G"":120,""B"":120},{""R"":200,""G"":60,""B"":60},{""R"":200,""G"":200,""B"":200},{""R"":120,""G"":120,""B"":120}]," & _
            """FIBR_BASE"":[" & fc & "],""OPT_MONITORED_FIBER"":false,""MONITORED_FIBER"":[0,0,0,0,0,0,0,0]}"
    Next t
    ' the numbers inside ALL_PROP are program defaults; a fiber hinge does not use them
    pk = ",""YIELDSTRENGTHOPT"":0,""DEFORMDEFINETYPE"":1,""INITSTIFFNESS"":1,""PALPHADELTA"":0,""COMPONENTPROPS"":{""CRACKFORCE"":[0.5,0.5],""CRACKMOMENT"":[0.5,0.5],""YIELDFORCE"":[1,1],""YIELDMOMENT"":[1,1]," & _
         """ULTIMATEFORCE"":[1,1],""ULTIMATEMOMENT"":[1,1],""YIELDDISP1ST"":[0.1,0.1],""YIELDROTN1ST"":[0.1,0.1],""YIELDDISP2ND"":[0.2,0.2],""YIELDROTN2ND"":[0.2,0.2],""YIELDDISP3RD"":[0.3,0.3],""YIELDROTN3RD"":[0.3,0.3]," & _
         """STIFFRATIO1ST"":[0.5,0.5],""STIFFRATIO2ND"":[0.1,0.1],""DEFORMCAPACITY"":[[0.5,1,2,4,8],[0.5,1,2,4,8]]}}}"
    For q = 1 To 6
        pr = pr & "{""KINEMA"":{""SYMMETRIC"":" & IIf(q <= 3, 1, 0) & pk & ","
    Next q
    pr = pr & "{},{}"
    For t = 1 To nSec
        TAdd "IEHP", CStr(t), "{""NAME"":""HINGE" & SecTag(t) & """,""DESC"":"""",""DEFINITION"":""FIBER"",""HINGE_TYPE"":""DIST"",""INTERACTION_TYPE"":""NONE"",""MATERIAL_TYPE"":""RC"",""LOCATION"":""I""," & _
            """USEIEHCLOCATION"":""AUTO"",""FIBER_AUTO_USER"":""USER"",""FIBER_KEY"":" & t & ",""SECT_KEY"":1,""USE_CONS_OUTPL"":0,""CONS_OUTPL"":false,""EXIST_IJ_PROP"":[false,false,false,false,false,false,false],""MULT_DATA"":[]," & _
            """COMPONENT_DIR"":[true,false,false,false,true,true],""HYSTERESIS_MODEL"":[""KIN"",""KIN"",""KIN"",""KIN"",""KIN"",""KIN"","""","""",""""],""SECTION_NUM"":[5,5,5,5,5,5],""ALL_PROP"":[" & pr & "],""ALL_SUBPROP"":[" & pr & "]}"
    Next t
    For p = 1 To nP
        For q = 1 To nL
            If hL(q) > 0 Then TAdd "IEHG", CStr(eElem(p, q)), "{""PROP_NAME"":""HINGE" & SecTag(hL(q)) & """,""FIBER_NAME"":""PILE" & SecTag(hL(q)) & """}"
        Next q
    Next p
End Sub

Private Function SecTag(ByVal t As Long) As String
    If nSec = 2 Then SecTag = IIf(t = 1, "_UST", "_ALT")
End Function

Private Function UcdJson() As String
    UcdJson = """UCD"":{""OPT_FCO"":true,""FCO"":" & JN(stFco) & ",""OPT_EPSILON_CO"":true,""EPSILON_CO"":0.002,""OPT_EPSILON_CY"":true,""EPSILON_CY"":0.0014,""OPT_EPSILON_SP"":true,""EPSILON_SP"":0.005,""IDX_EC"":0,""EC"":" & JN(stEc) & ",""IDX_FT"":2,""FT"":0,""EPSILON_T"":0}"
End Function

' rebar data of the confinement (t = 0: none); read by the program only where a user flag is off
Private Function Field2(ByVal t As Long) As String
    Dim ab As Double, sp As Double, rh As Double
    If t > 0 Then ab = stNB * M_PI * stDB ^ 2 / 4: sp = scS(t): rh = scRho(t)
    Field2 = """FIELD_2"":{""nRectSectAutoorUser"":1,""nCircSectAutoorUser"":1,""dXdirectionbc"":0,""dXdirectionwxi"":0,""nXdirectionn"":0,""dYdirectiondc"":0,""dYdirectionwyj"":0,""nYdirectionm"":0,""dds"":" & JN(IIf(t > 0, stDo, 0)) & _
        ",""nLongiRebarType"":" & IIf(t > 0, 1, 0) & ",""nLongiRebarNum"":" & IIf(t > 0, stNB, 0) & ",""strLongiRebarSize"":"""",""dLongiRebarArea"":" & JN(ab) & ",""bLongiRebarRatio"":false,""dLongiRebarRatio"":" & JN(IIf(t > 0, ab / (M_PI * stDo ^ 2 / 4), 0)) & _
        ",""nGeneralRebarType"":" & IIf(t > 0, 1, 0) & ",""strGeneralRebarSize"":"""",""dGeneralRebarArea"":" & JN(IIf(t > 0, M_PI * stDS ^ 2 / 4, 0)) & ",""dHoopsSpaceS1"":" & JN(sp) & ",""dClearHoopsSpaceS2"":" & JN(IIf(t > 0, sp - stDS, 0)) & _
        ",""nGeneralRebarNumX"":0,""nGeneralRebarNumY"":0,""dGeneralAsx"":0,""dGeneralAsy"":0,""bRectStrengthfyh"":false,""dRectStrengthfyh"":0,""bGeneralAsx"":false,""bGeneralAsy"":false,""bRectRatiopx"":false,""dRectRatiopx"":0," & _
        """bRectRatiopy"":false,""dRectRatiopy"":0,""bRectStressflx"":false,""dRectStressflx"":0,""bRectStressfly"":false,""dRectStressfly"":0,""bCircularStrengthfyh"":false,""dCircularStrengthfyh"":" & JN(IIf(t > 0, stFy, 0)) & _
        ",""bGeneralRebarArea"":false,""bCircularRatiops"":false,""dCircularRatiops"":" & JN(rh) & "}"
End Function

' fibers of db/FIBR (tools/kinematic/measure/fiber_section.py): 44 cover sectors, 8 x 44 core sectors, the bars
Private Function FiberList() As String
    Dim i As Long, j As Long, n As Long, r0 As Double, r1 As Double, h As Double, c As Double, rc As Double, rb As Double, a0 As Double, a1 As Double, am As Double, b() As String, py As String, pz As String
    rc = stDo / 2: rb = gD / 2 - stCV - stDS - stDB / 2: h = M_PI / 44
    ReDim b(1 To 9 * 44 + stNB)
    For i = 0 To 8
        If i = 0 Then r0 = rc: r1 = gD / 2 Else r0 = rc * (i - 1) / 8: r1 = rc * i / 8
        c = 2 / 3 * (r1 ^ 3 - r0 ^ 3) / (r1 ^ 2 - r0 ^ 2) * Sin(h) / h
        For j = 0 To 43
            a0 = 2 * M_PI * j / 44: a1 = 2 * M_PI * (j + 1) / 44: am = (a0 + a1) / 2
            If r0 > 0 Then
                py = JN(r0 * Cos(a0)) & "," & JN(r1 * Cos(a0)) & "," & JN(r1 * Cos(a1)) & "," & JN(r0 * Cos(a1))
                pz = JN(r0 * Sin(a0)) & "," & JN(r1 * Sin(a0)) & "," & JN(r1 * Sin(a1)) & "," & JN(r0 * Sin(a1))
            Else
                py = "0," & JN(r1 * Cos(a0)) & "," & JN(r1 * Cos(a1)): pz = "0," & JN(r1 * Sin(a0)) & "," & JN(r1 * Sin(a1))
            End If
            n = n + 1
            b(n) = FiberRec(n, "", (r1 ^ 2 - r0 ^ 2) * h, c * Cos(am), c * Sin(am), IIf(i = 0, 1, 2), py, pz)
        Next j
    Next i
    For i = 0 To stNB - 1
        a0 = 2 * M_PI * i / stNB + M_PI / 2: n = n + 1
        b(n) = FiberRec(n, "P" & JN(Round(stDB * 1000#, 3)), M_PI * stDB ^ 2 / 4, rb * Cos(a0), rb * Sin(a0), 0, "", "")
    Next i
    FiberList = Join(b, ",")
End Function

Private Function FiberRec(ByVal n As Long, ByVal bar As String, ByVal a As Double, ByVal y As Double, ByVal z As Double, ByVal m As Long, ByVal py As String, ByVal pz As String) As String
    FiberRec = "{""FIBR_BASE_KEY"":" & n & ",""REBAR_NAME"":""" & bar & """,""AREA"":" & JN(a) & ",""CENTER_Y"":" & JN(y) & ",""CENTER_Z"":" & JN(z) & ",""FIBER_MATL_ID"":" & m & _
               ",""AREA_CONSIDER_REBAR"":0,""OPT_IS_REBAR"":" & IIf(m = 0, "true", "false") & ",""POINT_Y"":[" & py & "],""POINT_Z"":[" & pz & "]}"
End Function

' one nonlinear static time history case per push: first half the head loads, second half the ground push
' (bodies: tools/kinematic/measure/one_case_th.json). HINGE_OPT EL 0: with 1 the links are linear without a message
Private Sub CaseTables()
    Dim nc As String, n As Long, k As Long, q As Variant
    nc = """NORM_CTRL"":{""DISP"":{""OPT_USE"":true,""VALUE"":0.0001},""FORCE"":{""OPT_USE"":true,""VALUE"":0.0001},""ENERGY"":{""OPT_USE"":false}},""STIFF_UPD_SCHEME"":1"
    TAdd "THGC-M1", "1", "{""GEO_NONL_TYPE"":0,""INIT_LOAD_TYPE"":0,""INCREMENT_STEP"":{""NSTEP"":1,""OUT_TYPE"":0,""STEP_INC"":1},""ITER_PARAM"":{""PERMIT_FAIL"":false,""MAX_ITER"":50," & nc & _
        ",""ITER_BEF_UPDATE"":5,""MAX_BISECT_LEVEL"":5,""SMART_BISECT"":false,""DIVERGENCE_THRESHOLD"":3,""LINE_SEARCH"":{""OPT_USE"":true,""LINE_SEARCH_OPT"":0,""START_ITER_NO"":3,""MAX_LINE_SEARCH_ITER"":4,""LINE_SEARCH_TOL"":0.5}}," & _
        """IGNORE_ELEM"":false,""SEQ_LOAD_TYPE"":1,""HINGE_OPT"":{""PSPRING_SUP"":0,""EL"":0}}"
    TAdd "THFC", "1", "{""NAME"":""HOLD"",""DESC"":"""",""iTYPE"":5,""GRAV"":9.806,""FUNCTYPE"":1,""iMETHOD"":0,""SCALE"":1,""aFUNCDATA"":[{""TIME"":0,""VALUE"":0},{""TIME"":0.5,""VALUE"":1},{""TIME"":1,""VALUE"":1}]}"
    TAdd "THFC", "2", "{""NAME"":""LATE"",""DESC"":"""",""iTYPE"":5,""GRAV"":9.806,""FUNCTYPE"":1,""iMETHOD"":0,""SCALE"":1,""aFUNCDATA"":[{""TIME"":0,""VALUE"":0},{""TIME"":0.5,""VALUE"":0},{""TIME"":1,""VALUE"":1}]}"
    For Each q In Array(Array(TH_X, LC_X, pushX), Array(TH_Y, LC_Y, pushY))
        If q(2) Then
            n = n + 1
            TAdd "THIS-M1", CStr(n), "{""NAME"":""" & q(0) & """,""DESC"":"""",""OUTPUT_STEP"":1,""ANAL_CASE"":{""ANAL_TYPE"":1,""ANAL_METHOD"":2},""GEOM_NL_TYPE"":0,""NONL_CTRL_PARAM"":{""PERFORM_ITER"":true,""ITER_CTRL"":{""PERMIT_FAIL"":false,""MAX_ITER"":50," & nc & _
                ",""MAX_BISECT_LEVEL"":5,""SMART_BISECT"":false,""DIVERGENCE_THRESHOLD"":3,""LINE_SEARCH"":{""OPT_USE"":true,""LINE_SEARCH_OPT"":0}}},""INC_CTRL"":{""INC_METHOD"":0,""SF"":1},""INIT_METHOD"":""INIT"",""USE_INIT_LOAD"":false,""INC_STEP"":" & 2 * nStep & "}"
            k = k + 1: TAdd "THSL", CStr(k), "{""THIS_LCNAME"":""" & q(0) & """,""SLOAD"":""" & LC_DL & """,""THIS_FUNCNAME"":""HOLD"",""ATIME"":0,""SCALE"":1}"
            k = k + 1: TAdd "THSL", CStr(k), "{""THIS_LCNAME"":""" & q(0) & """,""SLOAD"":""" & q(1) & """,""THIS_FUNCNAME"":""LATE"",""ATIME"":0,""SCALE"":1}"
        End If
    Next q
End Sub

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
    Dim f0 As String, pCap() As Long, capS As Object, fz As Object, mX As Object, mY As Object, undr As Object
    PileLayout
    PmNote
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
    Set capS = CreateObject("Scripting.Dictionary"): Set fz = CreateObject("Scripting.Dictionary")
    Set mX = CreateObject("Scripting.Dictionary"): Set mY = CreateObject("Scripting.Dictionary")
    If capPlates Then
        ' the footing plates; nothing above the cap is copied (owner 2026-12-18)
        Set capN = CreateObject("Scripting.Dictionary")
        ' the cap has its weight (cases of step 1), the piles none
        TAdd "MATL", "2", "{""TYPE"":""CONC"",""NAME"":""BASLIK"",""HE_SPEC"":0,""HE_COND"":0,""bMASS_DENS"":false,""DAMP_RAT"":0.05," & _
                    """PARAM"":[{""P_TYPE"":2,""ELAST"":" & JN(gE) & ",""POISN"":0.2,""THERMAL"":1e-05,""DEN"":" & JN(cpW) & "}]}"
        TAdd "THIK", "1", "{""NAME"":""CAP"",""TYPE"":""VALUE"",""bINOUT"":false,""T_IN"":" & JN(capT) & ",""T_OUT"":0,""O_VALUE"":0}"
        For i = 0 To UBound(sCapE)
            e = sCapE(i)
            If Not sEl.Exists(e) Then Err.Raise vbObjectError + 54, , "Cap plate " & e & " is not in db/ELEM."
            el = sEl(e): nd = el(1)
            TAdd "ELEM", CStr(e), "{""TYPE"":""PLATE"",""MATL"":2,""SECT"":1,""NODE"":[" & Join(nd, ",") & "],""ANGLE"":0,""STYPE"":" & JN(el(3)) & "}"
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
        ' real dead loads on the cap (owner 2026-12-20): FZ, MX, MY; a column keeps its load node with the rigid link to the cap nodes under it
        Set undr = CreateObject("Scripting.Dictionary")
        For Each kk In cpF.Keys
            k = CLng(Mid$(kk, 3))
            If Left$(kk, 1) = "C" Then ColumnNode k, capN, capS, undr
        Next kk
        For Each kk In cpF.Keys
            k = CLng(Mid$(kk, 3))
            If Not capN.Exists(k) And Not capS.Exists(k) Then Err.Raise vbObjectError + 59, , UnitText(curU) & ": the dead load of step 1 at node " & k & " has no cap node in the model: run step 1 again."
            fz(k) = fz(k) + cpF(kk)(0): mX(k) = mX(k) + cpF(kk)(1): mY(k) = mY(k) + cpF(kk)(2)
        Next kk
        For Each kk In cpP.Keys
            TAdd "PRES", CStr(kk), "{""ITEMS"":[{""ID"":1,""LCNAME"":""" & LC_DL & """,""GROUP_NAME"":"""",""CMD"":""PRES"",""ELEM_TYPE"":""PLATE"",""FACE_EDGE_TYPE"":""FACE"",""DIRECTION"":""LZ"",""FORCES"":[" & JN(cpP(kk)) & ",0,0,0,0]}]}"
        Next kk
        If cpW <> 0 Then TAdd "BODF", "1", "{""LCNAME"":""" & LC_DL & """,""GROUP_NAME"":"""",""FV"":[0,0,-1]}"
    Else
        For p = 1 To nP: xc = xc + pX(p) / nP: yc = yc + pY(p) / nP: Next p
        TAdd "NODE", "1", "{""X"":" & JN(xc) & ",""Y"":" & JN(yc) & ",""Z"":" & JN(sNZ(sNid(pHead(1)))) & "}"
        For p = 1 To nP
            capS(1) = capS(1) & IIf(capS(1) = "", "", ",") & pHead(p)
            fz(1) = fz(1) + dlP(p)
            mX(1) = mX(1) + dlP(p) * (pY(p) - yc): mY(1) = mY(1) - dlP(p) * (pX(p) - xc)
        Next p
    End If
    For Each kk In capS.Keys
        TAdd "RIGD", CStr(kk), "{""ITEMS"":[{""ID"":1,""GROUP_NAME"":""KIN"",""DOF"":111111,""S_NODE"":[" & capS(kk) & "]}]}"
    Next kk
    TAdd "BNGR", "1", "{""NAME"":""KIN"",""AUTOTYPE"":0}"
    TAdd "SECF", "1", "{""ITEMS"":[{""ID"":1,""GROUP_NAME"":""KIN"",""AREA_SF"":1,""ASY_SF"":1,""ASZ_SF"":1,""IXX_SF"":1,""IYY_SF"":" & JN(gEI) & _
                    ",""IZZ_SF"":" & JN(gEI) & ",""WGT_SF"":1,""W_SF"":1,""IPART"":1,""bDiffIJ"":false}]}"
    Set funcs = CreateObject("Scripting.Dictionary")
    ReDim gnMeta(1 To nPN)
    ek = 0
    For p = 1 To nP
        For i = 1 To nL
            If sL(i - 1) >= 0 Then s = sL(i - 1)
            el = sEl(pElem(p, s)): nd = el(1)
            nd(0) = CStr(eNode(p, i - IIf(eUp(p, i), 0, 1))): nd(1) = CStr(eNode(p, i - IIf(eUp(p, i), 1, 0)))
            TAdd "ELEM", CStr(eElem(p, i)), "{""TYPE"":""BEAM"",""MATL"":1,""SECT"":1,""NODE"":[" & Join(nd, ",") & "],""ANGLE"":" & JN(IIf(pierRoute, 0, el(2))) & ",""STYPE"":" & JN(el(3)) & "}"
            If sL(i) < 0 Then TAdd "NODE", CStr(eNode(p, i)), "{""X"":" & JN(pX(p)) & ",""Y"":" & JN(pY(p)) & ",""Z"":" & JN(Round(sNZ(sNid(pHead(p))) - zL(i), 6)) & "}"
        Next i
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
            links = Array(Array(k, gAX, 1#), Array(gPX, k, PmOf(p, 1)), Array(k, gAY, 1#), Array(gPY, k, PmOf(p, 2)))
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
            gnMeta((p - 1) * (ns + 1) + s + 1) = Array(p, s, c, PmOf(p, 1), PmOf(p, 2), ux, uy, kz)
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
    ' cap plates to pile heads (owner 2026-12-29, as MIDAS_TEMEL): one stiff elastic link per pile from the plate node above it, also under a column: that
    ' node stays on the rigid link of the load node, and an elastic link is no second rigid link. Not the type RIGID (about 9E15 N/m): with it the time
    ' history cases found a singular column node and did not converge (measured 2026-12-29). Last, so the spring links keep their numbers
    nHeadLk = 0
    If capPlates Then
        For p = 1 To nP
            If pCap(p) <> pHead(p) Then
                ek = ek + 1: nHeadLk = nHeadLk + 1
                TAdd "ELNK", CStr(ek), "{""NODE"":[" & pCap(p) & "," & pHead(p) & "],""ANGLE"":0,""LINK"":""GEN"",""R_S"":[false,false,false,false,false,false],""SDR"":[" & HEAD_K & "],""bSHEAR"":true,""DR"":[0.5,0.5],""BNGR_NAME"":""KIN""}"
            End If
        Next p
    End If
    ' material nonlinear only (MATL: no P-delta, measured 2026-12-19). The static cases are only the loads of the time history cases; without NLCT Civil NX shows warning 4024
    TAdd "NLCT", "1", "{""NONLINEAR_TYPE"":""MATL"",""ITERATION_METHOD"":""NEWTON"",""NUMBER_STEPS"":" & nStep & ",""MAX_ITERATIONS"":50," & _
                    """OPT_ENERGY_NORM"":false,""OPT_DISPLACEMENT_NORM"":true,""DISPLACEMENT_NORM"":0.001,""OPT_FORCE_NORM"":false}"
    TAdd "STLD", "1", "{""NAME"":""" & LC_DL & """,""TYPE"":""USER"",""DESC"":" & QS(Replace(dlCases, ",", "+") & IIf(capPlates, " on the cap", " at the pile heads")) & "}"
    If pushX Then TAdd "STLD", "2", "{""NAME"":""" & LC_X & """,""TYPE"":""USER"",""DESC"":" & QS("Free-field profile X (" & prLabel & ")") & "}"
    If pushY Then TAdd "STLD", "3", "{""NAME"":""" & LC_Y & """,""TYPE"":""USER"",""DESC"":" & QS("Free-field profile Y (" & prLabel & ")") & "}"
    For Each kk In fz.Keys
        TAdd "CNLD", CStr(kk), "{""ITEMS"":[{""ID"":1,""LCNAME"":""" & LC_DL & """,""GROUP_NAME"":"""",""FX"":0,""FY"":0,""FZ"":" & JN(fz(kk)) & _
            ",""MX"":" & JN(Round(mX(kk), 6)) & ",""MY"":" & JN(Round(mY(kk), 6)) & ",""MZ"":0}]}"
    Next kk
    HingeTables
    CaseTables
End Sub

' load node of a pier column as in the inertial model: its place in the frame of the pier, its rigid link to the cap nodes under it (undr: cap nodes already taken)
Private Sub ColumnNode(ByVal b As Long, capN As Object, capS As Object, undr As Object)
    Dim it As Variant, q As Variant, f As Double, e As Variant, n As Variant, k As Long, m As Long, cx As Double, cy As Double, x As Double, y As Double
    CheckNo b
    If Not sNid.Exists(b) Then Err.Raise vbObjectError + 59, , UnitText(curU) & ": column load node " & b & " is not in db/NODE."
    k = sNid(b): x = oX(k): y = oY(k)
    If pierRoute Then
        For Each e In sKazikE
            For Each n In sEl(e)(1)
                If Val(n) <> 0 Then cx = cx + oX(sNid(CLng(Val(n)))): cy = cy + oY(sNid(CLng(Val(n)))): m = m + 1
            Next n
        Next e
        cx = cx / m: cy = cy / m: f = unitAng * Atn(1) / 45#
        x = Round((oX(k) - cx) * Cos(f) + (oY(k) - cy) * Sin(f), 5): y = Round(-(oX(k) - cx) * Sin(f) + (oY(k) - cy) * Cos(f), 5)
    End If
    TAdd "NODE", CStr(b), "{""X"":" & JN(x) & ",""Y"":" & JN(y) & ",""Z"":" & JN(sNZ(k)) & "}"
    If Not sRigd("RIGD").Exists(CStr(b)) Then Err.Raise vbObjectError + 59, , UnitText(curU) & ": column load node " & b & " has no rigid link in the snapshot: run step 1 again."
    For Each it In sRigd("RIGD")(CStr(b))("ITEMS")
        If Not IsEmpty(it("S_NODE")) Then
            For Each q In it("S_NODE")
                If capN.Exists(CLng(q)) Then
                    If Not undr.Exists(CLng(q)) Then capS(b) = capS(b) & IIf(capS(b) = "", "", ",") & CLng(q): undr(CLng(q)) = b
                End If
            Next q
        End If
    Next it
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
              ", laws " & tbl("MLFC").Count & ", segment " & JN(segL) & " m, dead loads " & JN(Round(-LoadSum(), 1)) & " kN" & vbCrLf & warnText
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
            If t = "IEHP" Then FixFiberKeys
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

' read back: record counts per table, and that every pile head still hangs on its stiff elastic link
Private Function ReadBackCounts() As String
    Dim t As Variant, resp As String, n As Long, bad As String
    For Each t In Split("NODE,ELEM,CONS,RIGD,MLFC,ELNK,STLD,CNLD,PRES,BODF,SDSP,NLCT,IEHG", ",")
        If tbl.Exists(t) Then
            If Not Api("GET", "db/" & t, "", resp) Then
                bad = bad & t & " (no answer) "
            Else
                resp = Compact(resp)
                n = RecordCount(resp)
                If n <> tbl(t).Count Then bad = bad & t & " " & n & "/" & tbl(t).Count & " "
                If t = "ELNK" Then
                    n = (Len(resp) - Len(Replace(resp, """LINK"":""GEN""", ""))) \ Len("""LINK"":""GEN""")
                    If n <> nHeadLk Then bad = bad & "links of the pile heads " & n & "/" & nHeadLk & " "
                End If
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

' ============================================================================
'  results of the kinematic model: displacements of every step from the result file, forces worked out from them
' ============================================================================
' reads and checks one push; resW / resR / resF get their values only when every check has passed
Private Function EvalCase(ByVal dirn As String, ByVal base As String, ByVal t0 As Date, ByVal live As Boolean) As String
    Dim th As String, fn As String, dd As Long, p As Long, q As Long, i As Long, j As Long, st As Long, ns As Long, c As Long, L As Double, lay As Long
    Dim f(0 To 2) As Double, m(0 To 2) As Double, FJ(0 To 5) As Double, mUp(0 To 2) As Double, sp(0 To 2) As Double, kt(0 To 2) As Double, sm(0 To 2) As Double
    Dim ul(0 To 11) As Double, S(0 To 5, 0 To 5) As Double, SC(0 To 5, 0 To 5) As Double, kh(0 To 11, 0 To 11) As Double, kEl() As Double, x As Double, y As Double, z As Double
    Dim gF As Double, gM As Double, gFa As Double, gMa As Double, gT As String, totA As Double, totP As Double, totV As Double, totL As Double, ov As Boolean, ovN As Long, ovStep As Long, ovT As String, stable As Boolean, badT As String
    Dim thS(0 To 1) As Double, rc As Double, ro As Double, rcM As Double, roM As Double, rBad As Double, rBadT As String, mH As Double, mHa As Double, mHt As String, mm As Double, r As Double, rHi As Double, rT As String, rStep As Double
    Dim hf() As Double, v0 As Variant, v1 As Variant, inc(0 To 2) As Double, incL(0 To 2) As Double, incM(0 To 2) As Double, incS(0 To 2) As Long, wm As Double, w As Double, yld As Object, noH As Object, k As Long, tb As Long
    Dim cx As Double, cy As Double, sN As Double, lf As Double
    dd = IIf(dirn = "X", 1, 2)
    th = IIf(dirn = "X", TH_X, TH_Y)
    stage = "EvalCase " & dirn
    ns = 2 * nStep
    fn = base & "_Nonlinear Time History_" & th
    LogCheck fn & ".log", t0, live
    ReadKrnl fn & ".krnl", dd, t0, live
    If live Then HeadCheck th
    stage = "EvalCase " & dirn
    ' elastic pieces: the same stiffness in every pile
    ReDim kEl(1 To nL, 0 To 11, 0 To 11)
    For q = 1 To nL
        If hL(q) = 0 Then
            BeamK zL(q) - zL(q - 1), kh
            For i = 0 To 11: For j = 0 To 11: kEl(q, i, j) = kh(i, j): Next j: Next i
        End If
    Next q
    For p = 1 To nP: cx = cx + pX(p) / nP: cy = cy + pY(p) / nP: Next p
    ReDim hf(1 To nP, 1 To ns, 0 To 5)
    Set yld = CreateObject("Scripting.Dictionary"): Set noH = CreateObject("Scripting.Dictionary")
    For st = 1 To ns
        gF = 0: gM = 0: stable = True: ovN = 0: mH = 0: rcM = 0: roM = 0: rStep = 0
        Erase SC: Erase sm
        For p = 1 To nP
            Erase S: Erase f: Erase m
            For q = nL To 1 Step -1
                If sL(q) >= 0 Then
                    NodeSprings p, q, st, dd, sp, kt
                    For i = 0 To 2: f(i) = f(i) + sp(i): sm(i) = sm(i) + sp(i): Next i
                    S(0, 0) = S(0, 0) + kt(2): S(1, 1) = S(1, 1) + kt(1): S(2, 2) = S(2, 2) + kt(0)
                End If
                L = zL(q) - zL(q - 1)
                ' force of the part below on the lower end, in the axes of the pile (x down, y = Y, z = X)
                FJ(0) = -f(2): FJ(1) = f(1): FJ(2) = f(0): FJ(3) = -m(2): FJ(4) = m(1): FJ(5) = m(0)
                m(0) = m(0) + L * f(1): m(1) = m(1) - L * f(0)
                mUp(0) = -m(2): mUp(1) = m(1): mUp(2) = m(0)
                lay = IIf(hL(q) > 0, hL(q), nSec)
                tb = SecTab(lay, -FJ(0))
                mm = Sqr(mUp(1) ^ 2 + mUp(2) ^ 2): x = Sqr(FJ(4) ^ 2 + FJ(5) ^ 2)
                If hL(q) > 0 Then
                    If x > mm Then mm = x
                    ov = HingeK(tb, L, FJ, kh, thS)
                    rc = Sqr((kU(3, st, q, p) - kU(3, st, q - 1, p)) ^ 2 + (kU(4, st, q, p) - kU(4, st, q - 1, p)) ^ 2)
                    ro = Sqr(thS(0) ^ 2 + thS(1) ^ 2)
                    If rc > rcM Then rcM = rc
                    If ro > roM Then roM = ro
                    If rc > 0.0005 And Not ov And ovStep = 0 Then
                        If Abs(rc - ro) / rc > rBad Then
                            rBad = Abs(rc - ro) / rc
                            rBadT = "pile " & pHead(p) & ", " & JN(zL(q - 1)) & " m, step " & st & ": Civil NX " & Format$(rc * 1000#, "0.00") & " mrad, own section " & Format$(ro * 1000#, "0.00") & " mrad"
                        End If
                    End If
                    If mm > mH Then mH = mm
                    If mm > mHa Then mHa = mm: mHt = "pile " & pHead(p) & ", " & JN(zL(q - 1)) & " m, step " & st
                    If mm > tbY(tb) Then yld(p & "|" & q) = 1
                    If ov Then
                        ovN = ovN + 1
                        If ovT = "" Then ovT = "pile " & pHead(p) & " at " & JN(zL(q - 1)) & "-" & JN(zL(q)) & " m, step " & st
                    End If
                Else
                    ' check: force on the lower end from the Civil NX displacements against the springs below it
                    LocalU p, q, st, ul
                    For i = 0 To 5
                        z = 0
                        For j = 0 To 11: z = z + kEl(q, 6 + i, j) * ul(j): Next j
                        z = Abs(z - FJ(i))
                        If i < 3 Then
                            If z > gF Then
                                gF = z
                                If z > gFa Then gT = "pile " & pHead(p) & ", " & JN(zL(q)) & " m, step " & st
                            End If
                        ElseIf z > gM Then
                            gM = z
                        End If
                    Next i
                    y = zL(q - 1)
                    If x > mm Then mm = x: y = zL(q)
                    r = mm / tbY(tb)
                    If r > rStep Then rStep = r
                    If r > 1 Then noH(p) = 1
                    If r > rHi Then rHi = r: rT = "pile " & pHead(p) & ", " & JN(y) & " m, step " & st & ": moment " & Format$(mm, "0") & " kNm, first yield " & Format$(tbY(tb), "0") & " kNm (axial " & Format$(-FJ(0), "0") & " kN)"
                    For i = 0 To 11: For j = 0 To 11: kh(i, j) = kEl(q, i, j): Next j: Next i
                End If
                If stable And ovStep = 0 Then stable = Condense(S, kh)
            Next q
            HeadForces p, f, m, hf, st
            NodeSprings p, 0, st, dd, sp, kt
            For i = 0 To 2: sm(i) = sm(i) + sp(i): Next i
            S(0, 0) = S(0, 0) + kt(2): S(1, 1) = S(1, 1) + kt(1): S(2, 2) = S(2, 2) + kt(0)
            If stable And ovStep = 0 Then AddToCap S, 0, pY(p) - cy, pX(p) - cx, SC
        Next p
        If ovN > 0 And ovStep = 0 Then ovStep = st
        If ovStep = 0 And stable Then
            If nP = 1 Then SC(3, 3) = SC(3, 3) + 1          ' nothing holds one pile against turning about its own axis
            stable = Chol(SC)
        End If
        If ovStep = 0 And Not stable And badT = "" Then badT = CStr(st)
        If gF > gFa Then gFa = gF
        If gM > gMa Then gMa = gM
        lf = IIf(st < nStep, st / nStep, 1)
        x = Abs(sm(2) + LoadSum() * lf): If x > totV Then totV = x
        x = Sqr(sm(0) ^ 2 + sm(1) ^ 2): If x > totL Then totL = x
        kLog.Add dirn & ";" & st & ";" & JN(Round(gF, 4)) & ";" & JN(Round(gM, 4)) & ";" & JN(Round(sm(0), 4)) & ";" & JN(Round(sm(1), 4)) & ";" & JN(Round(sm(2) + LoadSum() * lf, 4)) & ";" & _
                 IIf(ovStep > 0, "-", IIf(stable, "1", "0")) & ";" & ovN & ";" & JN(Round(mH, 3)) & ";" & JN(Round(rcM * 1000#, 5)) & ";" & JN(Round(roM * 1000#, 5)) & ";" & JN(Round(rStep, 5))
    Next st
    If gFa > CHK_TOL Then Err.Raise vbObjectError + 44, , UnitText(curU) & ", push " & dirn & ": a pile force worked out from the displacements is " & Format$(gFa, "0.0") & " kN off the springs below it (" & gT & "). The analysis did not converge or links were left out; nothing was written for this pier."
    If totV > 0.005 * Abs(LoadSum()) + 1 Then Err.Raise vbObjectError + 44, , UnitText(curU) & ", push " & dirn & ": the vertical springs are up to " & Format$(totV, "0.0") & " kN off the dead loads (" & Format$(-LoadSum(), "0.0") & " kN): not in balance, nothing was written for this pier."
    ' results of the last step; the increment is last step - end of the head loads
    Dim rw As Object, rr As Object, rf As Object
    Set rw = CreateObject("Scripting.Dictionary"): Set rr = CreateObject("Scripting.Dictionary"): Set rf = CreateObject("Scripting.Dictionary")
    For p = 1 To nP
        For q = 0 To nL
            If sL(q) >= 0 Then
                w = kU(dd - 1, ns, q, p): k = eNode(p, q): c = ndC(q)
                y = LawAt(pyY, pyP, c, pyNp(c), w) * PmOf(p, dd) * segL
                totA = totA + LawAt(pyY, pyP, c, pyNp(c), ndG(q, dd) - w) * segL: totP = totP - y
                rw(dirn & "|" & k) = w: rr(dirn & "|" & k) = -y
                If Abs(w) > Abs(wm) Then wm = w
            End If
        Next q
        v0 = HeadRow(hf, p, nStep): v1 = HeadRow(hf, p, ns)
        rf(dirn & "|" & p) = Array(v1(0) - v0(0), v1(1) - v0(1), v1(2) - v0(2), v1(3) - v0(3), v1(4) - v0(4), v1(5) - v0(5), v0(0), IIf(eUp(p, 1), "J[", "I[") & pHead(p) & "]", v0(1), v0(2), v0(4), v0(5))
        sN = sN + v1(0) - v0(0)
    Next p
    If totL > 0.005 * totA + CHK_TOL Then Err.Raise vbObjectError + 44, , UnitText(curU) & ", push " & dirn & ": the lateral springs of the group sum to " & Format$(totL, "0.0") & " kN, not 0: not in balance, nothing was written for this pier."
    If badT <> "" Then Err.Raise vbObjectError + 45, , UnitText(curU) & ", push " & dirn & ": the state at step " & badT & " of " & ns & " is not stable (the piles could jump to another position): nothing was written for this pier."
    For Each v0 In rw.Keys: resW(v0) = rw(v0): resR(v0) = rr(v0): Next v0
    For Each v0 In rf.Keys: resF(v0) = rf(v0): Next v0
    resW("max" & dirn) = JN(Round(wm * 1000#, 2)): resR("sum" & dirn) = Format$(totA, "0.0") & " / " & Format$(totP, "0.0")
    If ovStep > 0 Then Warn UnitText(curU) & ", push " & dirn & ": a hinge passed its largest moment (" & ovT & "). The stability check is not valid from step " & ovStep & " on and was not done there."
    If rHi > 1 Then Warn UnitText(curU) & ", push " & dirn & ": " & noH.Count & " piles have a moment over the first yield where there is no hinge; the highest: " & rT & "."
    If rBad > 0.1 Then Warn UnitText(curU) & ", push " & dirn & ": the hinge rotation differs from the own section calculation by " & Format$(rBad * 100, "0") & " % (" & rBadT & ")."
    ' larger increments between the steps (only said; the result stays the last step)
    For st = nStep + 1 To ns
        Erase inc
        For p = 1 To nP
            v0 = HeadRow(hf, p, nStep): v1 = HeadRow(hf, p, st)
            x = Abs(v1(0) - v0(0)): If x > inc(0) Then inc(0) = x
            x = Sqr((v1(1) - v0(1)) ^ 2 + (v1(2) - v0(2)) ^ 2): If x > inc(1) Then inc(1) = x
            x = Sqr((v1(4) - v0(4)) ^ 2 + (v1(5) - v0(5)) ^ 2): If x > inc(2) Then inc(2) = x
        Next p
        For i = 0 To 2
            If inc(i) > incM(i) Then incM(i) = inc(i): incS(i) = st
            If st = ns Then incL(i) = inc(i)
        Next i
    Next st
    For i = 0 To 2
        If incM(i) > 1.01 * incL(i) + 1 Then Warn UnitText(curU) & ", push " & dirn & ": the largest pile-head " & Array("axial", "shear", "moment")(i) & " increment is " & Format$(incM(i), "0") & IIf(i = 2, " kNm", " kN") & " at step " & incS(i) & ", " & Format$(incL(i), "0") & " at the last step (the last step is used)."
    Next i
    EvalCase = dirn & ": " & ns & " steps, springs against pile forces within " & Format$(gFa, "0.00") & " kN, " & IIf(ovStep > 0, "stable to step " & ovStep - 1, "stable at every step") & "; largest pile displacement " & Format$(wm * 1000#, "0.00") & " mm; active / passive " & resR("sum" & dirn) & " kN" & vbCrLf & _
               "     head increments: axial " & Format$(incL(0), "0.0") & " kN (sum " & Format$(sN, "0.0") & ", near 0 expected), shear " & Format$(incL(1), "0.0") & " kN, moment " & Format$(incL(2), "0.0") & " kNm" & vbCrLf & _
               "     largest moment in a hinge " & Format$(mHa, "0") & " kNm (" & mHt & "); over first yield: " & IIf(yld.Count = 0, "no hinge", YieldText(yld)) & "; where there is no hinge up to " & Format$(rHi * 100, "0") & " % of first yield"
End Function

' places of the yielded hinges: depth range and pile count
Private Function YieldText(yld As Object) As String
    Dim q As Long, p As Long, n As Long
    For q = 1 To nL
        n = 0
        For p = 1 To nP
            If yld.Exists(p & "|" & q) Then n = n + 1
        Next p
        If n > 0 Then YieldText = YieldText & IIf(YieldText = "", "", ", ") & JN(zL(q - 1)) & "-" & JN(zL(q)) & " m in " & n & " piles"
    Next q
End Function

Private Function HeadRow(hf() As Double, ByVal p As Long, ByVal st As Long) As Variant
    HeadRow = Array(hf(p, st, 0), hf(p, st, 1), hf(p, st, 2), hf(p, st, 3), hf(p, st, 4), hf(p, st, 5))
End Function

' beam force of the head element at the head in MIDAS signs and element axes, from the springs below it (f, m about the head).
' Rule measured 2026-12-20 on 2,880 rows: value = s (Fx, Fy, Fz, Mx, -My, Mz) of the force on the end, s = -1 at I, +1 at J
Private Sub HeadForces(ByVal p As Long, f() As Double, m() As Double, hf() As Double, ByVal st As Long)
    Dim u As Double, s As Double, b As Double, cb As Double, sb As Double, fy As Double, fz As Double, my As Double, mz As Double
    ' force of the cap on the head = -(f, m); pile down: x = -Z, y = Y, z = X; pile up: x = Z, y = -Y, z = X
    If eUp(p, 1) Then
        u = -1: s = 1
    Else
        u = 1: s = -1
    End If
    If Not pierRoute Then b = sEl(pElem(p, 0))(2) * M_PI / 180#
    cb = Cos(b): sb = Sin(b)
    fy = -cb * u * f(1) - sb * f(0): fz = sb * u * f(1) - cb * f(0)
    my = -cb * u * m(1) - sb * m(0): mz = sb * u * m(1) - cb * m(0)
    hf(p, st, 0) = s * u * f(2): hf(p, st, 1) = s * fy: hf(p, st, 2) = s * fz
    hf(p, st, 3) = s * u * m(2): hf(p, st, 4) = -s * my: hf(p, st, 5) = s * mz
End Sub

' front factor of the kinematic run: at most 0.90 (owner 2026-12-20: near 1 the softening curves can give an unstable state)
Private Function PmUse(ByVal f As Double) As Double
    PmUse = IIf(f > PM_MAX, PM_MAX, f)
End Function

Private Function PmOf(ByVal p As Long, ByVal dd As Long) As Double
    If dd = 1 Then PmOf = PmUse(pmX(Min4(pRX(p)))) Else PmOf = PmUse(pmY(Min4(pRY(p))))
End Function

Private Sub PmNote()
    Dim r As Long, t As String, a As Boolean, b As Boolean
    For r = 1 To 4
        a = (r <= UBound(rowX) + 1 And pmX(r) > PM_MAX): b = (r <= UBound(rowY) + 1 And pmY(r) > PM_MAX)
        If a Then t = t & IIf(t = "", "", ", ") & "X row " & r & " " & Format$(pmX(r), "0.000")
        If b Then t = t & IIf(t = "", "", ", ") & "Y row " & r & " " & Format$(pmY(r), "0.000")
    Next r
    If t <> "" Then Warn "Front soil factor: " & t & " on the sheet; 0.90 is used on the passive p-y springs of the kinematic run (near 1 the softening curves can give an unstable state). Step 3 with the typed y_EQ keeps the sheet value."
End Sub

' ground movement factor of a step: 0 in the first half, then up to 1
Private Function PushF(ByVal st As Long) As Double
    If st > nStep Then PushF = (st - nStep) / nStep
End Function

' spring forces on a pile node (global X, Y, Z) and their tangents at the displacements of a step
Private Sub NodeSprings(ByVal p As Long, ByVal q As Long, ByVal st As Long, ByVal dd As Long, sp() As Double, kt() As Double)
    Dim a As Long, c As Long, w As Double, g As Double, pm As Double, L As Long
    c = ndC(q)
    For a = 0 To 1
        w = kU(a, st, q, p): g = 0: pm = PmOf(p, a + 1)
        If a + 1 = dd Then g = ndG(q, dd) * PushF(st)
        sp(a) = (LawAt(pyY, pyP, c, pyNp(c), g - w) - pm * LawAt(pyY, pyP, c, pyNp(c), w)) * segL
        kt(a) = 0
        If g = 0 And w = 0 Then
            kt(a) = LawSlope(pyY, pyP, c, pyNp(c), 0) * IIf(pm < 1, pm, 1) * segL      ' at rest one of the two links takes any movement
        Else
            If g - w > 0 Then kt(a) = LawSlope(pyY, pyP, c, pyNp(c), g - w) * segL
            If w > 0 Then kt(a) = kt(a) + pm * LawSlope(pyY, pyP, c, pyNp(c), w) * segL
        End If
    Next a
    w = -kU(2, st, q, p): sp(2) = 0: kt(2) = 0
    If tzN > 0 Then
        L = ndT(q)
        sp(2) = LawAt(tzZ, tzT, L, tzNp(L), Abs(w)) * segL * Sgn(w): kt(2) = LawSlope(tzZ, tzT, L, tzNp(L), Abs(w)) * segL
    End If
    If q = nL And w > 0 Then
        sp(2) = sp(2) + LawAt(qzZ, qzQ, 1, qzNp, w): kt(2) = kt(2) + LawSlope(qzZ, qzQ, 1, qzNp, w)
    End If
End Sub

' slope of curve row c at q >= 0 (as LawAt); 0 past the last point
Private Function LawSlope(ys() As Double, ps() As Double, ByVal c As Long, ByVal np As Long, ByVal q As Double) As Double
    Dim i As Long, y0 As Double, p0 As Double
    For i = 1 To np
        If ys(c, i) > 0 Then
            If q < ys(c, i) Then LawSlope = (ps(c, i) - p0) / (ys(c, i) - y0): Exit Function
            y0 = ys(c, i): p0 = ps(c, i)
        End If
    Next i
End Function

' displacements of piece q of a pile in the pile axes: upper end 0-5, lower end 6-11
Private Sub LocalU(ByVal p As Long, ByVal q As Long, ByVal st As Long, ul() As Double)
    Dim e As Long, k As Long
    For e = 0 To 1
        k = q - 1 + e
        ul(6 * e) = -kU(2, st, k, p): ul(6 * e + 1) = kU(1, st, k, p): ul(6 * e + 2) = kU(0, st, k, p)
        ul(6 * e + 3) = -kU(5, st, k, p): ul(6 * e + 4) = kU(4, st, k, p): ul(6 * e + 5) = kU(3, st, k, p)
    Next e
End Sub

' elastic pile piece with shear deformation (E of the sheet, EI factor both ways)
Private Sub BeamK(ByVal L As Double, k() As Double)
    Dim g As Double, a As Double, ei As Double, gj As Double, sh As Double, ph As Double, c As Double, q As Long, s As Double, v As Long, r As Long, i As Long, j As Long
    For i = 0 To 11: For j = 0 To 11: k(i, j) = 0: Next j: Next i
    g = gE / 2.4: a = M_PI * gD ^ 2 / 4: ei = gEI * gE * M_PI * gD ^ 4 / 64: gj = g * M_PI * gD ^ 4 / 32: sh = g * 0.9 * a
    ph = 12 * ei / (sh * L * L): c = ei / (1 + ph) / L ^ 3
    k(0, 0) = gE * a / L: k(6, 6) = k(0, 0): k(0, 6) = -k(0, 0): k(6, 0) = -k(0, 0)
    k(3, 3) = gj / L: k(9, 9) = k(3, 3): k(3, 9) = -k(3, 3): k(9, 3) = -k(3, 3)
    For q = 0 To 1
        v = 1 + q: r = 5 - q: s = 1 - 2 * q
        k(v, v) = 12 * c: k(v + 6, v + 6) = 12 * c: k(v, v + 6) = -12 * c: k(v + 6, v) = -12 * c
        k(v, r) = 6 * L * s * c: k(r, v) = k(v, r): k(v, r + 6) = k(v, r): k(r + 6, v) = k(v, r)
        k(v + 6, r) = -k(v, r): k(r, v + 6) = -k(v, r): k(v + 6, r + 6) = -k(v, r): k(r + 6, v + 6) = -k(v, r)
        k(r, r) = (4 + ph) * L * L * c: k(r + 6, r + 6) = k(r, r): k(r, r + 6) = (2 - ph) * L * L * c: k(r + 6, r) = k(r, r + 6)
    Next q
End Sub

' hinge piece: stiffness from the section flexibility at 5 points (Gauss-Lobatto, as SECTION_NUM 5) at the force FJ of its lower
' end; th = rotation over the piece by the own section; True = a section is past its largest moment (table tb)
Private Function HingeK(ByVal tb As Long, ByVal L As Double, FJ() As Double, k() As Double, th() As Double) As Boolean
    Dim ip As Long, x As Double, wt As Double, d As Double, s4 As Double, s5 As Double, m As Double, i As Long, j As Long, j1 As Long, r As Double, ea As Double, es As Double, ei As Double, kp As Double, de As Double
    Dim c0 As Double, c1 As Double, c2 As Double, sec As Double, c As Double, s As Double, g As Double, ga As Double, f(0 To 5, 0 To 5) As Double, b(0 To 5, 0 To 5) As Double, gg(0 To 5, 0 To 5) As Double, h(0 To 5, 0 To 5) As Double
    Dim n As Long, inv(0 To 5, 0 To 5) As Double, v As Double
    g = gE / 2.4: ga = 1 / (g * 0.9 * M_PI * gD ^ 2 / 4)
    th(0) = 0: th(1) = 0: n = tbLm(tb)
    For ip = 1 To 5
        x = (1 + Choose(ip, -1, -0.654653670707977, 0, 0.654653670707977, 1)) / 2 * L
        wt = Choose(ip, 0.1, 49 / 90, 32 / 45, 49 / 90, 0.1) / 2 * L
        d = L - x
        s4 = FJ(4) - d * FJ(2): s5 = FJ(5) + d * FJ(1): m = Sqr(s4 * s4 + s5 * s5)
        If m > 0.000000001 Then
            c = s4 / m: s = s5 / m
        Else
            c = 1: s = 0
        End If
        ' curvature and tangents at the moment, on the table of this axial force
        If m > tbM(n, tb) Then HingeK = True
        If n = 0 Or m <= tbM(0, tb) Then
            j = 0: r = 0
        ElseIf m >= tbM(n, tb) Then
            j = n - 1: r = 1
        Else
            j = 0: j1 = n
            Do While j1 - j > 1
                i = (j + j1) \ 2
                If tbM(i, tb) <= m Then j = i Else j1 = i
            Loop
            r = (m - tbM(j, tb)) / (tbM(j + 1, tb) - tbM(j, tb))
        End If
        j1 = IIf(n = 0, 0, j + 1)
        kp = KappaG(j) + r * (KappaG(j1) - KappaG(j))
        ea = tbEA(j, tb) + r * (tbEA(j1, tb) - tbEA(j, tb)): es = tbES(j, tb) + r * (tbES(j1, tb) - tbES(j, tb)): ei = tbEI(j, tb) + r * (tbEI(j1, tb) - tbEI(j, tb))
        de = ea * ei - es * es
        If de = 0 Then HingeK = True: de = 1
        c0 = ei / de: c1 = -es / de: c2 = ea / de
        If m > 1 Then sec = kp / m Else sec = c2
        Erase gg: Erase b
        gg(0, 0) = c0: gg(0, 4) = -c1 * c: gg(4, 0) = gg(0, 4): gg(0, 5) = -c1 * s: gg(5, 0) = gg(0, 5)
        gg(4, 4) = c2 * c * c + sec * s * s: gg(5, 5) = c2 * s * s + sec * c * c: gg(4, 5) = (c2 - sec) * c * s: gg(5, 4) = gg(4, 5)
        gg(1, 1) = ga: gg(2, 2) = ga: gg(3, 3) = 1 / (g * M_PI * gD ^ 4 / 32)
        For i = 0 To 5: b(i, i) = 1: Next i
        b(4, 2) = -d: b(5, 1) = d
        Mul6 gg, b, False, h
        Mul6 b, h, True, gg
        For i = 0 To 5: For j = 0 To 5: f(i, j) = f(i, j) + wt * gg(i, j): Next j: Next i
        th(0) = th(0) + wt * kp * c: th(1) = th(1) + wt * kp * s
    Next ip
    If Not Inv6(f, inv) Then HingeK = True
    Erase b
    For i = 0 To 5: b(i, i) = 1: Next i
    b(4, 2) = -L: b(5, 1) = L
    Mul6 b, inv, False, h                 ' shift to the upper end
    For i = 0 To 5
        For j = 0 To 5
            k(6 + i, 6 + j) = inv(i, j): k(i, 6 + j) = -h(i, j): k(6 + j, i) = -h(i, j)
            v = 0
            For n = 0 To 5: v = v + h(i, n) * b(j, n): Next n
            k(i, j) = v
        Next j
    Next i
End Function

' c = a b, or a' b
Private Sub Mul6(a() As Double, b() As Double, ByVal trans As Boolean, c() As Double)
    Dim i As Long, j As Long, n As Long, v As Double
    For i = 0 To 5
        For j = 0 To 5
            v = 0
            If trans Then
                For n = 0 To 5: v = v + a(n, i) * b(n, j): Next n
            Else
                For n = 0 To 5: v = v + a(i, n) * b(n, j): Next n
            End If
            c(i, j) = v
        Next j
    Next i
End Sub

Private Function Inv6(a() As Double, o() As Double) As Boolean
    Dim m(0 To 5, 0 To 11) As Double, i As Long, j As Long, n As Long, b As Long, v As Double
    For i = 0 To 5
        For j = 0 To 5: m(i, j) = a(i, j): Next j
        m(i, 6 + i) = 1
    Next i
    For i = 0 To 5
        b = i
        For n = i + 1 To 5
            If Abs(m(n, i)) > Abs(m(b, i)) Then b = n
        Next n
        If m(b, i) = 0 Then Exit Function
        If b <> i Then
            For j = 0 To 11: v = m(i, j): m(i, j) = m(b, j): m(b, j) = v: Next j
        End If
        v = 1 / m(i, i)
        For j = 0 To 11: m(i, j) = m(i, j) * v: Next j
        For n = 0 To 5
            v = m(n, i)
            If n <> i And v <> 0 Then
                For j = 0 To 11: m(n, j) = m(n, j) - v * m(i, j): Next j
            End If
        Next n
    Next i
    For i = 0 To 5: For j = 0 To 5: o(i, j) = m(i, 6 + j): Next j: Next i
    Inv6 = True
End Function

' Cholesky in the lower half of a; False = not positive definite (not stable)
Private Function Chol(a() As Double) As Boolean
    Dim i As Long, j As Long, n As Long, v As Double
    For j = 0 To 5
        v = a(j, j)
        For n = 0 To j - 1: v = v - a(j, n) * a(j, n): Next n
        If v <= 0 Then Exit Function
        a(j, j) = Sqr(v)
        For i = j + 1 To 5
            v = a(i, j)
            For n = 0 To j - 1: v = v - a(i, n) * a(j, n): Next n
            a(i, j) = v / a(j, j)
        Next i
    Next j
    Chol = True
End Function

' S = stiffness below (with the springs) at the lower node of a piece k; out: at its upper node
Private Function Condense(S() As Double, k() As Double) As Boolean
    Dim i As Long, j As Long, n As Long, v As Double, x(0 To 5, 0 To 5) As Double
    For i = 0 To 5: For j = 0 To 5: S(i, j) = S(i, j) + k(6 + i, 6 + j): Next j: Next i
    If Not Chol(S) Then Exit Function
    For j = 0 To 5
        For i = 0 To 5
            v = k(6 + i, j)
            For n = 0 To i - 1: v = v - S(i, n) * x(n, j): Next n
            x(i, j) = v / S(i, i)
        Next i
    Next j
    For i = 0 To 5
        For j = 0 To 5
            v = k(i, j)
            For n = 0 To 5: v = v - x(n, i) * x(n, j): Next n
            S(i, j) = v
        Next j
    Next i
    Condense = True
End Function

' stiffness of a pile head moved to the middle of the rigid cap; (x, y, z) = place of the head in the pile axes
Private Sub AddToCap(S() As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double, SC() As Double)
    Dim t(0 To 5, 0 To 5) As Double, h(0 To 5, 0 To 5) As Double, o(0 To 5, 0 To 5) As Double, i As Long, j As Long
    For i = 0 To 5: t(i, i) = 1: Next i
    ' head displacement = cap displacement + cap rotation x place
    t(0, 4) = z: t(0, 5) = -y: t(1, 3) = -z: t(1, 5) = x: t(2, 3) = y: t(2, 4) = -x
    Mul6 S, t, False, h
    Mul6 t, h, True, o
    For i = 0 To 5: For j = 0 To 5: SC(i, j) = SC(i, j) + o(i, j): Next j: Next i
End Sub

' solver log of a time history case: of this analysis and without an ERROR line (doc/ANAL answers the same text either way)
Private Sub LogCheck(ByVal fn As String, ByVal t0 As Date, ByVal live As Boolean)
    Dim s As String, p As Long, e As Long
    If Not HasFile(fn) Then Err.Raise vbObjectError + 45, , UnitText(curU) & ": no solver log " & fn & " (did the analysis run?). Nothing was written for this pier."
    If live Then
        If FileTime(fn) < t0 Then Err.Raise vbObjectError + 45, , UnitText(curU) & ": " & fn & " is older than this analysis. Nothing was written for this pier."
    End If
    s = ReadUtf8(fn)
    p = InStr(1, s, "ERROR [", vbTextCompare)
    If p = 0 Then Exit Sub
    e = InStr(p, s, vbLf): If e = 0 Or e > p + 300 Then e = p + 300
    Err.Raise vbObjectError + 45, , UnitText(curU) & ": the solver stopped: " & Trim$(Replace(Mid$(s, p, e - p), vbCr, "")) & " (" & fn & "). Nothing was written for this pier."
End Sub

' displacements of the pile nodes at every step from the .krnl file of NX-MEC (layout measured 2026-12-20,
' tools/kinematic/measure/nx_files.py): 64-bit offsets at byte 4; node list at h(2), values at h(24), the steps of one
' degree of freedom side by side
Private Sub ReadKrnl(ByVal fn As String, ByVal dd As Long, ByVal t0 As Date, ByVal live As Boolean)
    Dim ff As Integer, h() As Long, a As Long, u As Long, n As Long, c(0 To 1) As Long, ids() As Long, ofs() As Long, rec(0 To 7) As Long, v() As Double, ix As Object
    Dim i As Long, p As Long, q As Long, d As Long, st As Long, ns As Long, x As Double, nd As Long, sz As Double, em As String
    ns = 2 * nStep
    stage = "ReadKrnl"
    If Not HasFile(fn) Then Err.Raise vbObjectError + 45, , UnitText(curU) & ": no result file " & fn & ". Nothing was written for this pier."
    If live Then
        If FileTime(fn) < t0 Then Err.Raise vbObjectError + 45, , UnitText(curU) & ": " & fn & " is older than this analysis. Nothing was written for this pier."
    End If
    ReDim ndC(0 To nL): ReDim ndT(0 To nL): ReDim ndG(0 To nL, 1 To 2)
    For q = 0 To nL
        If sL(q) >= 0 Then
            ndC(q) = NearestCurve(zL(q)): ndG(q, 1) = ProfileAt(zL(q), 1): ndG(q, 2) = ProfileAt(zL(q), 2)
            If tzN > 0 Then ndT(q) = TzLayer(zL(q))
        End If
    Next q
    ff = FreeFile
    Open OpenPath(fn) For Binary Access Read Shared As #ff
    On Error GoTo Fail
    sz = LOF(ff)
    ReDim h(0 To 49)
    Get #ff, 5, h
    a = Off64(h, 2, sz): u = Off64(h, 24, sz)
    Get #ff, a + 5, n
    Get #ff, u + 5, c
    nd = c(1)
    If c(0) <> ns Then Err.Raise vbObjectError + 45, , "it holds " & c(0) & " steps, " & ns & " expected (" & nStep & " head loads + " & nStep & " ground push)"
    If n < 1 Or nd < 1 Or a + 12 + 12# * n > sz Or u + 12 + 8# * ns * nd > sz Then Err.Raise vbObjectError + 45, , "its layout is not the known one (" & n & " nodes, " & nd & " values per step)"
    ReDim ids(0 To n - 1): ReDim ofs(0 To 2 * n - 1): ReDim v(1 To ns)
    Get #ff, a + 13, ids
    Get #ff, a + 13 + 4 * n, ofs
    Set ix = CreateObject("Scripting.Dictionary")
    For i = 0 To n - 1: ix(ids(i)) = i: Next i
    If ix.Count <> tbl("NODE").Count Then Err.Raise vbObjectError + 45, , "it holds " & ix.Count & " nodes, the model has " & tbl("NODE").Count
    ReDim kU(0 To 5, 1 To ns, 0 To nL, 1 To nP)
    For p = 1 To nP
        For q = 0 To nL
            If Not ix.Exists(eNode(p, q)) Then Err.Raise vbObjectError + 45, , "pile node " & eNode(p, q) & " is not in it"
            Get #ff, Off64(ofs, ix(eNode(p, q)), sz) + 1, rec
            For d = 0 To 5
                If rec(2 + d) < 0 Or rec(2 + d) >= nd Then Err.Raise vbObjectError + 45, , "node " & eNode(p, q) & " has no place in the value list"
                Get #ff, u + 13 + 8 * ns * rec(2 + d), v
                For st = 1 To ns: kU(d, st, q, p) = v(st): Next st
            Next d
            ' ground node of the push: the profile in the second half, nothing in the first
            If sL(q) >= 0 Then
                i = eNode(p, q) + IIf(dd = 1, SER_AX, SER_AY)
                If Not ix.Exists(i) Then Err.Raise vbObjectError + 45, , "ground node " & i & " is not in it"
                Get #ff, Off64(ofs, ix(i), sz) + 1, rec
                If rec(1 + dd) < 0 Or rec(1 + dd) >= nd Then Err.Raise vbObjectError + 45, , "ground node " & i & " has no place in the value list"
                Get #ff, u + 13 + 8 * ns * rec(1 + dd), v
                For st = 1 To ns
                    x = ndG(q, dd) * PushF(st)
                    If Abs(v(st) - x) > 0.000001 + 0.00001 * Abs(x) Then Err.Raise vbObjectError + 45, , "ground node " & i & " moves " & JN(v(st)) & " m at step " & st & ", the profile of the sheet gives " & JN(x) & " m"
                Next st
            End If
        Next q
    Next p
    Close #ff
    Exit Sub
Fail:
    em = Err.Description
    Close #ff
    On Error GoTo 0
    Err.Raise vbObjectError + 45, , UnitText(curU) & ": the result file " & fn & " does not fit the model: " & em & ". Nothing was written for this pier."
End Sub

' entry i of a list of 64-bit offsets, read as pairs of Longs
Private Function Off64(h() As Long, ByVal i As Long, ByVal sz As Double) As Long
    If h(2 * i + 1) <> 0 Or h(2 * i) < 0 Or h(2 * i) > sz Then Err.Raise vbObjectError + 45, , "an offset lies outside the file"
    Off64 = h(2 * i)
End Function

' the same displacements over the API at three pile heads, every step: the file read is the one of the open model
Private Sub HeadCheck(ByVal th As String)
    Dim body As String, resp As String, dat As Variant, nr As Long, i As Long, p As Long, st As Long, n As Long, want As Long, pp As Object, q As Variant, d As Long, x As Double
    stage = "HeadCheck " & th
    Set pp = CreateObject("Scripting.Dictionary")
    For Each q In Array(1, (nP + 1) \ 2, nP)
        pp(pHead(q)) = q
    Next q
    body = "{""Argument"":{""TEXT_TYPE"":""TH_DISP"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""},""STYLES"":{""FORMAT"":""Scientific"",""PLACE"":10},""NODE_ELEMS"":{""KEYS"":[" & Join(pp.Keys, ",") & "]},""TH_CASE_NAME"":[""" & th & """],""STEP"":{""FROM"":1,""TO"":" & 2 * nStep + 1 & ",""STEPS"":1}}}"
    If Not PostTable(body, resp, "post/TEXT") Then Err.Raise vbObjectError + 42, , "post/TEXT TH_DISP " & th & ": " & Left$(resp, 300)
    resp = Compact(resp)
    dat = TableData(resp, Array("Node", "Time/Step", "Dx", "Dy", "Dz"), nr)
    want = pp.Count * 2 * nStep
    For i = 1 To nr
        st = CLng(Val(dat(i, 1)))
        If pp.Exists(CLng(Val(dat(i, 0)))) And st >= 1 And st <= 2 * nStep Then
            n = n + 1: p = pp(CLng(Val(dat(i, 0))))
            For d = 0 To 2
                x = kU(d, st, 0, p)
                If Abs(Val(dat(i, 2 + d)) - x) > 0.000001 + 0.0001 * Abs(x) Then Err.Raise vbObjectError + 45, , UnitText(curU) & ", " & th & ": head " & dat(i, 0) & " at step " & st & " is " & JN(x) & " m in the result file and " & dat(i, 2 + d) & " m over the API. Nothing was written for this pier."
            Next d
        End If
    Next i
    If n <> want Then Err.Raise vbObjectError + 45, , UnitText(curU) & ", " & th & ": post/TEXT TH_DISP gave " & n & " of " & want & " head rows to compare. Nothing was written for this pier."
End Sub

' axial force of the head elements under the head loads against the inertial model
Private Function DeadCheck() As String
    Dim p As Long, d As String, a As Double, w As Double, wp As Long, ref As String
    d = IIf(pushX, "X|", "Y|"): ref = IIf(geoGrid, "an equal share of the cap load", "the inertial model")
    For p = 1 To nP
        If dlN(p) <> 0 Then
            a = Abs(resF(d & p)(6) / dlN(p) - 1)
            If a > w Then w = a: wp = p
        End If
    Next p
    DeadCheck = "Dead loads " & Format$(-LoadSum(), "0.0") & " kN; pile head axials within " & Format$(w * 100, "0.0") & " % of " & ref
    If w > 0.1 Then Warn UnitText(curU) & ": DL axial of pile element " & pElem(wp, 0) & " is " & Format$(-resF(d & wp)(6), "0.0") & " kN, " & Format$(-dlN(wp), "0.0") & " in " & ref & " (the largest of the differences over 10 %)."
End Function

' size and place of the large result files; the macro never deletes them (owner 2026-12-20)
Private Function BigFiles(ByVal base As String) As String
    Dim c As Variant, fs As Object, f As String, t As Double, n As Long
    Set fs = CreateObject("Scripting.FileSystemObject")
    For Each c In Array(TH_X, TH_Y)
        f = base & "_Nonlinear Time History_" & c & ".nfxp"
        If fs.FileExists(f) Then t = t + fs.GetFile(f).Size: n = n + 1
    Next c
    If n > 0 Then BigFiles = "  Result files: " & n & " .nfxp, " & Format$(t / 1073741824#, "0.00") & " GB in " & fs.GetParentFolderName(base) & " (the macro does not delete them)." & vbCrLf
End Function

Private Function NoMcb(ByVal f As String) As String
    NoMcb = f
    If LCase$(Right$(f, 4)) = ".mcb" Then NoMcb = Left$(f, Len(f) - 4)
End Function

' the fiber key of a hinge property is the number Civil NX gave the fiber section: read it back, correct the records before they go out
Private Sub FixFiberKeys()
    Dim resp As String, o As Object, k As Variant, d As Object, t As Long, c As Collection
    If Not Api("GET", "db/FIBR", "", resp) Then Err.Raise vbObjectError + 39, , "db/FIBR could not be read back. " & Left$(resp, 200)
    Set o = ParseJson(resp): Set d = CreateObject("Scripting.Dictionary"): Set c = New Collection
    If o.Exists("FIBR") Then
        For Each k In o("FIBR").Keys: d(CStr(o("FIBR")(k)("NAME"))) = CStr(k): Next k
    End If
    For t = 1 To nSec
        If Not d.Exists("PILE" & SecTag(t)) Then Err.Raise vbObjectError + 39, , "Civil NX did not keep the fiber section PILE" & SecTag(t) & " (db/FIBR)."
        c.Add Replace(CStr(tbl("IEHP")(t)), """FIBER_KEY"":" & t & ",", """FIBER_KEY"":" & d("PILE" & SecTag(t)) & ",")
    Next t
    Set tbl("IEHP") = c
End Sub

' values of the hinge and time history tables against what was sent
Private Function ReadBackValues() As String
    Dim t As Variant, resp As String, w As Object, g As Object, k As Variant, bad As String, n As Long, s As String
    If Not Api("GET", "db/UNIT", "", resp) Then resp = ""
    If JsonStr(resp, "FORCE") <> "KN" Or JsonStr(resp, "DIST") <> "M" Then bad = " UNIT is not KN, M;"
    For Each t In Split("FIMP,FIBR,IEHP,IEHG,THGC-M1,THFC,THIS-M1,THSL", ",")
        Set w = ById(ParseJson("{""A"":{" & JoinCol(tbl(t), 1, tbl(t).Count) & "}}")("A"), CStr(t))
        If Not Api("GET", "db/" & t, "", resp) Then
            bad = bad & " " & t & " (no answer);"
        Else
            Set g = ParseJson(resp)
            If Not g.Exists(CStr(t)) Then
                bad = bad & " " & t & " is empty;"
            Else
                Set g = ById(g(CStr(t)), CStr(t))
                For Each k In w.Keys
                    If Not g.Exists(k) Then s = "missing" Else s = JsonDiff(w(k), g(k), "", n)
                    If s <> "" Then bad = bad & " " & t & " " & k & ": " & s & ";": Exit For
                Next k
                If g.Count <> w.Count Then bad = bad & " " & t & " holds " & g.Count & " records, " & w.Count & " sent;"
            End If
        End If
    Next t
    If bad = "" Then ReadBackValues = "Hinges and cases read back: " & n & " values as sent." & vbCrLf Else ReadBackValues = "FAIL: Civil NX did not keep what was sent:" & bad & vbCrLf
End Function

' records by name where Civil NX may give its own numbers
Private Function ById(o As Object, ByVal t As String) As Object
    Dim k As Variant, key As String, d As Object
    Set d = CreateObject("Scripting.Dictionary")
    For Each k In o.Keys
        Select Case t
            Case "THSL": key = o(k)("THIS_LCNAME") & " + " & o(k)("SLOAD")
            Case "IEHG", "THGC-M1": key = CStr(k)
            Case Else: key = o(k)("NAME")
        End Select
        Set d(key) = o(k)
    Next k
    Set ById = d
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
                    If Not IsEmpty(w(k)) Then JsonDiff = path & "/" & k & " is missing": Exit Function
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

' beam forces of the head elements of the selected pier for one static case of the inertial model:
' "elem|node" (node of the Part text I[n] / J[n]) -> Array(N, Vy, Vz, T, My, Mz, Part text)
Private Function HeadVals(ByVal lc As String) As Object
    Dim keys As String, p As Long
    For p = 1 To nP
        keys = keys & IIf(p = 1, "", ",") & pElem(p, 0)
    Next p
    Set HeadVals = BeamVals(lc, keys)
End Function

Private Function BeamVals(ByVal lc As String, ByVal keys As String) As Object
    Dim d As Object, body As String, resp As String, dat As Variant, nr As Long, i As Long, k As String, q As Long
    Set d = CreateObject("Scripting.Dictionary")
    body = "{""Argument"":{""TABLE_NAME"":""F"",""TABLE_TYPE"":""BEAMFORCE"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""}," & _
           """STYLES"":{""FORMAT"":""Scientific"",""PLACE"":7},""COMPONENTS"":[""Elem"",""Load"",""Part"",""Axial"",""Shear-y"",""Shear-z"",""Torsion"",""Moment-y"",""Moment-z""]," & _
           """NODE_ELEMS"":{""KEYS"":[" & keys & "]},""LOAD_CASE_NAMES"":[" & QS(lc) & "],""PARTS"":[""PartI"",""PartJ""]}}"
    If Not PostTable(body, resp) Then Err.Raise vbObjectError + 42, , "post/TABLE BEAMFORCE " & lc & ": " & Left$(resp, 300) & " (is the model analysed, and is " & lc & " one of its static cases?)"
    resp = Compact(resp)
    dat = TableData(resp, Array("Elem", "Load", "Part", "Axial", "Shear-y", "Shear-z", "Torsion", "Moment-y", "Moment-z"), nr)
    If nr = 0 Then Err.Raise vbObjectError + 42, , "post/TABLE BEAMFORCE " & lc & ": no rows (analysis not run, or the case has no results)."
    For i = 1 To nr
        q = InStr(1, dat(i, 2), "[", vbBinaryCompare)
        If q = 0 Then Err.Raise vbObjectError + 42, , "post/TABLE BEAMFORCE " & lc & ": Part '" & dat(i, 2) & "' has no node in brackets."
        k = CLng(Val(dat(i, 0))) & "|" & CLng(Val(Mid$(dat(i, 2), q + 1)))
        If d.Exists(k) Then Err.Raise vbObjectError + 42, , "post/TABLE BEAMFORCE " & lc & ": element / node " & k & " twice."
        d(k) = Array(Val(dat(i, 3)), Val(dat(i, 4)), Val(dat(i, 5)), Val(dat(i, 6)), Val(dat(i, 7)), Val(dat(i, 8)), dat(i, 2))
    Next i
    Set BeamVals = d
End Function

' kuvvet_<group>.csv: stamp line, header, one row per pier, pile and push; MIDAS signs (axial + = tension); forces = increment
' of the push, N_DL and Vy_DL .. Mz_DL (since 2026-12-22a) = DL state, N_total = N + N_DL (information). Written again after each pier; stamp piers = the piers in it.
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
                         IIf(pierRoute, pI(p) * (UBound(rowY) + 1) + pJ(p) + 1, p) & ";" & JN(Round(f(8), 4)) & ";" & JN(Round(f(9), 4)) & ";" & JN(Round(f(10), 4)) & ";" & JN(Round(f(11), 4))
                n = n + 1
            End If
        Next p
    Next dd
    For uu = 1 To u: s = s & IIf(uu = 1, "", ",") & uName(uu): Next uu
    t = "# model=" & snapName & "; kin=" & unitMcbF & "; date=" & Format$(Now, "yyyy-mm-ddThh:nn:ss") & "; route=" & IIf(geoGrid, "grid", "model") & _
        "; DL first=yes; steps=" & nStep & "+" & nStep & "; hinges=" & hzTxt & "; piers=" & s & "; of=" & nU & "; axes=" & IIf(pierRoute, "pier", "model") & "; profile=" & prLabel & "; module=" & SCRIPT_ID & " " & SCRIPT_VERSION & vbLf & KUV_HEAD & vbLf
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
                       """STYLES"":{""FORMAT"":""Scientific"",""PLACE"":7},""COMPONENTS"":[""Node"",""Load""," & QS(comp) & "]," & _
                       """NODE_ELEMS"":{""KEYS"":[" & keys & "]},""LOAD_CASE_NAMES"":[" & QS(lc) & "]}}"
                If Not PostTable(body, resp) Then Err.Raise vbObjectError + 42, , "post/TABLE " & tt & " " & lc & ": " & Left$(resp, 300)
                resp = Compact(resp)
                dat = TableData(resp, Array("Node", "Load", comp), nr)
                For i = 1 To nr
                    If IsNumeric(dat(i, 0)) Then
                        k = CLng(Val(dat(i, 0)))
                        If d.Exists(k) Then Err.Raise vbObjectError + 42, , "post/TABLE " & tt & " " & lc & ": node " & k & " twice."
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
    Dim kq(1 To 2) As Double, ww(1 To 2) As Double, ff(1 To 2) As Double, dd As Variant, t As Long, note As String, nInit As Long, nBack As Long
    Dim lines() As String, ln2() As String, fn As String
    stage = "WriteResults"
    ns = nPN \ nP - 1
    ReDim lines(0 To nPN + 1): ReDim ln2(0 To nPN + 1)
    lines(0) = "# profile=" & prLabel & "; curves=" & curSrc & "; date=" & Format$(Now, "yyyy-mm-ddThh:nn:ss") & "; cap=" & _
               IIf(capPlates, "plates", "rigid") & ", DL first; L=" & JN(segL)
    lines(1) = "group;i;j;s;head_node;X;Y;depth_m;node;keqX;keqY;wX_mm;wY_mm"
    ln2(0) = "# unit=" & uName(curU) & "; model=" & snapName & "; kin=" & unitMcbF & "; date=" & Format$(Now, "yyyy-mm-dd hh:nn:ss") & "; dl=" & JN(Round(-LoadSum(), 1)) & _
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
                        ' no k_eq of its own: the starting stiffness x the Pm of the sheet (the 0.90 is for the kinematic run only)
                        kq(t) = IIf(t = 1, pmX(Min4(pRX(p))), pmY(Min4(pRY(p)))) * CurveInitial(c)
                        If w < -zTol Then
                            note = note & dd & ": backwards, initial x Pm. ": nBack = nBack + 1
                        Else
                            note = note & dd & ": y ~ 0, initial x Pm. ": nInit = nInit + 1
                        End If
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
    WriteResults = "Results: " & nPN & " rows, " & nInit & " node directions with y ~ 0 and " & nBack & " that move backwards (initial x Pm); k_eq file " & fn & "." & vbCrLf
End Function

Private Function SonucFile(ByVal tag As String) As String
    SonucFile = SnapFolder() & "\sonuc_" & tag & ".csv"
End Function

' rows of a results file (1 To n, 1 To NRC); hdr = its stamp line
Private Function ReadSonuc(ByVal fn As String, ByRef hdr As String) As Variant
    Dim ln As Variant, i As Long, j As Long, f As Variant, o() As Variant, n As Long
    If Not HasFile(fn) Then Err.Raise vbObjectError + 80, , "No kinematic results (" & fn & "): run step 2 first."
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
    ElseIf Not HasFile(fn) Then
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

' EK-2 report pages of the workbook follow the new data (gates, print areas), when the group tool is there
Private Sub RefreshPages()
    On Error Resume Next
    Application.Run "KKZE_GRUP.KKZE_GATE_RUN"
    Err.Clear
End Sub
