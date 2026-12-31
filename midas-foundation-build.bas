Attribute VB_Name = "MIDAS_TEMEL"
Option Explicit
' ============================================================================
'  MIDAS_TEMEL - builds the piled foundation model of ONE foundation group of the foundation workbook (8'8_..._T_...)
'  in MIDAS Civil NX through the MAPI REST API: one footing with its piles, every combination row of every pier of the
'  group as one factored load case, envelopes per pier for MIDAS_KAZIK / GSD_OKU (group mode).
'  Plan and owner decisions: docs/global-input/foundation-model-plan.md (D1-D9, F1-F21, section 15 = owner answers
'  and API review R1-R5 of 2026-11-30). Pattern: MIDAS_KENARAYAK 2026-11-19d; the routines are private copies (plan 7).
' ----------------------------------------------------------------------------
'  Inputs, by workbook names only; the macro writes nothing to the workbook and creates no name (F20):
'    group   T_GRUP_TABLO (row = MATCH of the group number in its column 1; column 2 = group name), T_GRUP_NO beside
'            G_AYAK_TABLOSU (piers of the group in table order; all KAZIKLI, else the build stops)
'    piers   G_AYAK_TABLOSU columns 1 name, 3 section type, 4 En / Cap, 5 Boy, 6 Kalinlik, 7 Temel Tip, 8 footing h,
'            9 footing En (along the cap), 10 footing Boy (along the bridge), 11 pile diameter; G_AYAK_KOLON (column
'            count, spacing; empty = one column). Section, En, Boy, wall, column count and spacing and the footing columns
'            must be equal for every pier of the group (F5), else the build stops and names the piers.
'    group row (the row of the group in T_GRUP_TABLO): T_KAZIK_ADET_X / _Y, T_KAZIK_ARALIK_X / _Y, T_KAZIK_BOY,
'            T_KAZIK_ELEMAN, T_AG_BOYU, T_RIJITLIK_KAZIK, T_DOLGU_YUKSEKLIK
'    soil    (2026-12-14a, ek2-spring-groups-plan 3.7) kh layers and pile tip kv from the EK-2 workbook (EK2_GEN_*.xlsm
'            next to this one, opened read-only as for the p-y bands): the row of KIN_GRUP_TABLO with Kaynak 8'8 and
'            Kaynak grup no = this group, its spring group in KIN_YAY_GRUBU (INPUT V), the block of sheet YAY_GRUP whose
'            row-2 key (M_YAY_GRUP, step 11 from A) = that number: rows 6-13 Alt (bottom depth from the pile head) in
'            block column +1, kh in +2, empty row = no layer; tip kv row 6, column +7. T_ZEMIN_TABAKA / T_KAZIK_UC_KV of
'            this workbook are no longer read. Missing EK-2, no Yay grubu or no block = stop (gates that use kh only).
'    factors T_YUK_KATSAYI: rows DC, EV; columns Servis, STR Maks, STR-4 Maks, STR Min, TKDY, H-TKDY (owner Q2)
'    other   T_BIRIM_AGIRLIK_DOLGU, G_BIRIM_AGIRLIK_BETONARME, G_DIGER_BETONLAR, G_PROJE_ADI / G_IDARE_ADI / G_KOPRU_ADI
'    forces  sheet-level M_TEMEL_TESIR of the group's data sheet (sheet-level M_TESIR_NO = group; TEMEL_GRUP_TESIR):
'            pier, combination, element, end, Pu, My, Mz, Vy, Vz, T; end J rows only
'  Frame (F1): origin = footing centre = pier centre; X along the bridge (Temel Boy), Y along the cap (Temel En), Z up,
'  z = 0 = footing mid-plane. Column c (of n) at (0, (c - (n+1)/2) x spacing); En runs along Y, Boy along X.
'  Footing (F2, F3): thick plates STYPE 3, thickness 1 = h, material 2; regular grid from fixed lines (outline, pile
'  axes, pile inscribed squares, column outer and inner outlines, 45-degree points of round and OVAL
'  columns), each gap in round(gap / (1.1 x mesh)) parts.
'  Piles (F6, F7, F8): grid T_KAZIK_ADET_X x _Y centred; node / element 14000 + nP x level + p, p = nY x i + j (i along
'  X, j along Y); weightless material 3, section SR = pile diameter; springs kh x D x segment (full length at the end
'  nodes too), tip kv x pi D^2 / 4, boundary group Statik; footing node to pile top = ELNK of type
'  RIGID (owner 2026-12-29), one vertical link per pile, also under a column.
'  Pier link (F9, R2): load node 13000 + c at (0, yc, +h/2), rigid link RIGD (master) to the footing nodes of PierLinkNodes.
'  A pile link is no RIGD: a footing node under a column is a slave already, and a second master or a chain is not used (measured
'  2026-12-29: the solver drops a node with two masters, warning 4067; with the elastic link all pile forces stay the same).
'  Cases (F10, F11, F12, F16): one USER case per (pier, combination), name from CaseName; DC / EV factors by class from
'  T_YUK_KATSAYI. Loads in a case (F13): CNLD on the load nodes through BaseToNodal (measured, L0), one BODF record
'  FV [0, 0, -fDC] (group DC), PRES -(fEV x fill height x fill unit weight) on every footing plate outside the column
'  outer outlines (group EV). Seismic inertia hook SeisInertia = 0, 0 (owner Q1 a). Envelopes (F15) ENV_SER_<pier>,
'  ENV_STR_<pier>, ENV_DEP_<pier> and, over every pier of the model, ENV_STR and ENV_DEP (LCOM-GEN, iTYPE 1, bCB true). Boundary change (F17): seismic cases on EQ (Sismik +
'  Statik, pile Iyy / Izz x T_RIJITLIK_KAZIK), the others on ST. Not sent (F21): EIGV, PSSF, SSPS, ACTL-M1.
'  Pile springs (owner 2026-11-30, docs/global-input/py-springs-plan.md; window field Zemin yaylari, scripted springGate):
'    1 Dogrusal (default): kh x D x segment and tip kv as above, payloads byte for byte as 2026-11-30a.
'    2 p-y: static model kh, EQ model the secant of the PY sheet at y_EQ / z_EQ; 3 p-y: both secant (y_ST / z_ST, y_EQ / z_EQ).
'    p-y springs (EK-2 p-y plan stage B1, owner Q7 / Q9 2026-12-10): the group's band of the PY sheet of the EK-2 workbook
'    (the one EK2_GEN_*.xlsm next to this workbook; a file dialog in the window when there is none or more than one, a
'    stop in the scripted entries), opened read-only and hidden (events and calculation off, so its saved values are
'    read), closed without saving; an open copy is used as it is. Band = the row of EK-2 KIN_GRUP_TABLO with Kaynak 8'8
'    and Kaynak grup no = this group, its No in the band header row (EK-2 name M_PY_GRUP); layout of PY_SAYFA.bas,
'    PY_ consts. Geometry check (Q6): block A D / sX / sY of the band must equal this group's pile diameter and
'    T_KAZIK_ARALIK_X / _Y, else the build stops ('Geometriyi kaynaktan cek' in EK-2). Every gate opens EK-2 once
'    (2026-12-14a: gate 1 for its kh layers and tip kv; gates 2-4 read the kh layers only for the comparison, no stop there).
'    node at depth d: k of the nearest curve (halfway = the upper one) x segment x Pm X / Pm Y of the pile's row counted
'    from the front (front = largest X / Y); shaft SDz = t-z kz of the layer x segment; tip SDz = Q-z K only. The macro
'    computes every secant from the points and stops when the PY sheet's own value differs (formula check). Karma with
'    gate 2 / 3: two items on every pile node, ID 1 in boundary group YAY_ST (ST set) and ID 2 in YAY_EQ (EQ set); measured
'    live 2026-11-30 (M-P1, M-P3; TWO_SETS_MEASURED = True).
'    Pm (owner 2026-12-01, bridge-py-gate-plan G11; window field Pm, scripted pmMode): 1 Satir (gercek) (default) = the
'    row factors above, payloads as 2026-11-30b; 2 Ortalama = one typed Pm per direction on every pile, PY band block A
'    'Ort.' cells (A0+5, band column +6) = X and (A0+7, +6) = Y; empty, not a number or <= 0 stops naming the group and
'    the cell, above 1 is warned; read only when a p-y set is in the model. The kh springs never take a Pm.
'  Load setup (owner 2026-11-30, window field Yuk kurgusu; scripted argument loadSetup):
'    1 Tum ayaklar, ayri dolgu (default): every row of every pier = one factored load case with its own self weight (BODF x
'      fDC) and fill (PRES x fEV), as above.
'    2 Tum ayaklar, ortak dolgu: shared unfactored cases DC (BODF FV [0, 0, -1]) and EV (fill PRES -h x gamma) on the ST
'      set and their copies DC-EQ / EV-EQ on the EQ set (piles cracked there); Statik sends DC / EV only, Deprem DC-EQ /
'      EV-EQ only, Karma all four. Each row = load case '<comb>_<pier>_A' with the column forces only (CNLD), on ST or EQ as
'      setup 1, plus an LCOM-GEN add combination '<comb>_<pier>' = 1.0 x the _A case + fDC x DC + fEV x EV (the -EQ copies
'      for a case on EQ); the envelopes take the combinations as members (ANAL CB), as MIDAS_KENARAYAK load setup 2.
'    3 Kritik ayak: one pier of the group only (picked in the window from the group's piers; scripted argument critPier),
'      its rows exactly as setup 1, envelopes for that pier only.
'  Pile length per pier (owner 2026-12-18, decisions/foundations.md 'Pile length per pier'): T_KAZIK_BOY_AYAK (8'8 INPUT
'    O20:O80, the rows of the pier table beside T_GRUP_NO) = the pier's own length, empty = the group's T_KAZIK_BOY; a
'    workbook without the name = all empty; an error, a text or a number <= 0 stops naming the pier. The piers of the
'    model with one length = that length (setup 3 = the picked pier's own). Setups 1 / 2 with differing lengths: the window
'    asks which of the lengths to use (each with its piers); the scripted entries take it as the last argument pileLen
'    (one of the lengths), else they stop; the piers built with another length than their own are warned.
'  Model gate (D1, window field Model): 1 Karma (all rows), 2 Statik (rows not seismic, all on ST), 3 Deprem (seismic
'  rows only, all on EQ); seismic = the reader's prefix test (name starts TKDY- or H-TKDY-).
'  Sending (owner 2026-12-31): the whole model as one MCT (TemelMct, doc/IMPORTMXT), the fill as one line per run of plates
'  and case; tables outside MCT_TABLES by API after it. No MCT (a text it cannot hold, a file refused) = every table by API.
'  Live gate: SIGN_MEASURED (True since L0 measured BASE_MAP on 2026-11-30); while False OLUSTUR and BUILD stop and
'  PAYLOAD marks PROVISIONAL.
'  Mesh size (owner 2026-12-29): window field Temel ag boyu (m); empty = asked, T_AG_BOYU of the group proposed; the scripted
'    entries take it as the last argument meshSize, without it T_AG_BOYU.
'  Entries: MIDAS_TEMEL_OLUSTUR (macro window), MIDAS_TEMEL_PAYLOAD outDir [, modelKind [, grp [, loadSetup [, critPier
'  [, springGate [, pmMode [, pileLen [, meshSize]]]]]]]] (dry run, no HTTP: NNN_<table>.json + summary.txt), MIDAS_TEMEL_BUILD reportFile, apiKey [, saveModel
'  [, modelKind [, grp [, loadSetup [, critPier [, springGate [, pmMode [, pileLen [, meshSize]]]]]]]]] (scripted, grp required; critPier required for loadSetup 3;
'  pileLen (m) only when the piers of setup 1 / 2 differ in pile length), MIDAS_TEMEL_ISARET_TEST reportFile, apiKey [, outDir] (scripted only: sign test L0 on an EMPTY model;
'  doc/ANAL writes the open file; with outDir only its payloads are written, no HTTP).
'  MAPI key: read by MIDAS_CORE (name G_MAPI_KEY, then INPUT!T3, then MIDAS_MAPI_KEY, then asked; memory only).
' ============================================================================

Private Const SCRIPT_ID As String = "midas-foundation-build"
Private Const SCRIPT_VERSION As String = "2026-12-31a"
Private Const SCRIPT_CHANGELOG As String = "The model goes to Civil NX as one MCT import (owner 2026-12-31) instead of table by table: the time of a group with many piers was the fill pressure, plates x cases. Loads, cases and envelopes unchanged; project info, colours, envelopes and the boundary assignment by API after it; a file Civil NX refuses is sent table by table as before. " & _
    "2026-12-29a: Pile links: one vertical rigid elastic link (ELNK RIGID) per pile, also under a column (before: rigid links, the piles under a column hung on its load node); pile forces unchanged. Window field Temel ag boyu (empty = asked). New envelopes ENV_STR and ENV_DEP over every pier of the model, beside the ones per pier. Group KAZIK_RJT holds every footing plate on the pile-head square. Mesh: a 45-degree line of a round or oval column that would cut a pile square is left out. " & _
    "2026-12-21e: Up to 16 kh layers per EK-2 spring group. OVAL columns (owner 2026-12-21): solid, round ends on the longer side, footing mesh lines also at the 45-degree points of the round ends; the other shapes unchanged. " & _
    "2026-12-19a: Run from the project input app, the app gives the file (the Excel file window stays for every other start). 2026-12-18a: Pile length per pier (owner 2026-12-18): T_KAZIK_BOY_AYAK beside T_GRUP_NO, empty = the group's T_KAZIK_BOY; setup 3 builds the picked pier's own length, setups 1 / 2 ask which length when the piers differ (scripted: last argument pileLen, else a stop); payloads as 2026-12-14a when all are empty. 2026-12-14a: kh layers and pile tip kv from the EK-2 spring group of this foundation group (KIN_YAY_GRUBU map, sheet YAY_GRUP); T_ZEMIN_TABAKA / T_KAZIK_UC_KV no longer read; stop when EK-2, the Yay grubu or its block is missing. " & _
    "2026-12-11a: p-y bands from the EK-2 file next to this one (its Kaynak 8'8 row), stop when D / sX / sY differ; 8'8 PY not read. 2026-12-03b: Zemin yaylari 4 = p-y initial (p1 / y1 of the first point with y > 0 of each p-y, t-z and Q-z curve, one set for every model, as MIDAS_KOPRU Yay tipi 1; no y / z needed). 2026-12-03a: Window: Pm shows only where a p-y spring set uses it (PANEL 2026-12-03a). 2026-12-01a: Pm choice (owner 2026-12-01): window field Pm (Kazik), 1 Satir (gercek) = the row factors from the front as before, 2 Ortalama = one typed Pm X / Pm Y of the PY band (block A, Ort.) on every pile; p-y springs: window field Zemin yaylari (1 Dogrusal = 2026-11-30a, 2 p-y: static kh + EQ secant, 3 p-y: static and EQ secant) from the PY sheet: nearest curve, row factors from the front, t-z shaft, Q-z tip; Karma with two spring sets YAY_ST / YAY_EQ (measured live on scratch models)"
Private Const SCRIPT_NEEDS As String = "midas-core"   ' UPDATE adds this module when the workbook lacks it
' macro-window row(s) of this module (PANEL reads them): order|group|title|macro|sheet|text|fields[|modules]
'@TOOL 72|MIDAS modelleri|Temel modeli|MIDAS_TEMEL_OLUSTUR||Civil NX'te a\u00E7\u0131k modele etkin sayfan\u0131n temel grubunun kaz\u0131kl\u0131 temel modelini kurar: temel plak, kaz\u0131klar ve yaylar\u0131, her aya\u011F\u0131n her kombinasyonu bir y\u00FCk durumu, ayak ba\u015F\u0131na zarflar. Etkin sayfa bir grup sayfas\u0131 de\u011Filse grup sorulur. A\u00E7\u0131k model silinir. Bo\u015F a\u011F boyu sorulur. Zemin yaylar\u0131 (kh, u\u00E7 kv, p-y): yan\u0131ndaki EK-2.|yuk~Y\u00FCk kurgusu~c~T\u00FCm ayaklar, ayr\u0131 dolgu/T\u00FCm ayaklar, ortak dolgu/Kritik ayak;model~Model~c~Karma (statik + deprem)/Statik (\u00E7atlamam\u0131\u015F)/Deprem (\u00E7atlam\u0131\u015F);tmesh~Temel a\u011F boyu (m)~t~;yay~Zemin yaylar\u0131~c~Do\u011Frusal (kh tablosu)/p-y: statik do\u011Frusal, deprem sekant/p-y: statik ve deprem sekant/p-y: ba\u015Flang\u0131\u00E7 (statik ve deprem);pm~Pm (Kaz\u0131k)~c~Sat\u0131r (ger\u00e7ek)/Ortalama~yay=3,4/yay=2&model=1,3

Private Const MSG_TITLE As String = "MIDAS_TEMEL"
' live gate (plan section 5): True since the sign test L0 measured BASE_MAP (2026-11-30, scratch model L0_SIGN, history);
' set False again to block OLUSTUR and BUILD (PAYLOAD then marks the summary PROVISIONAL)
Private Const SIGN_MEASURED As Boolean = True
' case names (R5): True = '<combination>_<pier>' as the data sheet writes it; False = bracket-free fallback ('-max')
Private Const NAME_BRACKETS As Boolean = True
' two spring sets on one node (Karma with Zemin yaylari 2 / 3, items in YAY_ST and YAY_EQ): measured 2026-11-30 (M-P1 on a
' scratch model: both items read back, each case deflects with its own set only; M-P3 group 1 gate 3 Karma: 2,520 spring values
' read back equal, reactions of every pile node = -SDR x u of the case's own set). Set False again to block the live Karma build
' with gate 2 / 3 (the dry run then marks it PROVISIONAL)
Private Const TWO_SETS_MEASURED As Boolean = True
' map of BaseToNodal (rows FX, FY, FZ, MX, MY, MZ; columns Pu, My, Mz, Vy, Vz, T), measured by L0 on 2026-11-30:
' FX = -Vz, FY = -Vy, FZ = -Pu, MX = -Mz, MY = +My, MZ = +T
Private Const BASE_MAP As String = "0,0,0,0,-1,0;0,0,0,-1,0,0;-1,0,0,0,0,0;0,0,-1,0,0,0;0,1,0,0,0,0;0,0,0,0,0,1"
Private Const LOAD0 As Long = 13000
Private Const PILE0 As Long = 14000
Private Const GRAV_STYP As Double = 9.806
Private Const CHUNK As Long = 300
Private Const PRES_BYTES As Long = 400000     ' PRES request size (R3: about 0.4 MB, the largest measured; raise after M5)
' tables the one MCT holds (owner 2026-12-31); PJCF, colours, LCOM-GEN and BCCT go by API after the import
Private Const MCT_TABLES As String = "|UNIT|STYP|MATL|SECT|THIK|NODE|ELEM|GRUP|BNGR|LDGR|NSPR|RIGD|ELNK|SECF|STLD|BODF|CNLD|PRES|"
Private Const PROG_BAR_WIDTH As Long = 24
Private Const EPS As Double = 0.000001
Private Const LTOL As Double = 0.0005          ' node on an outline (keys are rounded to 0.1 mm)
Private Const PI_ As Double = 3.14159265358979
Private Const M_FOOT As Long = 1
Private Const ROWS_PER_PIER As Long = 44        ' combination rows of a pier today (F19: other counts are built and warned)
Private Const GSD_MAX As Long = 3814            ' GSD rows the reader takes (plan 8)
Private Const PILE_ROWS_MAX As Long = 1000      ' pile rows the reader takes (plan 8)
Private Const PILE_COLOR As String = "0,72,72,0,192,192,0,72,72"
Private Const A_SFX As String = "_A"             ' setup 2: load case of a row = its combination name + this
Private Const COMB_BCB As Boolean = False         ' setup 2 add combinations: bCB as MIDAS_KENARAYAK load setup 2 (read live in KA1)
Private Const ENV_PIER_FMT As String = "<ENV>_<PIER>"   ' as MIDAS_KAZIK
Private Const N_GTAB As String = "T_GRUP_TABLO"
Private Const N_GROUP As String = "T_GRUP_NO"
Private Const N_PIERS As String = "G_AYAK_TABLOSU"
Private Const N_PLEN As String = "T_KAZIK_BOY_AYAK"     ' per-pier pile length, rows of the pier table (optional name)
Private Const N_KOLON As String = "G_AYAK_KOLON"
Private Const TPL_DATA As String = "SABLON_MIDAS"
Private Const TPL_PFX As String = "SABLON_"
Private Const M_CHAIN As String = "M_TEMEL_ZINCIR"
Private Const M_Y_NO As String = "M_TEMEL_Y_NO"
Private Const M_DATA_NO As String = "M_TESIR_NO"
Private Const M_BASE As String = "M_TEMEL_TESIR"
Private Const BASE_END As String = "J"
Private Const TYPE_PILED As String = "KAZIKLI"
Private Const COL_SEC As Long = 3
Private Const COL_EN As Long = 4
Private Const COL_BOY As Long = 5
Private Const COL_T As Long = 6
Private Const COL_TYPE As Long = 7
Private Const COL_H As Long = 8
Private Const COL_FEN As Long = 9
Private Const COL_FBOY As Long = 10
Private Const COL_PD As Long = 11
' classes of a combination (F11) = column of T_YUK_KATSAYI
Private Const C_SER As Long = 1
Private Const C_STRMAX As Long = 2
Private Const C_STR4MAX As Long = 3
Private Const C_STRMIN As Long = 4
Private Const C_TKDY As Long = 5
Private Const C_HTKDY As Long = 6
' PY sheet (py-springs-plan 3, 'Installed layout'): copies of the constants of tools/foundation_build/PY_SAYFA.bas
Private Const N_PY As String = "M_PY_GRUP"
' EK-2 (stage B1): file next to this workbook, its group table and the band geometry (EK2_PY layout: block A row A0+1,
' D / sX / sY in band columns +1 / +3 / +5)
Private Const EK2_PATTERN As String = "EK2_GEN_*.xlsm"
Private Const EK2_TABLE As String = "KIN_GRUP_TABLO"
Private Const EK2_SRC As String = "8'8"
Private Const EK2_C_NO As Long = 1
Private Const EK2_C_SRC As Long = 4
Private Const EK2_C_SRCNO As Long = 5
' EK-2 spring groups (2026-12-14a, ek2-spring-groups-plan 3.7; EK2_YAY layout)
Private Const EK2_MAP As String = "KIN_YAY_GRUBU"   ' INPUT V20:V43 beside KIN_GRUP_TABLO, same rows
Private Const N_YG As String = "M_YAY_GRUP"         ' YAY_GRUP!$2:$2, block keys
Private Const YG_BW As Long = 11                    ' block width, first block in column A
Private Const YG_L1 As Long = 6                     ' first kh layer row (Alt in +1, kh in +2)
Private Const YG_NKH As Long = 16                   ' kh layers: 1 .. 8 in +1 / +2, 9 .. 16 in the same rows in +9 / +10
Private Const YG_KV_ROW As Long = 6                 ' pile tip kv: row 6, block column +7
Private Const YG_KV_COL As Long = 7
Private Const GEO_TOL As Double = 0.0000005     ' m: EK-2 band D / sX / sY against this group's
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
Private Const PY_KTOL As Double = 0.000001      ' relative: the PY sheet's secant against the one computed here
Private Const PY_PMAVG As Long = 6              ' block A: band column of Pm ortalama X (row A0+5) / Y (row A0+7), header Ort. (A0+2)

' ---- inputs ----
Private grpNo As Long, grpRow As Long, grpName As String, dsName As String
Private nPier As Long, pierNm() As String, pierIn() As Boolean, pierNRow() As Long, pierNCase() As Long
Private secTyp As String, cEn As Double, cBoy As Double, cT As Double, hollow As Boolean, nCol As Long, sCol As Double
Private fLx As Double, fLy As Double, tFt As Double, pDia As Double
Private nPx As Long, nPy As Long, sPx As Double, sPy As Double, cPx As Double, cPy As Double, lPile As Double, dzPile As Double
Private nLay As Long, layD() As Double, layK() As Double, kvTip As Double, meshM As Double, fPile As Double
Private hFill As Double, gFill As Double, facT(1 To 2, 1 To 6) As Double
Private eConc As Double, denConc As Double, clsConc As String
Private projName As String, clientName As String, bridgeName As String
Private pierLen() As Double, grpL As Double, lenNote As String, pileLenArg As Double   ' pile length per pier (2026-12-18a)
Private meshTxt As String, meshNote As String   ' mesh size typed in the window / given by the scripted entries (2026-12-29a)
Private warnText As String, askUser As Boolean, mdlKind As Long
Private ldSetup As Long, critPier As String, grpAll As Object, nCritOut As Long   ' load setup 1-3; setup 3 pier
' pile springs: gate 1-3; spring sets of this model (kind 0 kh, 1 p-y ST, 2 p-y EQ) and their boundary groups
Private yayGate As Long, nSet As Long, setKind(1 To 2) As Long, setGrp(1 To 2) As String, khOk As Boolean
Private pyN As Long, pyNo() As Long, pyD() As Double, pyQ() As Double, pyKs() As Double, pyCol As Long, pyShName As String
Private ek2File As String, ek2Saved As Date, ek2No As Long, ek2Open As Boolean, ek2Row As Long
Private ygNo As Long, ygCol As Long, ygShName As String   ' EK-2 spring group of this foundation group, its block column
Private tzN As Long, tzTop() As Double, tzBot() As Double, tzQ() As Double, tzKs() As Double
Private qzQ(1 To 3) As Double, qzK(1 To 3) As Double, pmX(1 To 4) As Double, pmY(1 To 4) As Double
' Pm choice (owner 2026-12-01, G11): 1 Satir (gercek) = pmX / pmY per row, 2 Ortalama = pmAvgX / pmAvgY on every pile
Private pmMd As Long, pmAvgX As Double, pmAvgY As Double
Private sprId() As Long, sprV() As Double, sprSum(0 To 3, 1 To 3) As Double, nSprItem As Long, pyTipWarn As Boolean, tzTipWarn As Boolean

' ---- cases ----
Private nCase As Long, csName() As String, csComb() As String, csPier() As Long, csCls() As Long, csF() As Double
Private nLeft As Long, leftL As String, nGateOut As Long

' ---- geometry / model ----
Private zFt As Double, colYc() As Double
Private xL() As Double, nXL As Long, yL() As Double, nYL As Long
Private nodeKey As Object, idIdx As Object
Private nId() As Long, nX() As Double, nY() As Double, nZ() As Double, nCnt As Long, nFootN As Long
Private eId() As Long, eKind() As Long, eMem() As Long, eThk() As Long, eNds() As Long, eNn() As Long
Private eCu() As Double, eCv() As Double, eCz() As Double, eRjt() As Boolean, ePrj() As Boolean, ePssf() As Boolean, eCnt As Long
Private nPlate As Long, nP As Long, nSeg As Long, segL As Double
Private pileTop() As Long, pileMaster() As Long
Private lkSet() As Object, nLinkN As Long
Private springs() As String, nSpring As Long
Private nRigdRec As Long, nRigdSlv As Long
Private nFillPl As Long, fillA As Double, fillAx As Double, fillAy As Double, wPlate As Double, wPx As Double, wPy As Double

' ---- payloads / counts ----
Private payloads As Collection
Private progStep As Long, progTotal As Long
Private nGrupW As Long, nBodfW As Long, nCnldN As Long, nCnldI As Long, nPresE As Long, nPresI As Long, nPresReq As Long, nSeisW As Long, nEnvW As Long, nEnvMemW As Long
Private nShared As Long, shNm(1 To 4) As String, shEQ(1 To 4) As Boolean, shDC(1 To 4) As Boolean, nCombW As Long, nCombMemW As Long
Private prLc() As String, prVal() As Double, nPr As Long   ' fill pressure per load case, the same on every fill plate
Private mctBuf() As String, mctCnt As Long, mctBad As String
Private apF() As Double, prepSec As Double, outBytes As Double, presBytes As Double, maxReq As Double

' ============================================================================
'  entries
' ============================================================================
Public Sub MIDAS_TEMEL_OLUSTUR()
    ' model gate (plan D1): window field model, 1 = Karma (default), 2 = Statik, 3 = Deprem
    mdlKind = UiIdx("model", 1)
    If mdlKind < 1 Or mdlKind > 3 Then mdlKind = 1
    ' load setup (owner 2026-11-30): window field yuk, 1 = all piers, own fill (default), 2 = all piers, shared fill, 3 = critical pier
    ldSetup = UiIdx("yuk", 1)
    If ldSetup < 1 Or ldSetup > 3 Then ldSetup = 1
    critPier = ""
    ' pile springs (py-springs-plan 4): window field yay, 1 = Dogrusal (default), 2 = p-y EQ secant, 3 = p-y both secant
    yayGate = UiIdx("yay", 1)
    If yayGate < 1 Or yayGate > 4 Then yayGate = 1
    ' Pm (owner 2026-12-01, G11): window field pm, 1 = Satir (gercek) (default), 2 = Ortalama
    pmMd = UiIdx("pm", 1)
    If pmMd < 1 Or pmMd > 2 Then pmMd = 1
    pileLenArg = 0   ' differing pile lengths in setups 1 / 2 are asked
    meshTxt = UiTxt("tmesh", "")   ' footing mesh size (owner 2026-12-29): empty = asked, T_AG_BOYU proposed
    RunBuild "", False, 0
End Sub

' dry run, no HTTP: NNN_<table>.json and summary.txt into outDir (ERROR.txt when it stops); grp 0 = the active sheet's group
Public Sub MIDAS_TEMEL_PAYLOAD(ByVal outDir As String, Optional ByVal modelKind As Long = 1, Optional ByVal grp As Long = 0, Optional ByVal loadSetup As Long = 1, Optional ByVal critPierName As String = "", Optional ByVal springGate As Long = 1, Optional ByVal pmMode As Long = 1, Optional ByVal pileLen As Double = 0, Optional ByVal meshSize As Double = 0)
    pileLenArg = pileLen: meshTxt = IIf(meshSize > 0, JN(meshSize), "")
    mdlKind = IIf(modelKind = 2 Or modelKind = 3, modelKind, 1)
    ldSetup = IIf(loadSetup = 2 Or loadSetup = 3, loadSetup, 1): critPier = Trim$(critPierName)
    yayGate = IIf(springGate >= 2 And springGate <= 4, springGate, 1)
    pmMd = IIf(pmMode = 2, 2, 1)
    RunBuild outDir, True, grp
End Sub

' scripted build, no dialogs (tests); grp required
Public Sub MIDAS_TEMEL_BUILD(ByVal reportFile As String, ByVal apiKey As String, Optional ByVal saveModel As Boolean = True, Optional ByVal modelKind As Long = 1, Optional ByVal grp As Long = 0, Optional ByVal loadSetup As Long = 1, Optional ByVal critPierName As String = "", Optional ByVal springGate As Long = 1, Optional ByVal pmMode As Long = 1, Optional ByVal pileLen As Double = 0, Optional ByVal meshSize As Double = 0)
    Dim rep As String
    On Error GoTo Fail
    askUser = False: pileLenArg = pileLen: meshTxt = IIf(meshSize > 0, JN(meshSize), "")
    mdlKind = IIf(modelKind = 2 Or modelKind = 3, modelKind, 1)
    ldSetup = IIf(loadSetup = 2 Or loadSetup = 3, loadSetup, 1): critPier = Trim$(critPierName)
    yayGate = IIf(springGate >= 2 And springGate <= 4, springGate, 1)
    pmMd = IIf(pmMode = 2, 2, 1)
    If grp < 1 Then Err.Raise vbObjectError + 30, , "MIDAS_TEMEL_BUILD needs the group number as its last argument."
    PrepareModel grp
    If Not SIGN_MEASURED Then
        WriteText reportFile, "STOPPED: " & GateText() & vbCrLf & vbCrLf & Summary(True)
        Application.StatusBar = False
        Exit Sub
    End If
    If nSet = 2 And Not TWO_SETS_MEASURED Then
        WriteText reportFile, "STOPPED: " & TwoSetText() & vbCrLf & vbCrLf & Summary(True)
        Application.StatusBar = False
        Exit Sub
    End If
    McSetKey apiKey
    rep = SendAll(saveModel)
    WriteText reportFile, rep
    Application.StatusBar = False
    Exit Sub
Fail:
    WriteText reportFile, "FAIL: " & Err.Description
    Application.StatusBar = False
End Sub

Private Sub PrepareModel(ByVal grp As Long)
    Dim t0 As Double
    t0 = Timer
    warnText = ""
    Application.StatusBar = "MIDAS_TEMEL: reading inputs..."
    ReadInputs grp
    Application.StatusBar = "MIDAS_TEMEL: geometry..."
    BuildGeometry
    Application.StatusBar = "MIDAS_TEMEL: payloads..."
    BuildPayloads
    prepSec = Timer - t0
    If prepSec < 0 Then prepSec = prepSec + 86400#
End Sub

Private Sub RunBuild(ByVal outDir As String, ByVal dry As Boolean, ByVal grp As Long)
    Dim msg As String, rep As String
    On Error GoTo Fail
    askUser = Not dry
    PrepareModel grp
    If dry Then
        WritePayloads outDir
        Application.StatusBar = False
        Exit Sub
    End If
    If Not SIGN_MEASURED Then
        Application.StatusBar = False
        UiMsg "STOPPED: " & GateText() & vbCrLf & vbCrLf & Summary(False), vbExclamation, MSG_TITLE
        Exit Sub
    End If
    If nSet = 2 And Not TWO_SETS_MEASURED Then
        Application.StatusBar = False
        UiMsg "STOPPED: " & TwoSetText() & vbCrLf & vbCrLf & Summary(False), vbExclamation, MSG_TITLE
        Exit Sub
    End If
    msg = Summary(False) & vbCrLf & vbCrLf & _
          "YES = WIPE the open Civil NX model, build the foundation model of group " & grpNo & " and SAVE it." & vbCrLf & _
          "NO = stop, nothing is sent to Civil NX."
    If UiMsg(msg, vbYesNo + vbQuestion, MSG_TITLE) <> vbYes Then
        Application.StatusBar = False
        Exit Sub
    End If
    rep = SendAll()
    Application.StatusBar = False
    UiMsg rep, IIf(InStr(rep, "FAIL") > 0, vbExclamation, vbInformation), MSG_TITLE
    Exit Sub
Fail:
    Dim d As String: d = Err.Description
    On Error Resume Next
    Application.StatusBar = False
    If dry Then
        MakeDir outDir
        WriteText outDir & "\ERROR.txt", d
    Else
        UiMsg "Stopped: " & d, vbCritical, MSG_TITLE
    End If
End Sub

Private Function TwoSetText() As String
    TwoSetText = "The live Karma build with two spring sets (Zemin yaylari " & YayName() & ": items in YAY_ST and YAY_EQ on every pile node) is blocked until " & _
        "measurement M-P1 (two point springs on one node in different boundary groups) is done. Build the Statik and the Deprem model separately, or use the dry run. Nothing was sent to Civil NX."
End Function

Private Function GateText() As String
    GateText = "The live build is blocked: the sign and axis map from the column base forces to the nodal loads (BaseToNodal) is PROVISIONAL " & _
        "until the sign test L0 has measured it (MIDAS_TEMEL_ISARET_TEST on an empty scratch model, then SIGN_MEASURED = True). Nothing was sent to Civil NX."
End Function

' ============================================================================
'  inputs
' ============================================================================
Private Sub ReadInputs(ByVal grp As Long)
    Dim wb As Workbook, t As Variant, kol As Variant, ps As Collection, ty As String, i As Long, k As Long, r As Range, v As Variant
    Dim rowOf() As Long, ref As String, diff As String, s As String, nc As Long, sc As Double, j As Long, a As Double, b As Double
    Set wb = ThisWorkbook
    If Not GroupMode(wb) Then Err.Raise vbObjectError + 30, , "This workbook has no foundation groups (needs the name " & N_GTAB & " and the sheet " & TPL_DATA & "): the foundation model is built from the 8'8 workbook with group sheets only."
    grpNo = PickGroup(wb, grp)
    If grpNo < 1 Then Err.Raise vbObjectError + 60, , "Cancelled."
    grpRow = GroupRow(wb, grpNo)
    grpName = CellTxt(NmRange(wb, N_GTAB).Cells(grpRow, 2).Value)
    Set ps = GroupPiers(wb, grpNo, ty)
    If ps.Count = 0 Then Err.Raise vbObjectError + 31, , "Group " & grpNo & " has no pier (" & N_GROUP & " beside " & N_PIERS & ")."
    If ty <> TYPE_PILED Then Err.Raise vbObjectError + 31, , "Group " & grpNo & " is " & ty & ": only piled (" & TYPE_PILED & ") groups are built; shallow (YUZEYSEL) foundations are out of scope of this macro."
    Set grpAll = CreateObject("Scripting.Dictionary"): grpAll.CompareMode = vbTextCompare
    For k = 1 To ps.Count: grpAll(CStr(ps(k)(0))) = 1: Next k
    If ldSetup = 3 Then Set ps = CritPiers(ps)
    nPier = ps.Count
    ReDim pierNm(1 To nPier): ReDim pierIn(1 To nPier): ReDim pierNRow(1 To nPier): ReDim pierNCase(1 To nPier): ReDim rowOf(1 To nPier)
    For k = 1 To nPier
        pierNm(k) = ps(k)(0): rowOf(k) = ps(k)(1)
    Next k
    t = NmRange(wb, N_PIERS).Value
    kol = NmRange(wb, N_KOLON).Value
    If UBound(t, 2) < COL_PD Then Err.Raise vbObjectError + 32, , N_PIERS & " must be " & COL_PD & " columns wide."
    ' F5: section, size, wall, column count and spacing, and the footing columns equal for every pier of the group
    ref = PierSig(t, kol, rowOf(1))
    For k = 2 To nPier
        s = PierSig(t, kol, rowOf(k))
        If s <> ref Then diff = diff & IIf(diff = "", "", ", ") & pierNm(k) & " (" & s & ")"
    Next k
    If diff <> "" Then Err.Raise vbObjectError + 33, , "The piers of group " & grpNo & " differ in section, size, wall, column count / spacing or footing (pier table columns 3-6, 8-11, " & N_KOLON & "): " & _
        pierNm(1) & " (" & ref & ") against " & diff & ". One model serves every pier of a group only when these are equal."
    i = rowOf(1)
    secTyp = Fold(CellTxt(t(i, COL_SEC)))
    cEn = NumOr0(t(i, COL_EN)): cBoy = NumOr0(t(i, COL_BOY)): cT = NumOr0(t(i, COL_T))
    nCol = ColCount(kol, i): sCol = 0
    If nCol > 1 Then sCol = NumOr0(kol(i, 2))
    If nCol > 1 And sCol <= 0 Then Err.Raise vbObjectError + 34, , "Pier " & pierNm(1) & " has " & nCol & " columns but no Kolon Araligi (" & N_KOLON & " column 2)."
    Select Case secTyp
        Case "KUTU"
            If cEn <= 0 Or cBoy <= 0 Or cT <= 0 Then Err.Raise vbObjectError + 34, , "KUTU pier " & pierNm(1) & ": En, Boy and Kalinlik must be > 0."
            If 2 * cT >= Min2(cEn, cBoy) - EPS Then Err.Raise vbObjectError + 34, , "KUTU pier " & pierNm(1) & ": wall " & JN(cT) & " m leaves no hole in " & JN(cEn) & " x " & JN(cBoy) & " m."
            hollow = True
        Case "DIKDORTGEN"
            If cEn <= 0 Or cBoy <= 0 Then Err.Raise vbObjectError + 34, , "DIKDORTGEN pier " & pierNm(1) & ": En and Boy must be > 0."
            hollow = False
        Case "DAIRESEL"
            If cEn <= 0 Then Err.Raise vbObjectError + 34, , "DAIRESEL pier " & pierNm(1) & ": the diameter (column 4) must be > 0."
            cBoy = cEn
            ' plan F4: with a wall t also the inner circle (MIDAS_KOPRU builds DAIRESEL as a solid SR section)
            hollow = (cT > EPS)
            ' owner 2026-11-30: only the solid round column is built for now; the hollow one is coded but not tested
            If hollow Then Err.Raise vbObjectError + 35, , "DAIRESEL pier " & pierNm(1) & " has a wall (Kalinlik " & JN(cT) & " m): a hollow round column is not built yet (solid round, OVAL, KUTU and DIKDORTGEN only)."
        Case "OVAL"
            If cEn <= 0 Or cBoy <= 0 Then Err.Raise vbObjectError + 34, , "OVAL pier " & pierNm(1) & ": En and Boy must be > 0."
            hollow = False   ' solid, round ends on the longer side (MIDAS_KOPRU builds OVAL as the solid STRK section)
        Case Else
            Err.Raise vbObjectError + 35, , "Section type '" & CellTxt(t(i, COL_SEC)) & "' of group " & grpNo & " is not built (KUTU, DIKDORTGEN, DAIRESEL, OVAL only; ALTIGEN and 2 KUTU are not built by MIDAS_KOPRU either)."
    End Select
    tFt = Num(t(i, COL_H), N_PIERS & " column 8 (footing h) of " & pierNm(1))
    fLy = Num(t(i, COL_FEN), N_PIERS & " column 9 (footing En) of " & pierNm(1))
    fLx = Num(t(i, COL_FBOY), N_PIERS & " column 10 (footing Boy) of " & pierNm(1))
    pDia = Num(t(i, COL_PD), N_PIERS & " column 11 (pile diameter) of " & pierNm(1))
    If tFt <= 0 Or fLx <= 0 Or fLy <= 0 Or pDia <= 0 Then Err.Raise vbObjectError + 36, , "Footing h, En, Boy and the pile diameter of group " & grpNo & " must be > 0."
    ' group row inputs (owner 2026-11-30, plan 4)
    a = GrpVal(wb, "T_KAZIK_ADET_X"): b = GrpVal(wb, "T_KAZIK_ADET_Y")
    If a < 1 Or b < 1 Or a <> Int(a) Or b <> Int(b) Then Err.Raise vbObjectError + 36, , "T_KAZIK_ADET_X / _Y of group " & grpNo & " must be whole numbers >= 1 (" & JN(a) & " / " & JN(b) & ")."
    nPx = CLng(a): nPy = CLng(b)
    sPx = GrpVal(wb, "T_KAZIK_ARALIK_X"): sPy = GrpVal(wb, "T_KAZIK_ARALIK_Y")
    If (nPx > 1 And sPx <= 0) Or (nPy > 1 And sPy <= 0) Then Err.Raise vbObjectError + 36, , "T_KAZIK_ARALIK_X / _Y of group " & grpNo & " must be > 0."
    lPile = GrpVal(wb, "T_KAZIK_BOY"): dzPile = GrpVal(wb, "T_KAZIK_ELEMAN")
    meshM = ModelMesh(GrpVal(wb, "T_AG_BOYU")): fPile = GrpVal(wb, "T_RIJITLIK_KAZIK"): hFill = GrpVal(wb, "T_DOLGU_YUKSEKLIK")
    If lPile <= 0 Or dzPile <= 0 Then Err.Raise vbObjectError + 36, , "T_KAZIK_BOY and T_KAZIK_ELEMAN of group " & grpNo & " must be > 0."
    grpL = lPile: lPile = ModelLength(wb, rowOf)   ' pile length per pier (2026-12-18a)
    If meshM < 0.1 Then Err.Raise vbObjectError + 36, , "The mesh size " & JN(meshM) & " m of group " & grpNo & " (window field Temel ag boyu, else T_AG_BOYU) is too small (0.1 m at least)."
    If fPile <= 0 Then Err.Raise vbObjectError + 36, , "T_RIJITLIK_KAZIK of group " & grpNo & " must be > 0."
    If hFill < 0 Then Err.Raise vbObjectError + 36, , "T_DOLGU_YUKSEKLIK of group " & grpNo & " must be >= 0."
    ' pile springs (py-springs-plan 4): sets of this model; kh layers and tip kv from the EK-2 spring group (2026-12-14a)
    ' when a set uses them, else read for the comparison only; the p-y band of EK-2 for gates 2-4; EK-2 opened once
    SetSprings
    ReadEk2 wb
    ReadFactors wb
    gFill = NV("T_BIRIM_AGIRLIK_DOLGU")
    If gFill <= 0 And hFill > 0 Then Err.Raise vbObjectError + 36, , "T_BIRIM_AGIRLIK_DOLGU must be > 0."
    Set r = NmRange(wb, "G_DIGER_BETONLAR")
    clsConc = Trim$(CStr(r.Cells(1, 1).Value))
    eConc = Num(r.Cells(1, 2).Value, "G_DIGER_BETONLAR E (MPa)") * 1000#
    denConc = NV("G_BIRIM_AGIRLIK_BETONARME")
    projName = NSOr("G_PROJE_ADI"): clientName = NSOr("G_IDARE_ADI"): bridgeName = NSOr("G_KOPRU_ADI")
    ReadCases
End Sub

' pile length of the model (owner 2026-12-18 'Pile length per pier'): pierLen(k) = the own T_KAZIK_BOY_AYAK of pier k
' (row rowOf(k) of the pier table; empty or no such name = the group's grpL); one length among the piers = that one
' (setup 3: the picked pier's); setups 1 / 2 with differing lengths: asked in the window, the argument pileLen in the
' scripted entries (must be one of them), else a stop; lenNote = the text of the summary (empty when no pier has its own)
Private Function ModelLength(wb As Workbook, rowOf() As Long) As Double
    Dim pl As Variant, hasPl As Boolean, k As Long, i As Long, j As Long, v As Variant, own As Boolean, w As String
    Dim dl() As Double, dp() As String, nD As Long, lst As String, items() As String, other As String
    lenNote = ""
    ReDim pierLen(1 To nPier): ReDim dl(1 To nPier): ReDim dp(1 To nPier)
    hasPl = Not WbName(wb, N_PLEN) Is Nothing
    If hasPl Then pl = NmRange(wb, N_PLEN).Value
    For k = 1 To nPier
        pierLen(k) = grpL
        If hasPl Then
            v = Empty
            If IsArray(pl) Then
                If rowOf(k) <= UBound(pl, 1) Then v = pl(rowOf(k), 1)
            ElseIf rowOf(k) = 1 Then
                v = pl
            End If
            w = "Pier " & pierNm(k) & ": its own pile length (" & N_PLEN & ")"
            If IsError(v) Then Err.Raise vbObjectError + 36, , w & " is an error value."
            If CellTxt(v) <> "" Then
                If Not IsNumeric(v) Then Err.Raise vbObjectError + 36, , w & " '" & CellTxt(v) & "' is not a number: give a length > 0 or leave it empty (= the group's T_KAZIK_BOY)."
                If CDbl(v) <= 0 Then Err.Raise vbObjectError + 36, , w & " " & JN(CDbl(v)) & " must be > 0, or empty (= the group's T_KAZIK_BOY)."
                pierLen(k) = CDbl(v): own = True
            End If
        End If
        j = 0
        For i = 1 To nD
            If Abs(dl(i) - pierLen(k)) <= EPS Then j = i: Exit For
        Next i
        If j = 0 Then nD = nD + 1: j = nD: dl(j) = pierLen(k)
        dp(j) = dp(j) & IIf(dp(j) = "", "", ", ") & pierNm(k)
    Next k
    If Not own Then ModelLength = grpL: Exit Function
    For i = 1 To nD
        lst = lst & IIf(lst = "", "", "; ") & JN(dl(i)) & " m: " & dp(i)
    Next i
    If nD = 1 Then
        ModelLength = dl(1)
        lenNote = " (" & N_PLEN & " " & lst & "; group " & JN(grpL) & " m)"
        Exit Function
    End If
    j = 0
    If pileLenArg > 0 Then
        For i = 1 To nD
            If Abs(dl(i) - pileLenArg) <= EPS Then j = i
        Next i
        If j = 0 Then Err.Raise vbObjectError + 30, , "Pile length " & JN(pileLenArg) & " m (argument pileLen) is not one of the pile lengths of group " & grpNo & " (" & lst & ")."
    ElseIf askUser Then
        ReDim items(0 To nD - 1)
        For i = 1 To nD
            items(i - 1) = JN(dl(i)) & " m (" & dp(i) & ")"
        Next i
        j = UiChoice(U("Grup ") & grpNo & U(" ayaklar\u0131n\u0131n kaz\u0131k boylar\u0131 farkl\u0131. Modelde hangi kaz\u0131k boyu kullan\u0131ls\u0131n? (Her ayak kendi boyuyla: Y\u00FCk kurgusu Kritik ayak.)"), items, MSG_TITLE, 1)
        If j < 1 Or j > nD Then Err.Raise vbObjectError + 60, , "Cancelled."
    Else
        Err.Raise vbObjectError + 30, , "The piers of group " & grpNo & " differ in pile length (" & lst & "): load setup " & ldSetup & " puts them on one model, so give the length as the argument pileLen, or build each pier with load setup 3."
    End If
    ModelLength = dl(j)
    For i = 1 To nD
        If i <> j Then other = other & IIf(other = "", "", "; ") & dp(i) & " (own " & JN(dl(i)) & " m)"
    Next i
    lenNote = " (picked of " & lst & ")"
    Warn "Group " & grpNo & ": the model is built with piles of " & JN(dl(j)) & " m; these piers have another own length: " & other & "."
End Function

' mesh size of the footing (owner 2026-12-29): meshTxt = the window field 'Temel ag boyu (m)' or the argument meshSize; empty =
' the window asks with the group's T_AG_BOYU (grpM) as the proposed value, a scripted run takes T_AG_BOYU
Private Function ModelMesh(ByVal grpM As Double) As Double
    Dim t As String, v As Variant
    meshNote = ""
    t = Replace(Trim$(meshTxt), ",", ".")
    If t <> "" Then
        If Not IsNumeric(Replace(t, ".", "0")) Or Len(t) - Len(Replace(t, ".", "")) > 1 Or Val(t) <= 0 Then Err.Raise vbObjectError + 36, , "Temel ag boyu '" & meshTxt & "' is not a number > 0 (m): type a mesh size or leave the field empty."
        ModelMesh = Val(t)
    ElseIf askUser Then
        v = UiInput(U("Grup ") & grpNo & U(" temel modelinin a\u011F boyu (m)? \u00D6neri: grubun T_AG_BOYU de\u011Feri."), MSG_TITLE, JN(grpM), True)
        If VarType(v) = vbBoolean Then Err.Raise vbObjectError + 60, , "Cancelled."
        ModelMesh = CDbl(v)
    Else
        ModelMesh = grpM
    End If
    If Abs(ModelMesh - grpM) > EPS Then meshNote = " (T_AG_BOYU of the group: " & JN(grpM) & " m)"
End Function

' setup 3 (Kritik ayak): the one pier of the group to build; picked in the window, given by the scripted entries
Private Function CritPiers(ps As Collection) As Collection
    Dim items() As String, k As Long, i As Long, lst As String
    ReDim items(0 To ps.Count - 1)
    For k = 1 To ps.Count
        items(k - 1) = CStr(ps(k)(0))
        lst = lst & IIf(lst = "", "", ", ") & ps(k)(0)
    Next k
    If critPier = "" Then
        If Not askUser Then Err.Raise vbObjectError + 30, , "Load setup 3 (Kritik ayak) needs the pier as the last argument (group " & grpNo & ": " & lst & ")."
        i = UiChoice(U("Kritik ayak: grup ") & grpNo & U(" i\u00E7in hangi aya\u011F\u0131n y\u00FCkleri kurulsun?"), items, MSG_TITLE, 1)
        If i < 1 Or i > ps.Count Then Err.Raise vbObjectError + 60, , "Cancelled."
        critPier = CStr(ps(i)(0))
    End If
    Set CritPiers = New Collection
    For k = 1 To ps.Count
        If StrComp(CStr(ps(k)(0)), critPier, vbTextCompare) = 0 Then CritPiers.Add ps(k): critPier = CStr(ps(k)(0)): Exit Function
    Next k
    Err.Raise vbObjectError + 30, , "Pier " & critPier & " is not in group " & grpNo & " (piers: " & lst & "); Kritik ayak builds a pier of the group only."
End Function

' one text of the values that must be equal in a group (F5 + footing columns 8-11)
Private Function PierSig(t As Variant, kol As Variant, ByVal i As Long) As String
    Dim nc As Long, sc As Double
    nc = ColCount(kol, i)
    If nc > 1 Then sc = NumOr0(kol(i, 2))
    PierSig = Fold(CellTxt(t(i, COL_SEC))) & " " & JN(NumOr0(t(i, COL_EN))) & " x " & JN(NumOr0(t(i, COL_BOY))) & " t " & JN(NumOr0(t(i, COL_T))) & _
        ", " & nc & " column(s)" & IIf(nc > 1, " at " & JN(sc), "") & "; footing " & CellTxt(t(i, COL_H)) & " / " & CellTxt(t(i, COL_FEN)) & " / " & CellTxt(t(i, COL_FBOY)) & ", D " & CellTxt(t(i, COL_PD))
End Function

' Kolon Sayisi of pier-table row i; empty or text = one column
Private Function ColCount(kol As Variant, ByVal i As Long) As Long
    Dim v As Variant
    ColCount = 1
    If i > UBound(kol, 1) Then Exit Function
    v = kol(i, 1)
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or Not IsNumeric(v) Then Exit Function
    If CDbl(v) < 1 Or CDbl(v) <> Int(CDbl(v)) Then Err.Raise vbObjectError + 34, , N_KOLON & " row " & i & ": Kolon Sayisi '" & CStr(v) & "' is not a whole number >= 1."
    ColCount = CLng(v)
End Function

' value of a group-row input: the cell of name nm on the sheet row of the group's row in T_GRUP_TABLO (plan 4: rows
' 20-39 = the rows of T_GRUP_TABLO); a missing name, a name that does not cover that row or an empty cell stops
Private Function GrpVal(wb As Workbook, ByVal nm As String) As Double
    GrpVal = Num(GrpCell(wb, nm, 1).Value, nm & " (group " & grpNo & ")")
End Function

Private Function GrpCell(wb As Workbook, ByVal nm As String, ByVal col As Long) As Range
    Dim r As Range, g As Range, ix As Long
    Set g = NmRange(wb, N_GTAB)
    Set r = NmRange(wb, nm)
    If r.Worksheet.Name <> g.Worksheet.Name Then Err.Raise vbObjectError + 37, , "Name " & nm & " is not on the sheet of " & N_GTAB & " (" & g.Worksheet.Name & ")."
    ix = g.Row + grpRow - 1 - r.Row + 1
    If ix < 1 Or ix > r.Rows.Count Then Err.Raise vbObjectError + 37, , "Name " & nm & " does not cover the row of group " & grpNo & " in " & N_GTAB & "."
    If col > r.Columns.Count Then Err.Raise vbObjectError + 37, , "Name " & nm & " must be at least " & col & " columns wide."
    Set GrpCell = r.Cells(ix, col)
End Function

' kh layers and pile tip kv of this group's spring group in EK-2 (2026-12-14a, ek2-spring-groups-plan 3.7): YAY_GRUP block
' of the number in KIN_YAY_GRUBU on the group's KIN_GRUP_TABLO row; rows 6-13 (Alt = bottom depth from the pile head, kh),
' empty row = no layer, as T_ZEMIN_TABAKA was; tip kv row 6, column +7
Private Sub ReadSpringGroup(ek As Workbook)
    Dim nm As Name, tb As Range, mp As Range, hdr As Range, ws As Worksheet, v As Variant, c As Long, cLast As Long
    Dim i As Long, d As Variant, k As Variant, wh As String
    ygNo = 0: ygCol = 0: ygShName = "": nLay = 0: kvTip = 0
    ' row of this group in KIN_GRUP_TABLO (Kaynak 8'8, Kaynak grup no = grpNo); sets ek2Row
    ek2No = Ek2GroupNo(ek)
    Set nm = WbName(ek, EK2_MAP)
    If nm Is Nothing Then Err.Raise vbObjectError + 72, , ek.Name & " has no spring group map (workbook name " & EK2_MAP & ", INPUT column V 'Yay grubu'): install the EK-2 spring groups (EK2_YAY) first."
    On Error Resume Next
    Set mp = nm.RefersToRange
    On Error GoTo 0
    If mp Is Nothing Then Err.Raise vbObjectError + 72, , "The name " & EK2_MAP & " of " & ek.Name & " does not point at a range."
    Set tb = WbName(ek, EK2_TABLE).RefersToRange
    i = tb.Row + ek2Row - 1 - mp.Row + 1
    If mp.Worksheet.Name <> tb.Worksheet.Name Or i < 1 Or i > mp.Rows.Count Then Err.Raise vbObjectError + 72, , EK2_MAP & " of " & ek.Name & " does not cover the row of EK-2 No " & ek2No & " in " & EK2_TABLE & "."
    v = mp.Cells(i, 1).Value
    wh = "EK-2 " & ek.Name & " " & mp.Worksheet.Name & "!" & mp.Cells(i, 1).Address(False, False) & " (Yay grubu of No " & ek2No & ", 8'8 group " & grpNo & ")"
    If IsError(v) Then Err.Raise vbObjectError + 72, , wh & " holds an error value: type its spring group number."
    If CellTxt(v) = "" Then Err.Raise vbObjectError + 72, , wh & " is empty: type the spring group number of this foundation group in EK-2."
    If Not IsNumeric(v) Then Err.Raise vbObjectError + 72, , wh & " = '" & CellTxt(v) & "' is not a spring group number (a whole number >= 1)."
    If CDbl(v) < 1 Or CDbl(v) <> Int(CDbl(v)) Then Err.Raise vbObjectError + 72, , wh & " = " & JN(CDbl(v)) & " is not a spring group number (a whole number >= 1)."
    ygNo = CLng(v)
    ' block of that spring group: key in YAY_GRUP row 2 (M_YAY_GRUP), blocks every 11 columns from A
    Set nm = WbName(ek, N_YG)
    If nm Is Nothing Then Err.Raise vbObjectError + 72, , ek.Name & " has no spring group sheet (workbook name " & N_YG & ", sheet YAY_GRUP): install the EK-2 spring groups (EK2_YAY) first."
    On Error Resume Next
    Set hdr = nm.RefersToRange
    On Error GoTo 0
    If hdr Is Nothing Then Err.Raise vbObjectError + 72, , "The name " & N_YG & " of " & ek.Name & " does not point at a range."
    Set ws = hdr.Worksheet: ygShName = "[" & ek.Name & "]" & ws.Name
    cLast = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    For c = 1 To cLast Step YG_BW
        v = ws.Cells(hdr.Row, c).Value
        If VarType(v) = vbDouble Or VarType(v) = vbLong Or VarType(v) = vbInteger Or VarType(v) = vbCurrency Then
            If CDbl(v) = ygNo Then ygCol = c: Exit For
        End If
    Next c
    If ygCol = 0 Then Err.Raise vbObjectError + 72, , "The sheet " & ygShName & " has no block for spring group " & ygNo & " (no " & ygNo & " in row " & hdr.Row & "), named by " & wh & ": add the block in EK-2 or fix the Yay grubu."
    wh = "EK-2 spring group " & ygNo & " (" & ygShName & ", 8'8 group " & grpNo & ")"
    ' kh layers
    ReDim layD(1 To YG_NKH): ReDim layK(1 To YG_NKH)
    For i = 1 To YG_NKH
        d = ws.Cells(YG_L1 + (i - 1) Mod 8, ygCol + 1 + 8 * ((i - 1) \ 8)).Value: k = ws.Cells(YG_L1 + (i - 1) Mod 8, ygCol + 2 + 8 * ((i - 1) \ 8)).Value
        If IsError(d) Or IsError(k) Then Err.Raise vbObjectError + 38, , wh & " kh layer " & i & " (row " & YG_L1 + (i - 1) Mod 8 & "): error value."
        If CellTxt(d) = "" And CellTxt(k) = "" Then
            ' empty row = no layer
        ElseIf NumOr0(d) > 0 And NumOr0(k) > 0 Then
            nLay = nLay + 1: layD(nLay) = CDbl(d): layK(nLay) = CDbl(k)
            If nLay > 1 Then
                If layD(nLay) <= layD(nLay - 1) Then Err.Raise vbObjectError + 38, , wh & ": kh layer bottoms (Alt) must increase (layer " & i & ", row " & YG_L1 + (i - 1) Mod 8 & ")."
            End If
        Else
            Err.Raise vbObjectError + 38, , wh & " kh layer " & i & " (row " & YG_L1 + (i - 1) Mod 8 & "): Alt and kh must both be numbers > 0 (or both empty); found '" & CellTxt(d) & "' / '" & CellTxt(k) & "'."
        End If
    Next i
    If nLay = 0 Then Err.Raise vbObjectError + 38, , wh & " holds no kh layer (rows " & YG_L1 & "-" & YG_L1 + 7 & ": Alt and kh > 0)."
    ' pile tip kv
    v = ws.Cells(YG_KV_ROW, ygCol + YG_KV_COL).Value
    kvTip = Num(v, wh & " pile tip kv (" & ws.Cells(YG_KV_ROW, ygCol + YG_KV_COL).Address(False, False) & ")")
    If kvTip < 0 Then Err.Raise vbObjectError + 36, , wh & " pile tip kv must be >= 0."
    If layD(nLay) < lPile - EPS Then Warn "Soil layers of group " & grpNo & " (EK-2 spring group " & ygNo & ") end at " & JN(layD(nLay)) & " m, the piles at " & JN(lPile) & " m: the last kh (" & JN(layK(nLay)) & ") is used below."
End Sub

' T_YUK_KATSAYI (owner Q2): 2 rows (DC, EV) x 6 columns (Servis, STR Maks, STR-4 Maks, STR Min, TKDY, H-TKDY), as typed
Private Sub ReadFactors(wb As Workbook)
    Dim r As Range, i As Long, j As Long, lb As String
    Set r = NmRange(wb, "T_YUK_KATSAYI")
    If r.Rows.Count <> 2 Or r.Columns.Count <> 6 Then Err.Raise vbObjectError + 39, , "T_YUK_KATSAYI must be 2 rows (DC, EV) x 6 columns (Servis, STR Maks, STR-4 Maks, STR Min, TKDY, H-TKDY)."
    For i = 1 To 2
        For j = 1 To 6
            facT(i, j) = Num(r.Cells(i, j).Value, "T_YUK_KATSAYI " & Choose(i, "DC", "EV") & " " & ClassName(j))
        Next j
        If r.Column > 1 Then
            lb = UCase$(CellTxt(r.Cells(i, 0).Value))
            If lb <> Choose(i, "DC", "EV") Then Warn "T_YUK_KATSAYI row " & i & " is labelled '" & lb & "'; it is read as " & Choose(i, "DC", "EV") & " (rows are fixed)."
        End If
    Next i
End Sub

Private Function ClassName(ByVal c As Long) As String
    Select Case c
        Case C_SER: ClassName = "Servis"
        Case C_STRMAX: ClassName = "STR Maks"
        Case C_STR4MAX: ClassName = "STR-4 Maks"
        Case C_STRMIN: ClassName = "STR Min"
        Case C_TKDY: ClassName = "TKDY"
        Case C_HTKDY: ClassName = "H-TKDY"
        Case Else: ClassName = "?"
    End Select
End Function

' ---- cases (F10, F11, F16, F19) ----
Private Sub ReadCases()
    Dim ds As Worksheet, r As Range, v As Variant, i As Long, k As Long, pr As String, comb As String, en As String
    Dim pIdx As Object, per() As Object, ord() As Collection, it As Variant, nOther As Long, otherL As Object, nEnd As Long, nBad As Long
    Dim c As Long, cb As Variant, rowsC As Collection, j As Long, cls As Long, seis As Boolean, tot As Long, nm As String
    Dim elems As Object, srt As Variant, colOf As Object, fv(1 To 6) As Double, elem As Double, seen As Object, filled() As Boolean, noRows As String
    Set ds = GroupDataSheet(ThisWorkbook, grpNo)
    dsName = ds.Name
    nCritOut = 0
    Set r = SheetRangeOpt(ds, M_BASE)
    If r Is Nothing Then Err.Raise vbObjectError + 40, , "The data sheet '" & ds.Name & "' has no sheet-level name " & M_BASE & ": apply the data template or let Temel grubu sayfalari make it again."
    If r.Columns.Count < 10 Then Err.Raise vbObjectError + 40, , ds.Name & ": " & M_BASE & " must be 10 columns wide (pier, combination, element, end, Pu, My, Mz, Vy, Vz, T)."
    v = r.Value
    Set pIdx = CreateObject("Scripting.Dictionary"): pIdx.CompareMode = vbTextCompare
    Set otherL = CreateObject("Scripting.Dictionary"): otherL.CompareMode = vbTextCompare
    For k = 1 To nPier: pIdx(pierNm(k)) = k: Next k
    ReDim per(1 To nPier): ReDim ord(1 To nPier)
    For k = 1 To nPier
        Set per(k) = CreateObject("Scripting.Dictionary"): Set ord(k) = New Collection
    Next k
    For i = 1 To UBound(v, 1)
        pr = CellTxt(v(i, 1))
        If Len(pr) = 0 Then GoTo NextRow
        If Not pIdx.Exists(pr) Then
            If grpAll.Exists(pr) Then
                nCritOut = nCritOut + 1     ' setup 3: another pier of the group
            Else
                nOther = nOther + 1: otherL(pr) = 1
            End If
            GoTo NextRow
        End If
        k = pIdx(pr)
        pierNRow(k) = pierNRow(k) + 1
        en = UCase$(CellTxt(v(i, 4)))
        If en <> BASE_END Then nEnd = nEnd + 1: GoTo NextRow
        comb = CellTxt(v(i, 2))
        If Len(comb) = 0 Then nBad = nBad + 1: GoTo NextRow
        elem = NumOr0(v(i, 3))
        For j = 1 To 6
            fv(j) = Num(v(i, 4 + j), ds.Name & " " & M_BASE & " row " & i & " (" & pr & ", " & comb & ")")
        Next j
        If Not per(k).Exists(comb) Then
            per(k).Add comb, New Collection
            ord(k).Add comb
        End If
        per(k).Item(comb).Add Array(elem, fv(1), fv(2), fv(3), fv(4), fv(5), fv(6))
NextRow:
    Next i
    If nOther > 0 Then Warn nOther & " row(s) of " & M_BASE & " belong to piers not in group " & grpNo & " (" & Join(otherL.Keys, ", ") & "); left out."
    If nEnd > 0 Then Warn nEnd & " row(s) of the group's piers are not at the end " & BASE_END & " (column base); left out."
    If nBad > 0 Then Warn nBad & " row(s) of the group's piers have no combination name; left out."
    For k = 1 To nPier: tot = tot + ord(k).Count: Next k
    If tot = 0 Then Err.Raise vbObjectError + 41, , "No pier of group " & grpNo & " has rows in " & M_BASE & " of '" & ds.Name & "': run Temel tesirleri (8'7) first."
    nCase = 0: nLeft = 0: leftL = "": nGateOut = 0
    ReDim csName(1 To tot): ReDim csComb(1 To tot): ReDim csPier(1 To tot): ReDim csCls(1 To tot): ReDim csF(1 To tot, 1 To nCol, 1 To 6)
    Set seen = CreateObject("Scripting.Dictionary"): seen.CompareMode = vbTextCompare
    For k = 1 To nPier
        If ord(k).Count = 0 Then
            pierIn(k) = False
            noRows = noRows & IIf(noRows = "", "", ", ") & pierNm(k)
            GoTo NextPier
        End If
        pierIn(k) = True
        If ord(k).Count <> ROWS_PER_PIER Then Warn "Pier " & pierNm(k) & " has " & ord(k).Count & " combinations in " & M_BASE & " (" & ROWS_PER_PIER & " expected); built as they are."
        ' columns: element numbers of the pier ascending = column 1, 2, ... (F10)
        Set elems = CreateObject("Scripting.Dictionary")
        For Each cb In ord(k)
            For Each it In per(k).Item(cb)
                elems(CStr(it(0))) = CDbl(it(0))
            Next it
        Next cb
        If elems.Count <> nCol Then Err.Raise vbObjectError + 42, , "Pier " & pierNm(k) & " has rows of " & elems.Count & " element(s) (" & Join(elems.Keys, ", ") & ") in " & M_BASE & ", but " & nCol & " column(s) in " & N_KOLON & "."
        srt = SortedDoubles(elems.Items)
        Set colOf = CreateObject("Scripting.Dictionary")
        For c = 1 To nCol: colOf(CStr(srt(c))) = c: Next c
        For Each cb In ord(k)
            comb = CStr(cb)
            Set rowsC = per(k).Item(comb)
            If rowsC.Count <> nCol Then Err.Raise vbObjectError + 42, , "Pier " & pierNm(k) & ", combination " & comb & ": " & rowsC.Count & " row(s) for " & nCol & " column(s)."
            cls = ClassOf(comb)
            If cls = 0 Then
                nLeft = nLeft + 1
                leftL = leftL & IIf(leftL = "", "", ", ") & comb & " (" & pierNm(k) & ")"
                GoTo NextComb
            End If
            seis = IsSeismicRow(comb)
            If (mdlKind = 2 And seis) Or (mdlKind = 3 And Not seis) Then nGateOut = nGateOut + 1: GoTo NextComb
            nm = CaseName(comb, pierNm(k))
            If seen.Exists(nm) Then Err.Raise vbObjectError + 43, , "Load case name " & nm & " comes twice (pier " & pierNm(k) & ")."
            If Right$(nm, 1) = ")" Then Err.Raise vbObjectError + 43, , "Load case name " & nm & " ends with ')': the reader would cut it."
            seen(nm) = 1
            nCase = nCase + 1
            csName(nCase) = nm: csComb(nCase) = comb: csPier(nCase) = k: csCls(nCase) = cls
            ReDim filled(1 To nCol)
            For Each it In rowsC
                c = colOf(CStr(it(0)))
                If filled(c) Then Err.Raise vbObjectError + 42, , "Pier " & pierNm(k) & ", combination " & comb & ": element " & it(0) & " twice."
                filled(c) = True
                For j = 1 To 6: csF(nCase, c, j) = it(j): Next j
            Next it
            pierNCase(k) = pierNCase(k) + 1
NextComb:
        Next cb
NextPier:
    Next k
    If noRows <> "" Then Warn "Pier(s) without rows in " & M_BASE & " of '" & ds.Name & "', left out of the model: " & noRows & " (the reader lists them as 'eksik')."
    If nLeft > 0 Then Warn nLeft & " combination row(s) of an unknown class left out (name must start Servis, STR- with Maks or Min, TKDY- or H-TKDY-): " & leftL
    If nCase = 0 Then Err.Raise vbObjectError + 44, , "No load case for the " & ModelName() & " model of group " & grpNo & " (" & nGateOut & " row(s) left out by the model choice, " & nLeft & " of an unknown class)."
End Sub

' THE ONE PLACE of the load case name (F10, R5): '<combination>_<pier>', e.g. 'STR-1-Maks.(max)_' + pier. The pier is a
' whole word at the end, so the GSD reader's row name is '<case>_<elem>_<I|J>'. NAME_BRACKETS = False gives the bracket-free
' fallback ('...-max_' + pier) if Civil NX refuses brackets inside a case name (M1).
Private Function CaseName(ByVal comb As String, ByVal pier As String) As String
    Dim c As String
    c = comb
    If Not NAME_BRACKETS Then c = Replace(Replace(c, "(max)", "-max"), "(min)", "-min")
    CaseName = c & "_" & pier
End Function

' setup 2: the load case of row m holds its column forces only and carries CaseName + A_SFX; the add combination carries
' CaseName (= csName). Setups 1 and 3: the load case carries CaseName.
Private Function LcName(ByVal m As Long) As String
    LcName = csName(m)
    If ldSetup = 2 Then LcName = csName(m) & A_SFX
End Function

' setup 2 shared cases: DC / EV on ST (Statik, Karma) and DC-EQ / EV-EQ on EQ (Deprem, Karma); EV only with a fill load
Private Sub SetShared()
    Dim e As Long, d As Long
    nShared = 0
    If ldSetup <> 2 Then Exit Sub
    For e = 0 To 1
        If (e = 0 And mdlKind <> 3) Or (e = 1 And mdlKind <> 2) Then
            For d = 1 To 0 Step -1
                If d = 1 Or (nFillPl > 0 And Abs(hFill * gFill) > EPS) Then
                    nShared = nShared + 1
                    shNm(nShared) = IIf(d = 1, "DC", "EV") & IIf(e = 1, "-EQ", ""): shEQ(nShared) = (e = 1): shDC(nShared) = (d = 1)
                End If
            Next d
        End If
    Next e
End Sub

' name of the shared case of kind dc (True DC, False EV) on the set eq; "" when it is not in the model
Private Function ShName(ByVal dc As Boolean, ByVal eq As Boolean) As String
    Dim i As Long
    For i = 1 To nShared
        If shDC(i) = dc And shEQ(i) = eq Then ShName = shNm(i): Exit Function
    Next i
End Function

Private Function SetupName() As String
    SetupName = Choose(ldSetup, "1 all piers, own fill", "2 all piers, shared fill", "3 critical pier " & critPier)
End Function

' class of a combination name (F11) after cutting a trailing (max) / (min); 0 = unknown (left out, warned)
Private Function ClassOf(ByVal comb As String) As Long
    Dim b As String, ub As String, hasMax As Boolean, hasMin As Boolean
    b = comb
    If LCase$(Right$(b, 5)) = "(max)" Or LCase$(Right$(b, 5)) = "(min)" Then b = Left$(b, Len(b) - 5)
    ub = UCase$(b)
    If Left$(b, 7) = "H-TKDY-" Then
        ClassOf = C_HTKDY
    ElseIf Left$(b, 5) = "TKDY-" Then
        ClassOf = C_TKDY
    ElseIf Left$(ub, 6) = "SERVIS" Then
        ClassOf = C_SER
    ElseIf Left$(ub, 4) = "STR-" Then
        hasMax = (InStr(ub, "MAKS") > 0): hasMin = (InStr(ub, "MIN") > 0)
        If hasMax And Not hasMin Then
            ClassOf = IIf(Val(Mid$(b, 5)) = 4, C_STR4MAX, C_STRMAX)
        ElseIf hasMin And Not hasMax Then
            ClassOf = C_STRMIN
        End If
    End If
End Function

' the reader's seismic test (MIDAS_KAZIK IsSeismicRow, F16): name starts TKDY- or H-TKDY-
Private Function IsSeismicRow(ByVal nm As String) As Boolean
    IsSeismicRow = (Left$(nm, 5) = "TKDY-" Or Left$(nm, 7) = "H-TKDY-")
End Function

Private Function FacDC(ByVal m As Long) As Double
    FacDC = facT(1, csCls(m))
End Function

Private Function FacEV(ByVal m As Long) As Double
    FacEV = facT(2, csCls(m))
End Function

Private Function ModelName() As String
    ModelName = Choose(IIf(mdlKind >= 1 And mdlKind <= 3, mdlKind, 1), "Karma", "Statik", "Deprem")
End Function

' F16: Karma = seismic cases on EQ; Statik = none; Deprem = all
Private Function IsSeismicCase(ByVal m As Long) As Boolean
    If mdlKind = 2 Then Exit Function
    If mdlKind = 3 Then IsSeismicCase = True: Exit Function
    IsSeismicCase = IsSeismicRow(csName(m))
End Function

' ============================================================================
'  THE ONE PLACE of the sign and axis map (plan F13 (a), L0 / M2), MEASURED 2026-11-30 (sign test L0 on the scratch model
'  L0_SIGN: two fixed-base columns as MIDAS_KOPRU builds them, I top, J base, ANGLE 0 and -20, SB H = Boy, B = En; unit
'  loads at the top; BEAMFORCE J end + REACTIONG; history 2026-11-30).
'  In:  column base forces as MIDAS_AYAK reads them and TEMEL_GRUP copies them = internal beam forces at the J end in
'       the element axes of the bridge model (Pu = -Axial, My / Vz long, Mz / Vy short, T torsion). NOT reactions.
'  Out: action of the column on the footing top, in the footing frame = the column's local frame (X = local z = along the
'       bridge (Boy), Y = local y = along the cap (En), Z up; global turned by -ANGLE, checked with ANGLE -20):
'       FX = -Vz, FY = -Vy, FZ = -Pu, MX = -Mz, MY = +My, MZ = +T (BASE_MAP).
'  Evidence: top load +X -> J Vz -1, My +10, reaction FX -1, MY -10; +Y -> Vy -1, Mz +10, reaction FY -1, MX +10;
'  +Z -> Axial +1; +MX -> Mz -1; +MY -> My +1; +MZ -> T +1. The owner's stability conversion (data sheet ER23:EX25)
'  writes Mx = My, My = Mz in its own frame; it is not used here.
' ============================================================================
Private Sub BaseToNodal(ByVal m As Long, ByVal c As Long, out() As Double)
    Static mp(1 To 6, 1 To 6) As Double, ready As Boolean
    Dim rw As Variant, i As Long, j As Long, cl As Variant
    If Not ready Then
        rw = Split(BASE_MAP, ";")
        For i = 1 To 6
            cl = Split(rw(i - 1), ",")
            For j = 1 To 6: mp(i, j) = Val(cl(j - 1)): Next j
        Next i
        ready = True
    End If
    For i = 1 To 6
        out(i) = 0
        For j = 1 To 6
            If mp(i, j) <> 0 Then out(i) = out(i) + mp(i, j) * csF(m, c, j)
        Next j
    Next i
End Sub

' seismic inertia of footing and fill (owner Q1 a, 2026-11-30: none for now). The hook stays: ax, ay in g of the body
' force record of case m (BODF FV x / y slots)
Private Sub SeisInertia(ByVal m As Long, ByRef ax As Double, ByRef ay As Double)
    ax = 0: ay = 0
End Sub

' ============================================================================
'  group handling (as MIDAS_KAZIK 2026-11-27a)
' ============================================================================
Private Function GroupMode(wb As Workbook) As Boolean
    If WbName(wb, N_GTAB) Is Nothing Then Exit Function
    GroupMode = Not SheetOf(wb, TPL_DATA) Is Nothing
End Function

' grp > 0 as given; else the active sheet's group; else (window only) picked from the piled groups; 0 = cancelled
Private Function PickGroup(wb As Workbook, ByVal grp As Long) As Long
    Dim g As Range, k As Long, items() As String, nums() As Long, n As Long, ty As String, ps As Collection, i As Long, ws As Object, wsh As Worksheet, v As Variant
    If grp > 0 Then
        GroupRow wb, grp
        PickGroup = grp
        Exit Function
    End If
    On Error Resume Next
    Set ws = wb.ActiveSheet
    On Error GoTo 0
    If Not ws Is Nothing Then
        If TypeOf ws Is Worksheet Then
            Set wsh = ws
            k = SheetGroup(wsh)
        End If
    End If
    If k >= 1 Then
        If GroupRowOpt(wb, k) > 0 Then PickGroup = k: Exit Function
    End If
    If Not askUser Then Err.Raise vbObjectError + 30, , "The active sheet is not a sheet of a foundation group: give the group number as the last argument."
    Set g = NmRange(wb, N_GTAB)
    ReDim items(0 To g.Rows.Count - 1)
    ReDim nums(1 To g.Rows.Count)
    For i = 1 To g.Rows.Count
        v = g.Cells(i, 1).Value
        If Not IsError(v) Then
            If IsNumeric(v) And Not IsEmpty(v) Then
                k = CLng(v)
                Set ps = GroupPiers(wb, k, ty)
                If ps.Count > 0 And ty = TYPE_PILED Then
                    items(n) = "Grup " & k & ": " & CellTxt(g.Cells(i, 2).Value) & " (" & ps.Count & " ayak)"
                    n = n + 1
                    nums(n) = k
                End If
            End If
        End If
    Next i
    If n = 0 Then Err.Raise vbObjectError + 30, , "No group of the pier table is piled (" & TYPE_PILED & "): nothing to build."
    ReDim Preserve items(0 To n - 1)
    i = UiChoice(U("Hangi temel grubunun modeli kurulsun? (Etkin sayfa bir temel grubunun sayfas\u0131 de\u011Fil.)"), items, MSG_TITLE, 1)
    If i >= 1 And i <= n Then PickGroup = nums(i)
End Function

' row of group k in T_GRUP_TABLO = MATCH of k in its column 1 (not a fixed row)
Private Function GroupRow(wb As Workbook, ByVal k As Long) As Long
    GroupRow = GroupRowOpt(wb, k)
    If GroupRow = 0 Then Err.Raise vbObjectError + 30, , "Group " & k & " is not in " & N_GTAB & " (column 1)."
End Function

Private Function GroupRowOpt(wb As Workbook, ByVal k As Long) As Long
    Dim g As Range, i As Long, v As Variant
    Set g = NmRange(wb, N_GTAB)
    For i = 1 To g.Rows.Count
        v = g.Cells(i, 1).Value
        If Not IsError(v) Then
            If IsNumeric(v) And Not IsEmpty(v) Then
                If CDbl(v) = k Then GroupRowOpt = i: Exit Function
            End If
        End If
    Next i
End Function

' group number of a group sheet (first cell of M_TEMEL_ZINCIR), a _Y sheet (M_TEMEL_Y_NO) or a data sheet (M_TESIR_NO)
Private Function SheetGroup(ws As Worksheet) As Long
    Dim r As Range, v As Variant
    If StrComp(Left$(ws.Name, Len(TPL_PFX)), TPL_PFX, vbTextCompare) = 0 Then Exit Function
    Set r = SheetRangeOpt(ws, M_CHAIN)
    If Not r Is Nothing Then
        v = r.Cells(1, 1).Value
        If Not IsError(v) Then
            If IsNumeric(v) And Not IsEmpty(v) Then
                If CDbl(v) = Int(CDbl(v)) And CDbl(v) >= 1 And CDbl(v) <= 100000 Then SheetGroup = CLng(v): Exit Function
            End If
        End If
    End If
    SheetGroup = NameNumber(ws, M_Y_NO)
    If SheetGroup = 0 Then SheetGroup = NameNumber(ws, M_DATA_NO)
End Function

' piers of group k in pier-table order as Array(name, table row); ty = KAZIKLI when every pier of the group is, else the
' first other Temel Tip ("?" when it cannot be read)
Private Function GroupPiers(wb As Workbook, ByVal k As Long, ByRef ty As String) As Collection
    Dim t As Variant, g As Variant, i As Long, v As Variant, p As String, tp As String, seen As Object
    t = NmRange(wb, N_PIERS).Value
    g = NmRange(wb, N_GROUP).Value
    Set seen = CreateObject("Scripting.Dictionary")
    Set GroupPiers = New Collection
    ty = ""
    For i = 1 To UBound(g, 1)
        If i > UBound(t, 1) Then Exit For
        v = g(i, 1)
        If Not IsError(v) Then
            If IsNumeric(v) And Not IsEmpty(v) Then
                If CDbl(v) = k Then
                    p = CellTxt(t(i, 1))
                    If Len(p) > 0 Then
                        If seen.Exists(UCase$(p)) Then Err.Raise vbObjectError + 30, , "Pier " & p & " is twice in group " & k & " of the pier table."
                        seen(UCase$(p)) = True
                        GroupPiers.Add Array(p, i)
                        tp = "?"
                        If UBound(t, 2) >= COL_TYPE Then tp = Fold(CellTxt(t(i, COL_TYPE)))
                        If Len(tp) = 0 Then tp = "?"
                        If tp <> TYPE_PILED Then
                            If ty = "" Or ty = TYPE_PILED Then ty = tp
                        ElseIf ty = "" Then
                            ty = TYPE_PILED
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Function

' the data sheet of group k: sheet-level M_TESIR_NO = k, never a SABLON_ sheet
Private Function GroupDataSheet(wb As Workbook, ByVal k As Long) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If StrComp(Left$(ws.Name, Len(TPL_PFX)), TPL_PFX, vbTextCompare) <> 0 Then
            If NameNumber(ws, M_DATA_NO) = k Then
                If Not GroupDataSheet Is Nothing Then Err.Raise vbObjectError + 31, , "Two data sheets hold group " & k & " (" & M_DATA_NO & "): '" & GroupDataSheet.Name & "' and '" & ws.Name & "'."
                Set GroupDataSheet = ws
            End If
        End If
    Next ws
    If GroupDataSheet Is Nothing Then Err.Raise vbObjectError + 31, , "Group " & k & " has no data sheet (sheet-level name " & M_DATA_NO & " = " & k & "): run Temel grubu sayfalari first."
End Function

Private Function EnvName(ByVal env As String, ByVal pier As String) As String
    EnvName = Replace(Replace(ENV_PIER_FMT, "<ENV>", env), "<PIER>", pier)
End Function

' ============================================================================
'  geometry and mesh
' ============================================================================
Private Sub BuildGeometry()
    Dim i As Long, j As Long, c As Long, nB As Long, a As Double, hxO As Double, hyO As Double, d As Variant, o As Variant
    Dim bLin() As Double, bPri() As Long
    zFt = tFt / 2#
    cPx = (fLx - (nPx - 1) * sPx) / 2#: cPy = (fLy - (nPy - 1) * sPy) / 2#
    If cPx < pDia / 2# - EPS Or cPy < pDia / 2# - EPS Then Err.Raise vbObjectError + 53, , "Piles of group " & grpNo & " do not fit the footing " & JN(fLx) & " x " & JN(fLy) & " m (edge distance " & JN(Round(cPx, 3)) & " / " & JN(Round(cPy, 3)) & " m < D/2 = " & JN(pDia / 2#) & ")."
    nP = nPx * nPy
    nSeg = Int(lPile / dzPile + 0.5): If nSeg < 1 Then nSeg = 1
    segL = lPile / nSeg
    ' columns (F4): centre (0, yc), inside the footing, footprints apart
    ReDim colYc(1 To nCol)
    For c = 1 To nCol: colYc(c) = (c - (nCol + 1) / 2#) * sCol: Next c
    hxO = cBoy / 2#: hyO = cEn / 2#
    If hxO > fLx / 2# + EPS Or Abs(colYc(1)) + hyO > fLy / 2# + EPS Then Err.Raise vbObjectError + 50, , "The column outline (" & JN(cEn) & " x " & JN(cBoy) & " m, " & nCol & " column(s)) does not fit the footing " & JN(fLx) & " x " & JN(fLy) & " m."
    If nCol > 1 And sCol < 2# * hyO - EPS Then Err.Raise vbObjectError + 50, , "Column footprints overlap: Kolon Araligi " & JN(sCol) & " m < column width " & JN(2# * hyO) & " m along the cap."
    ' mesh lines along X (bridge): outline first (LinesFrom takes the first two as the outline)
    nB = 0: ReDim bLin(1 To 64): ReDim bPri(1 To 64)
    PushL bLin, bPri, nB, -fLx / 2#, 2: PushL bLin, bPri, nB, fLx / 2#, 2
    For i = 0 To nPx - 1
        PushPile bLin, bPri, nB, -fLx / 2# + cPx + i * sPx
    Next i
    For Each o In ColOffsets(True)
        PushL bLin, bPri, nB, CDbl(o), 2
    Next o
    For Each o In ColHelpers(True)
        PushOffPile bLin, bPri, nB, CDbl(o), -fLx / 2# + cPx, sPx, nPx
    Next o
    LinesFrom bLin, bPri, nB, 1.1 * meshM, xL, nXL, "Footing lines along the bridge"
    ' mesh lines along Y (cap)
    nB = 0: ReDim bLin(1 To 64): ReDim bPri(1 To 64)
    PushL bLin, bPri, nB, -fLy / 2#, 2: PushL bLin, bPri, nB, fLy / 2#, 2
    For j = 0 To nPy - 1
        PushPile bLin, bPri, nB, -fLy / 2# + cPy + j * sPy
    Next j
    For c = 1 To nCol
        For Each o In ColOffsets(False)
            PushL bLin, bPri, nB, colYc(c) + CDbl(o), 2
        Next o
        For Each o In ColHelpers(False)
            PushOffPile bLin, bPri, nB, colYc(c) + CDbl(o), -fLy / 2# + cPy, sPy, nPy
        Next o
    Next c
    LinesFrom bLin, bPri, nB, 1.1 * meshM, yL, nYL, "Footing lines along the cap"
    ' ---- elements ----
    Set nodeKey = CreateObject("Scripting.Dictionary")
    Set idIdx = CreateObject("Scripting.Dictionary")
    nCnt = 0: eCnt = 0
    ReDim nId(1 To 4096): ReDim nX(1 To 4096): ReDim nY(1 To 4096): ReDim nZ(1 To 4096)
    ReDim eId(1 To 4096): ReDim eKind(1 To 4096): ReDim eMem(1 To 4096): ReDim eThk(1 To 4096): ReDim eNds(1 To 4096, 1 To 4): ReDim eNn(1 To 4096)
    ReDim eCu(1 To 4096): ReDim eCv(1 To 4096): ReDim eCz(1 To 4096): ReDim eRjt(1 To 4096): ReDim ePrj(1 To 4096): ReDim ePssf(1 To 4096)
    BuildFooting
    nPlate = eCnt: nFootN = nCnt
    If nCnt >= LOAD0 Then Err.Raise vbObjectError + 54, , "Too many plate nodes (" & nCnt & "): numbers must stay below " & LOAD0 & ". Use a larger mesh size (window field Temel ag boyu, else T_AG_BOYU)."
    ' load nodes (F9): 13000 + c at the footing top above each column centre
    For c = 1 To nCol
        AddNodeId LOAD0 + c, 0, colYc(c), zFt
    Next c
    ' linked sets (D9) and their overlap
    ReDim lkSet(1 To nCol)
    nLinkN = 0
    For c = 1 To nCol
        Set lkSet(c) = CreateObject("Scripting.Dictionary")
        For Each d In PierLinkNodes(c)
            lkSet(c)(CLng(d)) = 1
        Next d
        If lkSet(c).Count = 0 Then Err.Raise vbObjectError + 55, , "Column " & c & ": no footing node under it (mesh too coarse for the outline)."
        nLinkN = nLinkN + lkSet(c).Count
    Next c
    For c = 2 To nCol
        For Each d In lkSet(c).Keys
            For i = 1 To c - 1
                If lkSet(i).Exists(d) Then Err.Raise vbObjectError + 50, , "Column footprints overlap: footing node " & d & " is under columns " & i & " and " & c & "."
            Next i
        Next d
    Next c
    BuildPiles
    BuildFillStats
End Sub

' offsets of the column mesh lines from the column centre (F4, D9: outer and inner outline, ends of the straight part); alongX = lines across X
Private Function ColOffsets(ByVal alongX As Boolean) As Variant
    Dim h As Double, o As Double, a() As Double, n As Long
    ReDim a(1 To 8)
    Select Case secTyp
        Case "KUTU", "DIKDORTGEN"
            h = IIf(alongX, cBoy, cEn) / 2#
            PushV a, n, -h: PushV a, n, h
            If hollow Then PushV a, n, -(h - cT): PushV a, n, h - cT
        Case "DAIRESEL"
            h = cEn / 2#
            PushV a, n, -h: PushV a, n, h
            If hollow Then PushV a, n, -(h - cT): PushV a, n, h - cT
        Case "OVAL"
            h = IIf(alongX, cBoy, cEn) / 2#
            o = h - Min2(cBoy, cEn) / 2#     ' end of the straight part along the long side (plan F4: (En - Boy) / 2)
            PushV a, n, -h: PushV a, n, h
            If o > EPS Then PushV a, n, -o: PushV a, n, o
    End Select
    ReDim Preserve a(1 To n)
    ColOffsets = a
End Function

' helper lines: the 45-degree points of a round column and of the round ends of an oval one (owner 2026-12-21); none for other shapes
Private Function ColHelpers(ByVal alongX As Boolean) As Variant
    Dim r As Double, o As Double, a() As Double, n As Long
    ColHelpers = Array()
    If secTyp <> "DAIRESEL" And secTyp <> "OVAL" Then Exit Function
    ReDim a(1 To 4)
    r = Min2(cBoy, cEn) / 2#
    If secTyp = "DAIRESEL" Then r = cEn / 2# Else o = IIf(alongX, cBoy, cEn) / 2# - r
    PushV a, n, -(o + r / Sqr(2#)): PushV a, n, o + r / Sqr(2#)
    If hollow Then PushV a, n, -(r - cT) / Sqr(2#): PushV a, n, (r - cT) / Sqr(2#)
    ReDim Preserve a(1 To n)
    ColHelpers = a
End Function

' a column line that is left out when it would cut a pile square, or stand so close to its edge that the edge would move onto it
' (owner 2026-12-29: every pile is one clean square); p0, sp, np = first pile axis, spacing, number
Private Sub PushOffPile(bLin() As Double, bPri() As Long, ByRef nB As Long, ByVal v As Double, ByVal p0 As Double, ByVal sp As Double, ByVal np As Long)
    Dim i As Long
    For i = 0 To np - 1
        If Abs(v - (p0 + i * sp)) < pDia / (2# * Sqr(2#)) + 0.2 * meshM - EPS Then Exit Sub
    Next i
    PushL bLin, bPri, nB, v, 2
End Sub

' point (x, y) inside the outer (inner = False) or inner outline of column c, widened by tol (negative = narrowed)
Private Function InOutline(ByVal x As Double, ByVal y As Double, ByVal c As Long, ByVal inner As Boolean, ByVal tol As Double) As Boolean
    Dim dx As Double, dy As Double, hx As Double, hy As Double, r As Double, w As Double
    dx = Abs(x): dy = Abs(y - colYc(c))
    hx = cBoy / 2#: hy = cEn / 2#
    w = IIf(inner, cT, 0)
    Select Case secTyp
        Case "KUTU", "DIKDORTGEN"
            InOutline = (dx <= hx - w + tol) And (dy <= hy - w + tol)
        Case "DAIRESEL"
            InOutline = (Sqr(dx * dx + dy * dy) <= hy - w + tol)
        Case "OVAL"
            r = Min2(hx, hy) - w
            If hx >= hy Then
                dx = Max2(0, dx - (hx - hy))
            Else
                dy = Max2(0, dy - (hy - hx))
            End If
            InOutline = (Sqr(dx * dx + dy * dy) <= r + tol)
    End Select
End Function

' THE ONE PLACE of the link-target rule (D8, D9, F9; owner 'for now'): the footing nodes that the load node of column c
' is rigidly linked to. Hollow section = nodes on or between the outer and the inner outline (the wall ring); solid =
' every node inside the outline. The later alternative (middle node only) changes this function only.
Private Function PierLinkNodes(ByVal c As Long) As Collection
    Dim i As Long
    Set PierLinkNodes = New Collection
    For i = 1 To nFootN
        If InOutline(nX(i), nY(i), c, False, LTOL) Then
            If Not hollow Then
                PierLinkNodes.Add nId(i)
            ElseIf Not InOutline(nX(i), nY(i), c, True, -LTOL) Then
                PierLinkNodes.Add nId(i)
            End If
        End If
    Next i
End Function

' THE ONE PLACE of the fill-plate test (F13 (c)): a footing plate carries the fill when its centre is outside the OUTER
' outline of every column (a hollow column's inside carries no fill either)
Private Function FillPlate(ByVal e As Long) As Boolean
    Dim c As Long
    If eKind(e) <> 1 Or eMem(e) <> M_FOOT Then Exit Function
    For c = 1 To nCol
        If InOutline(eCu(e), eCv(e), c, False, 0) Then Exit Function
    Next c
    FillPlate = True
End Function

Private Sub BuildFillStats()
    Dim i As Long, ar As Double, ux As Double, uy As Double, uz As Double, w As Double
    nFillPl = 0: fillA = 0: fillAx = 0: fillAy = 0: wPlate = 0: wPx = 0: wPy = 0
    For i = 1 To nPlate
        PlateGeo i, ar, ux, uy, uz
        w = denConc * tFt * ar
        wPlate = wPlate + w: wPx = wPx + w * eCu(i): wPy = wPy + w * eCv(i)
        If FillPlate(i) Then
            nFillPl = nFillPl + 1
            fillA = fillA + ar: fillAx = fillAx + ar * eCu(i): fillAy = fillAy + ar * eCv(i)
        End If
    Next i
End Sub

Private Sub PushV(arr() As Double, ByRef n As Long, ByVal v As Double)
    n = n + 1
    If n > UBound(arr) Then ReDim Preserve arr(1 To 2 * UBound(arr))
    arr(n) = v
End Sub

' pile axis (priority 1) and the two lines of the square inscribed in the pile circle (priority 0)
Private Sub PushPile(arr() As Double, pri() As Long, ByRef n As Long, ByVal a As Double)
    Dim d As Double, k As Long
    d = pDia / (2# * Sqr(2#))
    For k = -1 To 1
        PushL arr, pri, n, a + k * d, IIf(k = 0, 1, 0)
    Next k
End Sub

Private Sub PushL(arr() As Double, pri() As Long, ByRef n As Long, ByVal v As Double, ByVal p As Long)
    n = n + 1
    If n > UBound(arr) Then
        ReDim Preserve arr(1 To 2 * UBound(arr)): ReDim Preserve pri(1 To 2 * UBound(pri))
    End If
    arr(n) = v: pri(n) = p
End Sub

' sorted unique lines inside [first, last of the outline], each gap in round(gap / stp) parts.
' Priority 2 = outline and columns, 1 = pile axis, 0 = pile-square line. A pile-square line closer than
' 0.2 x mesh to another line is snapped onto it (no sliver plates); two such close lines of priority
' >= 1 are both kept and reported.
Private Sub LinesFrom(bLin() As Double, bPri() As Long, ByVal nB As Long, ByVal stp As Double, out() As Double, ByRef nOut As Long, ByVal what As String)
    Dim i As Long, j As Long, t As Double, tp As Long, k As Long, lo As Double, hi As Double, w() As Double, wp() As Long, nW As Long
    Dim tol As Double, nSnap As Long, nClose As Long, mv As Double, mvMax As Double
    lo = bLin(1): hi = bLin(2)
    tol = 0.2 * meshM
    For i = 2 To nB
        t = bLin(i): tp = bPri(i): j = i - 1
        Do While j >= 1
            If bLin(j) <= t Then Exit Do
            bLin(j + 1) = bLin(j): bPri(j + 1) = bPri(j): j = j - 1
        Loop
        bLin(j + 1) = t: bPri(j + 1) = tp
    Next i
    ReDim w(1 To nB): ReDim wp(1 To nB): nW = 0
    For i = 1 To nB
        If bLin(i) >= Min2(lo, hi) - EPS And bLin(i) <= Max2(lo, hi) + EPS Then
            If nW = 0 Then
                nW = 1: w(1) = bLin(i): wp(1) = bPri(i)
            ElseIf bLin(i) - w(nW) <= 0.0001 Then
                If bPri(i) > wp(nW) Then wp(nW) = bPri(i)
            ElseIf bLin(i) - w(nW) < tol And (bPri(i) = 0 Or wp(nW) = 0) Then
                mv = bLin(i) - w(nW): If mv > mvMax Then mvMax = mv
                nSnap = nSnap + 1
                If bPri(i) > wp(nW) Then w(nW) = bLin(i): wp(nW) = bPri(i)
            Else
                If bLin(i) - w(nW) < tol Then nClose = nClose + 1
                nW = nW + 1: w(nW) = bLin(i): wp(nW) = bPri(i)
            End If
        End If
    Next i
    If nSnap > 0 Then Warn what & ": " & nSnap & " pile-square mesh line(s) closer than " & JN(tol) & " m to another line snapped onto it (largest move " & JN(Round(mvMax, 3)) & " m)."
    If nClose > 0 Then Warn what & ": " & nClose & " pair(s) of outline / pile lines closer than " & JN(tol) & " m; the narrow plates between them are kept."
    nOut = 0: ReDim out(1 To 512)
    PushV out, nOut, w(1)
    For i = 2 To nW
        k = Int((w(i) - w(i - 1)) / stp + 0.5): If k < 1 Then k = 1
        For j = 1 To k
            PushV out, nOut, w(i - 1) + (w(i) - w(i - 1)) * j / k
        Next j
    Next i
End Sub

Private Function Min2(ByVal a As Double, ByVal b As Double) As Double
    Min2 = IIf(a < b, a, b)
End Function

Private Function Max2(ByVal a As Double, ByVal b As Double) As Double
    Max2 = IIf(a > b, a, b)
End Function

Private Sub BuildFooting()
    Dim i As Long, j As Long, n(1 To 4) As Long, cu As Double, cv As Double
    For i = 1 To nXL - 1
        For j = 1 To nYL - 1
            n(1) = NodeAt(xL(i), yL(j), 0): n(2) = NodeAt(xL(i + 1), yL(j), 0)
            n(3) = NodeAt(xL(i + 1), yL(j + 1), 0): n(4) = NodeAt(xL(i), yL(j + 1), 0)
            cu = (xL(i) + xL(i + 1)) / 2#: cv = (yL(j) + yL(j + 1)) / 2#
            AddPlate M_FOOT, 1, n, 4, 0, 0, 1, cu, cv, 0
        Next j
    Next i
End Sub

' no skew in this model: tan(theta) = 0
Private Function XOf(ByVal a As Double, ByVal b As Double) As Double
    XOf = a
End Function

Private Function YOf(ByVal a As Double, ByVal b As Double) As Double
    YOf = b
End Function

Private Function NodeAt(ByVal a As Double, ByVal b As Double, ByVal z As Double) As Long
    Dim k As String, x As Double, y As Double
    x = XOf(a, b): y = YOf(a, b)
    k = KeyOf(x, y, z)
    If nodeKey.Exists(k) Then NodeAt = nodeKey(k): Exit Function
    GrowN
    nId(nCnt) = nCnt: nX(nCnt) = x: nY(nCnt) = y: nZ(nCnt) = z
    nodeKey(k) = nCnt
    NodeAt = nCnt
End Function

Private Function NodeFind(ByVal a As Double, ByVal b As Double, ByVal z As Double) As Long
    Dim k As String
    k = KeyOf(XOf(a, b), YOf(a, b), z)
    If nodeKey.Exists(k) Then NodeFind = nodeKey(k)
End Function

Private Function KeyOf(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    KeyOf = Trim$(Str$(Round(x, 4))) & "|" & Trim$(Str$(Round(y, 4))) & "|" & Trim$(Str$(Round(z, 4)))
End Function

' a node with its own number (load nodes, pile nodes)
Private Sub AddNodeId(ByVal id As Long, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    GrowN
    nId(nCnt) = id: nX(nCnt) = x: nY(nCnt) = y: nZ(nCnt) = z
    idIdx(id) = nCnt
End Sub

Private Sub GrowN()
    nCnt = nCnt + 1
    If nCnt > UBound(nX) Then
        ReDim Preserve nId(1 To 2 * UBound(nX)): ReDim Preserve nY(1 To 2 * UBound(nX)): ReDim Preserve nZ(1 To 2 * UBound(nX)): ReDim Preserve nX(1 To 2 * UBound(nX))
    End If
End Sub

Private Function NodeIdx(ByVal id As Long) As Long
    If id < LOAD0 Then NodeIdx = id: Exit Function
    If idIdx.Exists(id) Then NodeIdx = idIdx(id)
End Function

' plate with nn = 3 or 4 nodes; the node order is reversed when its normal points away from (dx, dy, dz)
Private Sub AddPlate(ByVal mem As Long, ByVal thk As Long, n() As Long, ByVal nn As Long, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, _
                     ByVal cu As Double, ByVal cv As Double, ByVal cz As Double)
    Dim ax As Double, ay As Double, az As Double, bx As Double, by As Double, bz As Double, cx As Double, cy As Double, cz2 As Double, t As Long, last As Long
    last = nn
    ax = nX(n(2)) - nX(n(1)): ay = nY(n(2)) - nY(n(1)): az = nZ(n(2)) - nZ(n(1))
    bx = nX(n(last)) - nX(n(1)): by = nY(n(last)) - nY(n(1)): bz = nZ(n(last)) - nZ(n(1))
    cx = ay * bz - az * by: cy = az * bx - ax * bz: cz2 = ax * by - ay * bx
    If cx * dx + cy * dy + cz2 * dz < 0 Then
        t = n(2): n(2) = n(last): n(last) = t
    End If
    eCnt = eCnt + 1
    GrowE
    eId(eCnt) = eCnt: eKind(eCnt) = 1: eMem(eCnt) = mem: eThk(eCnt) = thk: eNn(eCnt) = nn
    For t = 1 To 4: eNds(eCnt, t) = IIf(t <= nn, n(t), 0): Next t
    eCu(eCnt) = cu: eCv(eCnt) = cv: eCz(eCnt) = cz
End Sub

Private Sub GrowE()
    Dim m As Long, a() As Long, i As Long, j As Long
    If eCnt <= UBound(eId) Then Exit Sub
    m = 2 * UBound(eId)
    ReDim Preserve eId(1 To m): ReDim Preserve eKind(1 To m): ReDim Preserve eMem(1 To m): ReDim Preserve eThk(1 To m): ReDim Preserve eNn(1 To m)
    ReDim Preserve eCu(1 To m): ReDim Preserve eCv(1 To m): ReDim Preserve eCz(1 To m): ReDim Preserve eRjt(1 To m): ReDim Preserve ePrj(1 To m): ReDim Preserve ePssf(1 To m)
    ReDim a(1 To m, 1 To 4)
    For i = 1 To UBound(eNds, 1)
        For j = 1 To 4: a(i, j) = eNds(i, j): Next j
    Next i
    eNds = a
End Sub

' THE ONE PLACE of the pile grid and numbering (F6): pile p = nPy * i + j (i along X, j along Y), node / element
' 14000 + nP * level + p, level 0 = head at the footing mid-plane less h/2; springs kh x D x segment (full length at the
' end nodes too), tip kv x pi D^2 / 4 (F7); the head is linked to the footing node at the pile axis (F8, ELNK RIGID)
Private Sub BuildPiles()
    Dim i As Long, j As Long, s As Long, p As Long, x As Double, y As Double, m As Long, id As Long, k As Double, kz As Double, d As Double
    ReDim pileTop(0 To nP - 1): ReDim pileMaster(0 To nP - 1)
    ReDim springs(1 To nP * (nSeg + 1)): ReDim sprId(1 To nP * (nSeg + 1)): ReDim sprV(1 To nP * (nSeg + 1), 1 To 2, 1 To 3): nSpring = 0
    Erase sprSum: nSprItem = 0: pyTipWarn = False: tzTipWarn = False
    For i = 0 To nPx - 1
        For j = 0 To nPy - 1
            p = nPy * i + j
            x = -fLx / 2# + cPx + i * sPx: y = -fLy / 2# + cPy + j * sPy
            m = NodeFind(x, y, 0)
            If m = 0 Then Err.Raise vbObjectError + 56, , "Pile " & p + 1 & " is not on a footing node."
            pileMaster(p) = m
            For s = 0 To nSeg
                id = PILE0 + nP * s + p
                AddNodeId id, XOf(x, y), YOf(x, y), -zFt - s * segL
                If s = 0 Then pileTop(p) = id
                d = s * segL
                nSpring = nSpring + 1
                springs(nSpring) = QS(CStr(id)) & ":{""ITEMS"":[" & SpringItems(nSpring, id, d, s, i, j) & "]}"
                If s < nSeg Then
                    eCnt = eCnt + 1
                    GrowE
                    eId(eCnt) = id: eKind(eCnt) = 2: eMem(eCnt) = 0: eThk(eCnt) = 1: eNn(eCnt) = 2
                    eNds(eCnt, 1) = id: eNds(eCnt, 2) = id + nP: eNds(eCnt, 3) = 0: eNds(eCnt, 4) = 0
                    eCu(eCnt) = x: eCv(eCnt) = y: eCz(eCnt) = -zFt - (s + 0.5) * segL
                End If
            Next s
        Next j
    Next i
    SpringRatioCheck
    ' footing plates on each pile head (group KAZIK_RJT)
    For i = 1 To nPlate
        For p = 0 To nP - 1
            If OnPileHead(i, p) Then ePrj(i) = True: Exit For
        Next p
    Next i
End Sub

' THE ONE PLACE of the pile-head test (group KAZIK_RJT, left out of the footing pictures): footing plate e is on the head
' of pile p when, along X and along Y, it touches the pile axis or its centre is within the square inscribed in the pile
' circle (the PushPile lines). The plates of a pile are always one full rectangle: 4 plates on a plain grid, more when a
' column line or a fine mesh cuts the square; where LinesFrom snapped a square line onto a near one, the rectangle ends there
' (2026-12-29a; before, only the plates touching the pile node)
Private Function OnPileHead(ByVal e As Long, ByVal p As Long) As Boolean
    Dim j As Long, m As Long, k As Long, x1 As Double, x2 As Double, y1 As Double, y2 As Double
    m = NodeIdx(pileMaster(p)): k = NodeIdx(eNds(e, 1))
    x1 = nX(k): x2 = x1: y1 = nY(k): y2 = y1
    For j = 2 To eNn(e)
        k = NodeIdx(eNds(e, j))
        x1 = Min2(x1, nX(k)): x2 = Max2(x2, nX(k)): y1 = Min2(y1, nY(k)): y2 = Max2(y2, nY(k))
    Next j
    OnPileHead = SpanOnPile(x1 - nX(m), x2 - nX(m)) And SpanOnPile(y1 - nY(m), y2 - nY(m))
End Function

' plate edges a1 <= a2 measured from the pile axis along one direction: on the axis, or centre within the half square
Private Function SpanOnPile(ByVal a1 As Double, ByVal a2 As Double) As Boolean
    SpanOnPile = (a1 <= LTOL And a2 >= -LTOL) Or (Abs(a1 + a2) / 2# <= pDia / (2# * Sqr(2#)) + LTOL)
End Function

' lateral subgrade modulus at depth d below the pile head: first layer whose bottom is deeper
Private Function LayerK(ByVal d As Double) As Double
    Dim i As Long
    For i = 1 To nLay
        If d < layD(i) - EPS Then LayerK = layK(i): Exit Function
    Next i
    LayerK = layK(nLay)
End Function
' ============================================================================
'  pile springs (py-springs-plan 4): sets, PY sheet, items
' ============================================================================
' spring sets of this model: Statik = kh (gate 1, 2) or p-y ST (gate 3); Deprem = kh (gate 1) or p-y EQ (gate 2, 3);
' Karma = one kh set (gate 1) or two sets ST + EQ in YAY_ST / YAY_EQ (gate 2: kh + p-y EQ, gate 3: p-y ST + p-y EQ);
' gate 4 (2026-12-03b): one p-y initial set in every model (the same springs for static and EQ cases)
Private Sub SetSprings()
    If yayGate = 4 Then
        nSet = 1: setKind(1) = 3: setGrp(1) = "Statik"
        Exit Sub
    End If
    Select Case mdlKind
        Case 2
            nSet = 1: setKind(1) = IIf(yayGate = 3, 1, 0)
        Case 3
            nSet = 1: setKind(1) = IIf(yayGate >= 2, 2, 0)
        Case Else
            If yayGate = 1 Then
                nSet = 1: setKind(1) = 0
            Else
                nSet = 2: setKind(1) = IIf(yayGate = 3, 1, 0): setKind(2) = 2
            End If
    End Select
    If nSet = 1 Then
        setGrp(1) = "Statik"
    Else
        setGrp(1) = "YAY_ST": setGrp(2) = "YAY_EQ"
    End If
End Sub

Private Function NeedKind(ByVal k As Long) As Boolean
    Dim i As Long
    For i = 1 To nSet
        If setKind(i) = k Then NeedKind = True
    Next i
End Function

Private Function KindName(ByVal k As Long) As String
    KindName = Choose(k + 1, "kh x D x L + tip kv", "p-y secant at y_ST / z_ST", "p-y secant at y_EQ / z_EQ", "p-y initial (p1 / y1 of the first point with y > 0)")
End Function

Private Function YayName() As String
    YayName = Choose(IIf(yayGate >= 1 And yayGate <= 4, yayGate, 1), "Dogrusal (kh table)", "p-y: static linear, EQ secant", "p-y: static and EQ secant", "p-y: initial (static and EQ)")
End Function

Private Function YayTag() As String
    YayTag = Choose(IIf(yayGate >= 1 And yayGate <= 4, yayGate, 1), "", " PY2", " PY3", " PY4")
End Function

' a p-y set (secant ST or EQ, or initial) is in this model, so Pm acts (gate 2 / 3 / 4; not gate 2 in the Statik model)
Private Function PmUsed() As Boolean
    If yayGate > 1 Then PmUsed = NeedKind(1) Or NeedKind(2) Or NeedKind(3)
End Function

Private Function PmName() As String
    PmName = IIf(pmMd = 2, "Ortalama", "Satir (gercek)")
End Function

' PJCF comment: Satir adds nothing (payloads as 2026-11-30b), Ortalama adds ' PM-ORT' when a p-y set is in the model
Private Function PmTag() As String
    If pmMd = 2 And PmUsed() Then PmTag = " PM-ORT"
End Function

Private Function PmText() As String
    Dim s As String, k As Long
    If pmMd = 2 Then
        If PmUsed() Then
            s = "Pm " & PmName() & ": X " & JN(pmAvgX) & ", Y " & JN(pmAvgY) & " on every pile (PY block A, Ort.)"
        Else
            s = "Pm " & PmName() & " (not used: no p-y set in this model)"
        End If
    Else
        s = "Pm " & PmName() & ": Pm X"
        For k = 1 To 4: s = s & " " & JN(pmX(k)): Next k
        s = s & ", Pm Y"
        For k = 1 To 4: s = s & " " & JN(pmY(k)): Next k
        s = s & " (rows 1, 2, 3, 4+ from the front = largest X / Y)"
    End If
    PmText = s
End Function

' kh layers read only for the comparison in the summary: a missing or broken spring group is no stop here
Private Function TryLayers(ek As Workbook) As Boolean
    Dim w As String
    w = warnText
    On Error GoTo No
    ReadSpringGroup ek
    warnText = w
    TryLayers = True
    Exit Function
No:
    warnText = w: nLay = 0: kvTip = 0
End Function

' the EK-2 workbook (stage B1, 2026-12-14a for every gate): opened here once, closed again also when a read stops;
' kh layers and tip kv of the spring group (a stop when a set uses them, else for the comparison only), the p-y band (gates 2-4)
Private Sub ReadEk2(wb As Workbook)
    Dim ek As Workbook, calc As Long, evts As Boolean, alerts As Boolean, scr As Boolean, eNo As Long, eTx As String
    ek2File = "": ek2Saved = 0: ek2No = 0: ek2Open = False: ek2Row = 0: khOk = False
    calc = Application.Calculation: evts = Application.EnableEvents: alerts = Application.DisplayAlerts: scr = Application.ScreenUpdating
    On Error GoTo Fail
    Application.ScreenUpdating = False
    Application.EnableEvents = False          ' no Workbook_Open of EK-2
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual   ' EK-2 keeps its saved values (values only, plan section 2)
    Set ek = Ek2Book(wb)
    If NeedKind(0) Then
        ReadSpringGroup ek: khOk = True
    Else
        khOk = TryLayers(ek)
    End If
    If yayGate > 1 Then ReadPYBand ek
    If ek2Open Then ek2Open = False: ek.Close SaveChanges:=False
    wb.Activate
    Application.Calculation = calc: Application.EnableEvents = evts: Application.DisplayAlerts = alerts: Application.ScreenUpdating = scr
    Exit Sub
Fail:
    eNo = Err.Number: eTx = Err.Description
    On Error Resume Next
    If ek2Open Then ek2Open = False: ek.Close SaveChanges:=False
    wb.Activate
    Application.Calculation = calc: Application.EnableEvents = evts: Application.DisplayAlerts = alerts: Application.ScreenUpdating = scr
    On Error GoTo 0
    Err.Raise eNo, , eTx
End Sub

' the EK-2 file next to wb (owner Q9): one EK2_GEN_*.xlsm = it; none or more = a file dialog in the window, a stop in the
' scripted entries; an open copy is used as it is (warned), else opened read-only and hidden (ek2Open = True)
Private Function Ek2Book(wb As Workbook) As Workbook
    Dim f As String, n As Long, hit As String, lst As String, v As Variant, w As Workbook, nm As String, fso As Object
    On Error Resume Next                    ' Dir$ fails on a web (OneDrive) path: no hit then
    If wb.Path <> "" Then
        f = Dir$(wb.Path & "\" & EK2_PATTERN)
        Do While f <> ""
            If Left$(f, 2) <> "~$" Then n = n + 1: hit = wb.Path & "\" & f: lst = lst & IIf(lst = "", "", ", ") & f
            f = Dir$()
        Loop
    End If
    Err.Clear
    On Error GoTo 0
    If n <> 1 Then
        If Not askUser Then Err.Raise vbObjectError + 70, , "Zemin yaylari " & YayName() & " reads the spring groups (kh layers, tip kv" & IIf(yayGate > 1, ", p-y bands", "") & ") of the EK-2 workbook, but " & _
            IIf(n = 0, "no " & EK2_PATTERN & " is", n & " files (" & lst & ") are") & " in the folder of this workbook (" & wb.Path & "). Put the one EK-2 file next to it."
        v = AppFile(U("EK-2 dosyas\u0131n\u0131 se\u00E7in (yay gruplar\u0131 YAY_GRUP, p-y bantlar\u0131 PY)"), "*.xlsm", wb.Path, "EK2*.xlsm")
        If v = "?" Then v = Application.GetOpenFilename("Excel (*.xlsm),*.xlsm", , U("EK-2 dosyas\u0131n\u0131 se\u00E7in (yay gruplar\u0131 YAY_GRUP, p-y bantlar\u0131 PY)"))
        If VarType(v) = vbString Then If v = "" Then v = False
        If VarType(v) <> vbString Then Err.Raise vbObjectError + 70, , "No EK-2 file chosen: the soil springs are read from its YAY_GRUP (and PY) sheet."
        hit = CStr(v)
    End If
    If StrComp(hit, wb.FullName, vbTextCompare) = 0 Then Err.Raise vbObjectError + 70, , "That is this workbook itself; choose the EK-2 workbook."
    nm = Mid$(hit, InStrRev(hit, "\") + 1)
    For Each w In Application.Workbooks
        If StrComp(w.FullName, hit, vbTextCompare) = 0 Then
            Set Ek2Book = w
            If Not w.Saved Then Warn "EK-2 (" & w.Name & ") is open in this Excel with unsaved changes: its open copy was read."
            Exit For
        End If
        If StrComp(w.Name, nm, vbTextCompare) = 0 Then Err.Raise vbObjectError + 70, , "Another file named " & nm & " is open (" & w.FullName & "). Close it first."
    Next w
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Ek2Book Is Nothing Then
        If Not fso.FileExists(hit) Then Err.Raise vbObjectError + 70, , "EK-2 file not found: " & hit
        Set Ek2Book = Workbooks.Open(Filename:=hit, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False, Notify:=False)
        ek2Open = True
        On Error Resume Next
        Ek2Book.Windows(1).Visible = False
        On Error GoTo 0
    End If
    ek2File = Ek2Book.FullName
    If fso.FileExists(ek2File) Then ek2Saved = fso.GetFile(ek2File).DateLastModified
End Function

' the No of this group in EK-2 KIN_GRUP_TABLO (Kaynak 8'8, Kaynak grup no = grpNo), exactly one row
Private Function Ek2GroupNo(ek As Workbook) As Long
    Dim nm As Name, tb As Range, v As Variant, i As Long, hits As String, nHit As Long
    Set nm = WbName(ek, EK2_TABLE)
    If nm Is Nothing Then Err.Raise vbObjectError + 71, , ek.Name & " has no group table (workbook name " & EK2_TABLE & ")."
    On Error Resume Next
    Set tb = nm.RefersToRange
    On Error GoTo 0
    If tb Is Nothing Then Err.Raise vbObjectError + 71, , "The name " & EK2_TABLE & " of " & ek.Name & " does not point at a range."
    If tb.Columns.Count < EK2_C_SRCNO Then Err.Raise vbObjectError + 71, , EK2_TABLE & " of " & ek.Name & " has no Kaynak / Kaynak grup no columns (" & tb.Columns.Count & " columns): install the EK-2 PY stage first."
    v = tb.Value
    For i = 1 To UBound(v, 1)
        If StrComp(CellTxt(v(i, EK2_C_SRC)), EK2_SRC, vbTextCompare) = 0 And Not IsError(v(i, EK2_C_SRCNO)) And Not IsError(v(i, EK2_C_NO)) Then
            If IsNumeric(v(i, EK2_C_SRCNO)) And CellTxt(v(i, EK2_C_SRCNO)) <> "" And IsNumeric(v(i, EK2_C_NO)) And CellTxt(v(i, EK2_C_NO)) <> "" Then
                If CDbl(v(i, EK2_C_SRCNO)) = grpNo Then
                    nHit = nHit + 1: Ek2GroupNo = CLng(v(i, EK2_C_NO)): ek2Row = i
                    hits = hits & IIf(hits = "", "", ", ") & CellTxt(v(i, EK2_C_NO))
                End If
            End If
        End If
    Next i
    If nHit = 0 Then Err.Raise vbObjectError + 71, , ek.Name & " " & EK2_TABLE & " has no row with Kaynak " & EK2_SRC & " and Kaynak grup no " & grpNo & ": add the group in EK-2 (INPUT) and build its PY band."
    If nHit > 1 Then Err.Raise vbObjectError + 71, , ek.Name & " " & EK2_TABLE & " holds Kaynak " & EK2_SRC & " group " & grpNo & " in more than one row (No " & hits & ")."
End Function

' owner Q6: block A D / sX / sY of the EK-2 band = this group's pile diameter and spacings (empty = 0)
Private Sub Ek2Geometry(ws As Worksheet)
    Dim lab As Variant, mine As Variant, k As Long, v As Variant, x As Double, diff As String
    lab = Array("D", "sX", "sY")
    mine = Array(pDia, sPx, sPy)
    For k = 0 To 2
        v = ws.Cells(PY_A0 + 1, pyCol + 1 + 2 * k).Value
        If IsError(v) Then
            diff = diff & IIf(diff = "", "", ", ") & lab(k) & " error value"
        Else
            If CellTxt(v) = "" Then
                x = 0
            ElseIf IsNumeric(v) Then
                x = CDbl(v)
            Else
                x = -1
            End If
            If x < 0 Or Abs(x - mine(k)) > GEO_TOL Then diff = diff & IIf(diff = "", "", ", ") & lab(k) & " " & IIf(x < 0, "'" & CellTxt(v) & "'", JN(x)) & " (here " & JN(CDbl(mine(k))) & ")"
        End If
    Next k
    If diff <> "" Then Err.Raise vbObjectError + 71, , "EK-2 PY band No " & ek2No & " (8'8 group " & grpNo & ", " & pyShName & " block A row " & PY_A0 + 1 & ") differs from this group's geometry: " & diff & _
        ". Run 'Geometriyi kaynaktan cek' in EK-2 and save it, then build again."
End Sub

' the band of the group in the PY sheet of EK-2 (found by its name M_PY_GRUP; the band key in that row = the EK-2 No)
Private Sub ReadPYBand(ek As Workbook)
    Dim nm As Name, ws As Worksheet, hdr As Range, c As Long, cLast As Long, v As Variant, k As Long, n As Long, r As Long, w As Long
    Dim ys() As Double, ps() As Double, np As Long, dep As Double, lastD As Double, q As Double, kk As Double, top As Double, bot As Double, lastBot As Double
    Dim gap As Boolean, used As Boolean, what As String, wn As String
    Set nm = WbName(ek, N_PY)
    If nm Is Nothing Then Err.Raise vbObjectError + 70, , "Zemin yaylari " & YayName() & " needs the PY sheet of EK-2 (workbook name " & N_PY & "); " & ek.Name & " has none."
    On Error Resume Next
    Set hdr = nm.RefersToRange
    On Error GoTo 0
    If hdr Is Nothing Then Err.Raise vbObjectError + 70, , "The name " & N_PY & " of " & ek.Name & " does not point at a range."
    Set ws = hdr.Worksheet: pyShName = "[" & ek.Name & "]" & ws.Name
    ek2No = Ek2GroupNo(ek)
    cLast = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    pyCol = 0
    For c = 1 To cLast
        v = ws.Cells(hdr.Row, c).Value
        If VarType(v) = vbDouble Or VarType(v) = vbLong Or VarType(v) = vbInteger Or VarType(v) = vbCurrency Then
            If CDbl(v) = ek2No Then pyCol = c: Exit For
        End If
    Next c
    If pyCol = 0 Then Err.Raise vbObjectError + 71, , "The sheet " & pyShName & " has no band for EK-2 No " & ek2No & " (8'8 group " & grpNo & "; no " & ek2No & " in row " & hdr.Row & "): build the PY bands in EK-2."
    Ek2Geometry ws
    ' block A: Pm Satir = row factors, row 1 = front; Pm Ortalama (owner 2026-12-01, G11) = the typed 'Ort.' cells,
    ' read only when a p-y set is in the model (the row cells are not read then)
    Erase pmX: Erase pmY: pmAvgX = 0: pmAvgY = 0
    If pmMd = 2 Then
        If PmUsed() Then
            pmAvgX = PyPos(ws.Cells(PY_A0 + 5, pyCol + PY_PMAVG), "PY group " & grpNo & " Pm ortalama X (Pm = Ortalama)")
            pmAvgY = PyPos(ws.Cells(PY_A0 + 7, pyCol + PY_PMAVG), "PY group " & grpNo & " Pm ortalama Y (Pm = Ortalama)")
            If pmAvgX > 1 + EPS Then Warn "PY group " & grpNo & ": Pm ortalama X = " & JN(pmAvgX) & " (" & pyShName & "!" & ws.Cells(PY_A0 + 5, pyCol + PY_PMAVG).Address(False, False) & ") is above 1."
            If pmAvgY > 1 + EPS Then Warn "PY group " & grpNo & ": Pm ortalama Y = " & JN(pmAvgY) & " (" & pyShName & "!" & ws.Cells(PY_A0 + 7, pyCol + PY_PMAVG).Address(False, False) & ") is above 1."
        End If
    Else
        For k = 1 To 4
            pmX(k) = PyPos(ws.Cells(PY_A0 + 5, pyCol + k), "PY group " & grpNo & " Pm X row " & k)
            pmY(k) = PyPos(ws.Cells(PY_A0 + 7, pyCol + k), "PY group " & grpNo & " Pm Y row " & k)
            If pmX(k) > 1 + EPS Then Warn "PY group " & grpNo & ": Pm X row " & k & " = " & JN(pmX(k)) & " is above 1."
            If pmY(k) > 1 + EPS Then Warn "PY group " & grpNo & ": Pm Y row " & k & " = " & JN(pmY(k)) & " is above 1."
        Next k
    End If
    ' block B: p-y curves, used when the depth or a point is filled; depths increasing
    ReDim pyNo(1 To PY_NC): ReDim pyD(1 To PY_NC): ReDim pyQ(1 To PY_NC, 1 To 3): ReDim pyKs(1 To PY_NC, 1 To 3)
    pyN = 0: lastD = -1
    For n = 1 To PY_NC
        r = PY_B0 + 1 + (n - 1) * PY_CR
        what = "PY group " & grpNo & " curve " & n
        used = PyPoints(ws, r + 3, PY_NPT, ys, ps, np, what)
        If CellTxt(ws.Cells(r + 1, pyCol + 1).Value) <> "" Then used = True
        If used Then
            dep = PyNum(ws.Cells(r + 1, pyCol + 1), what & " depth")
            If dep < 0 Then Err.Raise vbObjectError + 72, , what & ": depth " & JN(dep) & " m is negative."
            If dep <= lastD + EPS Then Err.Raise vbObjectError + 72, , what & ": depth " & JN(dep) & " m does not increase (previous curve at " & JN(lastD) & " m)."
            If np < 2 Then Err.Raise vbObjectError + 72, , what & " (depth " & JN(dep) & " m) has fewer than 2 points."
            pyN = pyN + 1: pyNo(pyN) = n: pyD(pyN) = dep: lastD = dep
            For w = 1 To 2
                If NeedKind(w) Then
                    wn = what & " (depth " & JN(dep) & " m) " & IIf(w = 1, "y_ST", "y_EQ")
                    q = PyPos(ws.Cells(r + 1, pyCol + 1 + w), wn)
                    kk = PySecant(ys, ps, np, q, wn)
                    PyAgree ws.Cells(r + 1, pyCol + 5 + w), kk, what & " " & IIf(w = 1, "k_ST", "k_EQ")
                    pyQ(pyN, w) = q: pyKs(pyN, w) = kk
                End If
            Next w
            If NeedKind(3) Then pyKs(pyN, 3) = PyInit(ys, ps, np, what & " (depth " & JN(dep) & " m)")
        End If
    Next n
    If pyN = 0 Then Err.Raise vbObjectError + 72, , "The PY band of group " & grpNo & " holds no p-y curve."
    ' block C: t-z layers from the pile head down, no gap, no overlap
    ReDim tzTop(1 To PY_NL): ReDim tzBot(1 To PY_NL): ReDim tzQ(1 To PY_NL, 1 To 3): ReDim tzKs(1 To PY_NL, 1 To 3)
    tzN = 0: lastBot = 0: gap = False
    For n = 1 To PY_NL
        r = PY_C0 + 1 + (n - 1) * PY_LR
        what = "PY group " & grpNo & " t-z layer " & n
        used = PyPoints(ws, r + 3, PY_NTZ, ys, ps, np, what)
        If CellTxt(ws.Cells(r + 1, pyCol + 1).Value) <> "" Or CellTxt(ws.Cells(r + 1, pyCol + 2).Value) <> "" Then used = True
        If used Then
            If gap Then Err.Raise vbObjectError + 73, , what & " follows an empty layer: the t-z layers are filled from layer 1 without a gap."
            top = PyNum(ws.Cells(r + 1, pyCol + 1), what & " top"): bot = PyNum(ws.Cells(r + 1, pyCol + 2), what & " bottom")
            If Abs(top - lastBot) > EPS Then Err.Raise vbObjectError + 73, , what & ": top " & JN(top) & " m must equal " & IIf(n = 1, "0 (the pile head)", "the bottom of layer " & n - 1 & " (" & JN(lastBot) & " m)") & ": no gap, no overlap."
            If bot <= top + EPS Then Err.Raise vbObjectError + 73, , what & ": bottom " & JN(bot) & " m must be below the top " & JN(top) & " m."
            If np < 2 Then Err.Raise vbObjectError + 73, , what & " has fewer than 2 points."
            tzN = tzN + 1: tzTop(tzN) = top: tzBot(tzN) = bot: lastBot = bot
            For w = 1 To 2
                If NeedKind(w) Then
                    wn = what & " (" & JN(top) & "-" & JN(bot) & " m) " & IIf(w = 1, "z_ST", "z_EQ")
                    q = PyPos(ws.Cells(r + 1, pyCol + 2 + w), wn)
                    kk = PySecant(ys, ps, np, q, wn)
                    PyAgree ws.Cells(r + 1, pyCol + 6 + w), kk, what & " " & IIf(w = 1, "kz_ST", "kz_EQ")
                    tzQ(tzN, w) = q: tzKs(tzN, w) = kk
                End If
            Next w
            If NeedKind(3) Then tzKs(tzN, 3) = PyInit(ys, ps, np, what & " (" & JN(top) & "-" & JN(bot) & " m)")
        Else
            gap = True
        End If
    Next n
    If tzN = 0 Then Warn "PY group " & grpNo & ": no t-z layer, so the pile shafts get no vertical springs (tip Q-z only)."
    ' block D: Q-z at the tip
    r = PY_D0 + 1
    what = "PY group " & grpNo & " Q-z"
    used = PyPoints(ws, r + 3, PY_NQZ, ys, ps, np, what)
    If np < 2 Then Err.Raise vbObjectError + 74, , what & " has fewer than 2 points: Zemin yaylari " & YayName() & " needs the tip curve (block D)."
    For w = 1 To 2
        If NeedKind(w) Then
            wn = what & " " & IIf(w = 1, "z_ST", "z_EQ")
            q = PyPos(ws.Cells(r + 1, pyCol + w), wn)
            kk = PySecant(ys, ps, np, q, wn)
            PyAgree ws.Cells(r + 1, pyCol + 4 + w), kk, what & " " & IIf(w = 1, "K_ST", "K_EQ")
            qzQ(w) = q: qzK(w) = kk
        End If
    Next w
    If NeedKind(3) Then qzK(3) = PyInit(ys, ps, np, what)
End Sub

' p-y initial (Zemin yaylari 4, 2026-12-03b; MIDAS_KOPRU PyInit): p1 / y1 of the first point with y > 0
Private Function PyInit(ys() As Double, ps() As Double, ByVal np As Long, ByVal what As String) As Double
    Dim i As Long
    For i = 1 To np
        If ys(i) > 0 Then
            If ps(i) <= 0 Then Err.Raise vbObjectError + 77, , what & ": the first point with y > 0 (" & JN(ys(i)) & ", " & JN(ps(i)) & ") gives no stiffness."
            PyInit = ps(i) / ys(i)
            Exit Function
        End If
    Next i
    Err.Raise vbObjectError + 77, , what & ": no point with y > 0, so no initial slope."
End Function

' points of a curve in the band's columns 1-2 from row r0: from the top, no gap, two numbers a row, first column increasing;
' returns True when any point cell is filled
Private Function PyPoints(ws As Worksheet, ByVal r0 As Long, ByVal nMax As Long, ys() As Double, ps() As Double, ByRef np As Long, ByVal what As String) As Boolean
    Dim i As Long, a As Variant, b As Variant, ended As Boolean
    ReDim ys(1 To nMax): ReDim ps(1 To nMax): np = 0
    For i = 0 To nMax - 1
        a = ws.Cells(r0 + i, pyCol + 1).Value: b = ws.Cells(r0 + i, pyCol + 2).Value
        If CellTxt(a) = "" And CellTxt(b) = "" And Not IsError(a) And Not IsError(b) Then
            ended = True
        Else
            PyPoints = True
            If ended Then Err.Raise vbObjectError + 75, , what & ": point row " & i + 1 & " follows an empty row (points from the top, without a gap)."
            If IsError(a) Or IsError(b) Then Err.Raise vbObjectError + 75, , what & ": point row " & i + 1 & " holds an error value."
            If CellTxt(a) = "" Or CellTxt(b) = "" Or Not IsNumeric(a) Or Not IsNumeric(b) Then Err.Raise vbObjectError + 75, , what & ": point row " & i + 1 & " needs two numbers (found '" & CellTxt(a) & "' / '" & CellTxt(b) & "')."
            np = np + 1: ys(np) = CDbl(a): ps(np) = CDbl(b)
            If np > 1 Then
                If ys(np) <= ys(np - 1) Then Err.Raise vbObjectError + 75, , what & ": point " & np & " (" & JN(ys(np)) & ") does not increase (point " & np - 1 & ": " & JN(ys(np - 1)) & ")."
            End If
        End If
    Next i
End Function

Private Function PyNum(ByVal c As Range, ByVal what As String) As Double
    Dim v As Variant
    v = c.Value
    If IsError(v) Then Err.Raise vbObjectError + 76, , what & " (" & pyShName & "!" & c.Address(False, False) & ") holds an error value."
    If CellTxt(v) = "" Or Not IsNumeric(v) Then Err.Raise vbObjectError + 76, , what & " (" & pyShName & "!" & c.Address(False, False) & ") must be a number (found '" & CellTxt(v) & "')."
    PyNum = CDbl(v)
End Function

Private Function PyPos(ByVal c As Range, ByVal what As String) As Double
    PyPos = PyNum(c, what)
    If PyPos <= 0 Then Err.Raise vbObjectError + 76, , what & " (" & pyShName & "!" & c.Address(False, False) & ") must be > 0 (found " & JN(PyPos) & ")."
End Function

' secant p(q) / q: straight line between points; at or past the last point the last value (warned past it); below the
' first point: stop (the PY sheet shows nothing there either)
Private Function PySecant(ys() As Double, ps() As Double, ByVal np As Long, ByVal q As Double, ByVal what As String) As Double
    Dim i As Long, p As Double
    If q < ys(1) - EPS * Max2(1#, Abs(ys(1))) Then Err.Raise vbObjectError + 77, , what & " = " & JN(q) & " is below the first point (" & JN(ys(1)) & ")."
    If q >= ys(np) Then
        p = ps(np)
        If q > ys(np) * (1 + EPS) Then Warn what & " = " & JN(q) & " is beyond the last point (" & JN(ys(np)) & "): the last value " & JN(ps(np)) & " is used."
    Else
        For i = 1 To np - 1
            If q < ys(i + 1) Then
                p = ps(i) + (ps(i + 1) - ps(i)) * (q - ys(i)) / (ys(i + 1) - ys(i))
                Exit For
            End If
        Next i
    End If
    If p <= 0 Then Err.Raise vbObjectError + 77, , what & " = " & JN(q) & ": the curve gives " & JN(p) & ", no stiffness."
    PySecant = p / q
End Function

' formula check: the PY sheet's own secant must equal the one computed from the points
Private Sub PyAgree(ByVal c As Range, ByVal kk As Double, ByVal what As String)
    Dim v As Variant
    v = c.Value
    If IsError(v) Or CellTxt(v) = "" Or Not IsNumeric(v) Then Err.Raise vbObjectError + 78, , what & ": the PY sheet shows '" & CellTxt(v) & "' (" & pyShName & "!" & c.Address(False, False) & ") where the points give " & JN(kk) & ": check the sheet's formulas."
    If Abs(CDbl(v) - kk) > PY_KTOL * Max2(1#, Abs(kk)) Then Err.Raise vbObjectError + 78, , what & ": the PY sheet shows " & JN(CDbl(v)) & " (" & pyShName & "!" & c.Address(False, False) & ") where the points give " & JN(kk) & ": check the sheet's formulas."
End Sub

' p-y secant of the nearest curve to depth d (owner Q3; exactly halfway: the upper curve)
Private Function PyK(ByVal d As Double, ByVal w As Long) As Double
    Dim i As Long, best As Long, bd As Double, dd As Double
    best = 1: bd = Abs(pyD(1) - d)
    For i = 2 To pyN
        dd = Abs(pyD(i) - d)
        If dd < bd - EPS Then best = i: bd = dd
    Next i
    If d > pyD(pyN) + segL + EPS And Not pyTipWarn Then
        Warn "PY group " & grpNo & ": the piles reach " & JN(lPile) & " m, the last p-y curve is at " & JN(pyD(pyN)) & " m: its secant is used below."
        pyTipWarn = True
    End If
    PyK = pyKs(best, w)
End Function

' t-z secant at depth d: the layer whose bottom is deeper than d (the LayerK rule); below the last layer its value
Private Function TzK(ByVal d As Double, ByVal w As Long) As Double
    Dim i As Long
    If tzN = 0 Then Exit Function
    For i = 1 To tzN
        If d < tzBot(i) - EPS Then TzK = tzKs(i, w): Exit Function
    Next i
    If Not tzTipWarn Then
        Warn "PY group " & grpNo & ": the t-z layers end at " & JN(tzBot(tzN)) & " m, the pile shafts reach " & JN(lPile - segL) & " m: the last layer's kz is used below."
        tzTipWarn = True
    End If
    TzK = tzKs(tzN, w)
End Function

' the spring items of one pile node (one per set); ix = spring record, (i, j) = pile grid position, s = level
Private Function SpringItems(ByVal ix As Long, ByVal id As Long, ByVal d As Double, ByVal s As Long, ByVal i As Long, ByVal j As Long) As String
    Dim t As Long, sx As Double, sy As Double, sz As Double, kL As Double, rx As Long, ry As Long, kh As Double, khz As Double, out As String
    sprId(ix) = id
    If khOk Then
        kh = LayerK(d) * pDia * segL
        khz = 0
        If s = nSeg Then khz = kvTip * PI_ * pDia * pDia / 4#
        sprSum(0, 1) = sprSum(0, 1) + kh: sprSum(0, 2) = sprSum(0, 2) + kh: sprSum(0, 3) = sprSum(0, 3) + khz
    End If
    rx = nPx - i: If rx > 4 Then rx = 4
    ry = nPy - j: If ry > 4 Then ry = 4
    For t = 1 To nSet
        If setKind(t) = 0 Then
            sx = kh: sy = kh: sz = khz
        Else
            kL = PyK(d, setKind(t)) * segL
            If pmMd = 2 Then
                sx = kL * pmAvgX: sy = kL * pmAvgY
            Else
                sx = kL * pmX(rx): sy = kL * pmY(ry)
            End If
            If s = nSeg Then sz = qzK(setKind(t)) Else sz = TzK(d, setKind(t)) * segL
            sprSum(setKind(t), 1) = sprSum(setKind(t), 1) + sx: sprSum(setKind(t), 2) = sprSum(setKind(t), 2) + sy: sprSum(setKind(t), 3) = sprSum(setKind(t), 3) + sz
        End If
        sprV(ix, t, 1) = sx: sprV(ix, t, 2) = sy: sprV(ix, t, 3) = sz
        out = out & IIf(t = 1, "", ",") & "{""ID"":" & t & ",""TYPE"":""LINEAR"",""GROUP_NAME"":""" & setGrp(t) & """,""FormType"":0,""SDR"":[" & JN(sx) & "," & JN(sy) & "," & JN(sz) & ",0,0,0]," & _
            """F_S"":[false,false,false,false,false,false],""DAMPING"":false,""Cr"":[0,0,0,0,0,0],""EFFAREA"":0,""DK"":[0,0,0]}"
        nSprItem = nSprItem + 1
    Next t
    SpringItems = out
End Function

' plan 8: a p-y set whose lateral total differs from the kh springs by more than 10 times is warned (y typed in mm?)
Private Sub SpringRatioCheck()
    Dim k As Long, r As Double
    If Not khOk Or sprSum(0, 1) <= 0 Then Exit Sub
    For k = 1 To 3
        If NeedKind(k) Then
            r = sprSum(k, 1) / sprSum(0, 1)
            If r > 10 Or r < 0.1 Then Warn "The lateral p-y springs (" & KindName(k) & ") total " & JN(Round(r, 3)) & " times the kh springs of EK-2 spring group " & ygNo & ": check that y / z are typed in m (not mm)."
        End If
    Next k
End Sub

Private Function SpringLine() As String
    If yayGate = 1 Then
        SpringLine = nSpring & " springs kh x D x L (" & nLay & " layers), tip kv " & JN(kvTip) & " (EK-2 " & Mid$(ek2File, InStrRev(ek2File, "\") + 1) & " spring group " & ygNo & ", No " & ek2No & ")"
    Else
        SpringLine = nSpring & " spring records, " & nSprItem & " items (Zemin yaylari " & YayName() & ")"
    End If
End Function

Private Function SpringSummary(ByVal full As Boolean) As String
    Dim s As String, t As Long, k As Long, n As Long
    s = "Springs, Zemin yaylari " & YayName() & ":"
    For t = 1 To nSet
        k = setKind(t)
        s = s & IIf(t = 1, " ", "; ") & "set " & setGrp(t) & " = " & KindName(k) & " (sum SDx " & JN(Round(sprSum(k, 1), 0)) & ", SDy " & JN(Round(sprSum(k, 2), 0)) & ", SDz " & JN(Round(sprSum(k, 3), 0)) & " kN/m)"
    Next t
    s = s & vbCrLf
    If yayGate > 1 Then
        s = s & "  EK-2 " & Mid$(ek2File, InStrRev(ek2File, "\") + 1) & " (saved " & Format$(ek2Saved, "yyyy-mm-dd hh:nn") & "), PY band No " & ek2No & " (8'8 group " & grpNo & ") at column " & pyCol & ": " & pyN & " p-y curve(s) at " & JN(pyD(1)) & "-" & JN(pyD(pyN)) & " m, " & tzN & " t-z layer(s)" & IIf(tzN > 0, " to " & JN(tzBot(IIf(tzN > 0, tzN, 1))) & " m", "") & ", Q-z; " & PmText() & vbCrLf
        If khOk And sprSum(0, 1) > 0 And Not NeedKind(0) Then s = s & "  kh springs of EK-2 spring group " & ygNo & " for comparison: sum SDx " & JN(Round(sprSum(0, 1), 0)) & ", SDz " & JN(Round(sprSum(0, 3), 0)) & " kN/m" & vbCrLf
        If khOk And sprSum(0, 1) > 0 Then
            For k = 1 To 3
                If NeedKind(k) Then s = s & "  " & KindName(k) & ": lateral total / kh = " & JN(Round(sprSum(k, 1) / sprSum(0, 1), 3)) & vbCrLf
            Next k
        End If
        If full Then
            For n = 1 To pyN
                s = s & "    curve " & pyNo(n) & " at " & JN(pyD(n)) & " m:"
                For k = 1 To 2
                    If NeedKind(k) Then s = s & " " & IIf(k = 1, "y_ST ", "y_EQ ") & JN(pyQ(n, k)) & " -> k " & JN(Round(pyKs(n, k), 1)) & " kN/m2"
                Next k
                If NeedKind(3) Then s = s & " initial k " & JN(Round(pyKs(n, 3), 1)) & " kN/m2"
                s = s & vbCrLf
            Next n
            For n = 1 To tzN
                s = s & "    t-z layer " & n & " " & JN(tzTop(n)) & "-" & JN(tzBot(n)) & " m:"
                For k = 1 To 2
                    If NeedKind(k) Then s = s & " " & IIf(k = 1, "z_ST ", "z_EQ ") & JN(tzQ(n, k)) & " -> kz " & JN(Round(tzKs(n, k), 1)) & " kN/m2"
                Next k
                If NeedKind(3) Then s = s & " initial kz " & JN(Round(tzKs(n, 3), 1)) & " kN/m2"
                s = s & vbCrLf
            Next n
            s = s & "    Q-z:"
            For k = 1 To 2
                If NeedKind(k) Then s = s & " " & IIf(k = 1, "z_ST ", "z_EQ ") & JN(qzQ(k)) & " -> K " & JN(Round(qzK(k), 1)) & " kN/m"
            Next k
            If NeedKind(3) Then s = s & " initial K " & JN(Round(qzK(3), 1)) & " kN/m"
            s = s & vbCrLf
        End If
    End If
    SpringSummary = s
End Function

Private Function BcctBound() As String
    If nSet = 2 Then
        BcctBound = "{""BGCNAME"":""ST"",""vBG"":[""Statik"",""YAY_ST""]},{""BGCNAME"":""EQ"",""vBG"":[""Sismik"",""Statik"",""YAY_EQ""]}"
    Else
        BcctBound = "{""BGCNAME"":""ST"",""vBG"":[""Statik""]},{""BGCNAME"":""EQ"",""vBG"":[""Sismik"",""Statik""]}"
    End If
End Function

' area and unit normal (local z) of plate e: node order n1 -> n2 -> n3 (-> n4) counter-clockwise about +z
Private Sub PlateGeo(ByVal e As Long, ByRef ar As Double, ByRef ux As Double, ByRef uy As Double, ByRef uz As Double)
    Dim i1 As Long, i2 As Long, i3 As Long, i4 As Long, ax As Double, ay As Double, az As Double, bx As Double, by As Double, bz As Double, cx As Double, cy As Double, cz As Double, ln As Double
    i1 = NodeIdx(eNds(e, 1)): i2 = NodeIdx(eNds(e, 2)): i3 = NodeIdx(eNds(e, 3))
    If eNn(e) = 4 Then
        i4 = NodeIdx(eNds(e, 4))
        ax = nX(i3) - nX(i1): ay = nY(i3) - nY(i1): az = nZ(i3) - nZ(i1)
        bx = nX(i4) - nX(i2): by = nY(i4) - nY(i2): bz = nZ(i4) - nZ(i2)
    Else
        ax = nX(i2) - nX(i1): ay = nY(i2) - nY(i1): az = nZ(i2) - nZ(i1)
        bx = nX(i3) - nX(i1): by = nY(i3) - nY(i1): bz = nZ(i3) - nZ(i1)
    End If
    cx = ay * bz - az * by: cy = az * bx - ax * bz: cz = ax * by - ay * bx
    ln = Sqr(cx * cx + cy * cy + cz * cz)
    ar = 0.5 * ln: ux = 0: uy = 0: uz = 0
    If ln > 0 Then ux = cx / ln: uy = cy / ln: uz = cz / ln
End Sub

' ============================================================================
'  payloads
' ============================================================================
Private Sub BuildPayloads()
    Dim s As String, i As Long, j As Long, c As Long, m As Long, cnt As Long, buf() As String, nb As Long, it As String
    Dim ax As Double, ay As Double, fDC As Double, pEV As Double, w(1 To 6) As Double, x As Double, y As Double, z As Double
    Dim keys As Object, slv As Object, kv As Variant, lst As String, rec As String, curLen As Double, items() As String, nIt As Long
    Set payloads = New Collection
    nGrupW = 0: nBodfW = 0: nCnldN = 0: nCnldI = 0: nPresE = 0: nPresI = 0: nPresReq = 0: nSeisW = 0: nEnvW = 0: nEnvMemW = 0
    ReDim apF(1 To nCase, 1 To 6)
    SetShared
    nCombW = 0: nCombMemW = 0
    For m = 1 To nCase
        If IsSeismicCase(m) Then nSeisW = nSeisW + 1
    Next m
    For i = 1 To nShared
        If shEQ(i) Then nSeisW = nSeisW + 1
    Next i
    Add "db/UNIT", "{""Assign"":{""1"":{""FORCE"":""KN"",""DIST"":""M"",""HEAT"":""J"",""TEMPER"":""C""}}}"
    Add "db/STYP", "{""Assign"":{""1"":{""STYP"":0,""MASS"":1,""GRAV"":" & JN(GRAV_STYP) & ",""TEMP"":0,""bALIGNBEAM"":false,""bALIGNSLAB"":false,""bMASSOFFSET"":false,""bSELFWEIGHT"":true,""SMASS"":1}}}"
    Add "db/PJCF", "{""Assign"":{""1"":{""PROJECT"":" & QS(Pj(projName)) & ",""USER"":" & QS(Pj(Application.UserName)) & ",""CLIENT"":" & QS(Pj(clientName)) & _
        ",""TITLE"":" & QS(Pj(bridgeName & " " & grpName)) & ",""COMMENT"":" & QS(Pj(SCRIPT_ID & " " & SCRIPT_VERSION & " FOUNDATION" & IIf(mdlKind = 2, " STATIK", IIf(mdlKind = 3, " DEPREM", "")) & Choose(ldSetup, "", " SHARED", " CRITICAL " & critPier) & YayTag() & PmTag() & "; " & grpName & " " & TYPE_PILED)) & "}}}"
    Add "db/MATL", "{""Assign"":{" & MatJ(2, clsConc, denConc) & "," & MatJ(3, clsConc & " (W=0)", 0) & "}}"
    Add "db/SECT", "{""Assign"":{""1"":{""SECTTYPE"":""DBUSER"",""SECT_NAME"":""KAZIK"",""SECT_BEFORE"":{""OFFSET_PT"":""CC"",""OFFSET_CENTER"":0,""USER_OFFSET_REF"":0,""HORZ_OFFSET_OPT"":0,""USERDEF_OFFSET_YI"":0," & _
        """VERT_OFFSET_OPT"":0,""USERDEF_OFFSET_ZI"":0,""USE_SHEAR_DEFORM"":true,""USE_WARPING_EFFECT"":false,""SHAPE"":""SR"",""DATATYPE"":2,""SECT_I"":{""vSIZE"":[" & JN(pDia) & ",0,0,0,0,0,0,0,0,0]}}}}}"
    Add "db/CO_S", "{""Assign"":{" & ColJ("1", PILE_COLOR) & "}}"
    Add "db/THIK", "{""Assign"":{" & ThkJ(1, tFt, 0) & "}}"
    Add "db/CO_T", "{""Assign"":{" & ColJ("1", ThkColor(1)) & "}}"
    ' nodes
    ReDim buf(1 To 4 * CHUNK): nb = 0
    For i = 1 To nCnt
        SbPush buf, nb, QS(CStr(nId(i))) & ":{""X"":" & JN(nX(i)) & ",""Y"":" & JN(nY(i)) & ",""Z"":" & JN(nZ(i)) & "}"
        If nb = 4 * CHUNK Then Add "db/NODE", "{""Assign"":{" & SbJoin(buf, nb) & "}}": nb = 0
    Next i
    If nb > 0 Then Add "db/NODE", "{""Assign"":{" & SbJoin(buf, nb) & "}}"
    ' elements
    nb = 0
    For i = 1 To eCnt
        If eKind(i) = 1 Then
            SbPush buf, nb, QS(CStr(eId(i))) & ":{""TYPE"":""PLATE"",""MATL"":2,""SECT"":" & eThk(i) & ",""NODE"":[" & eNds(i, 1) & "," & eNds(i, 2) & "," & eNds(i, 3) & "," & eNds(i, 4) & ",0,0,0,0],""ANGLE"":0,""STYPE"":3}"
        Else
            SbPush buf, nb, QS(CStr(eId(i))) & ":{""TYPE"":""BEAM"",""MATL"":3,""SECT"":1,""NODE"":[" & eNds(i, 1) & "," & eNds(i, 2) & ",0,0,0,0,0,0],""ANGLE"":0,""STYPE"":0}"
        End If
        If nb = 4 * CHUNK Then Add "db/ELEM", "{""Assign"":{" & SbJoin(buf, nb) & "}}": nb = 0
    Next i
    If nb > 0 Then Add "db/ELEM", "{""Assign"":{" & SbJoin(buf, nb) & "}}"
    Add "db/GRUP", "{""Assign"":{" & GrupJ() & "}}"
    If nSet = 2 Then
        Add "db/BNGR", "{""Assign"":{""1"":{""NAME"":""Sismik"",""AUTOTYPE"":0},""2"":{""NAME"":""Statik"",""AUTOTYPE"":0},""3"":{""NAME"":""YAY_ST"",""AUTOTYPE"":0},""4"":{""NAME"":""YAY_EQ"",""AUTOTYPE"":0}}}"
    Else
        Add "db/BNGR", "{""Assign"":{""1"":{""NAME"":""Sismik"",""AUTOTYPE"":0},""2"":{""NAME"":""Statik"",""AUTOTYPE"":0}}}"
    End If
    ' pile springs, in chunks like NODE (R3)
    nb = 0
    For i = 1 To nSpring
        SbPush buf, nb, springs(i)
        If nb = 4 * CHUNK Then Add "db/NSPR", "{""Assign"":{" & SbJoin(buf, nb) & "}}": nb = 0
    Next i
    If nb > 0 Then Add "db/NSPR", "{""Assign"":{" & SbJoin(buf, nb) & "}}"
    ' rigid links (F9, R2): one RIGD record per load node, its footing nodes = slaves
    Set keys = CreateObject("Scripting.Dictionary"): Set slv = CreateObject("Scripting.Dictionary")
    nb = 0: nRigdRec = 0: nRigdSlv = 0
    For c = 1 To nCol
        lst = ""
        For Each kv In SortedLongKeys(lkSet(c))
            lst = lst & IIf(lst = "", "", ",") & kv
            RigdNote keys, slv, LOAD0 + c, CLng(kv)
        Next kv
        SbPush buf, nb, QS(CStr(LOAD0 + c)) & ":{""ITEMS"":[{""ID"":1,""GROUP_NAME"":""Statik"",""DOF"":111111,""S_NODE"":[" & lst & "]}]}"
    Next c
    nRigdRec = keys.Count: nRigdSlv = slv.Count
    For Each kv In keys.Keys
        If slv.Exists(kv) Then Err.Raise vbObjectError + 57, , "Rigid links: node " & kv & " is a master and a slave (chained links are not allowed, R2)."
    Next kv
    Add "db/RIGD", "{""Assign"":{" & SbJoin(buf, nb) & "}}"
    ' pile links (F8, owner 2026-12-29): one rigid elastic link per pile, footing node (I) to pile top (J), key = pile number
    nb = 0
    For i = 0 To nP - 1
        SbPush buf, nb, QS(CStr(i + 1)) & ":{""NODE"":[" & pileMaster(i) & "," & pileTop(i) & "],""LINK"":""RIGID"",""ANGLE"":0,""BNGR_NAME"":""Statik""}"
    Next i
    Add "db/ELNK", "{""Assign"":{" & SbJoin(buf, nb) & "}}"
    Add "db/SECF", "{""Assign"":{""1"":{""ITEMS"":[{""ID"":1,""GROUP_NAME"":""Sismik"",""AREA_SF"":1,""ASY_SF"":1,""ASZ_SF"":1,""IXX_SF"":1,""IYY_SF"":" & JN(fPile) & _
        ",""IZZ_SF"":" & JN(fPile) & ",""WGT_SF"":1,""W_SF"":1,""IPART"":1,""bDiffIJ"":false}]}}}"
    Add "db/LDGR", "{""Assign"":{""1"":{""NAME"":""AYAK""},""2"":{""NAME"":""DC""},""3"":{""NAME"":""EV""}}}"
    ' load cases: all in one PUT (keys are renumbered on the first PUT)
    ReDim buf(1 To nCase + 4): nb = 0
    For m = 1 To nCase
        SbPush buf, nb, QS(CStr(m)) & ":{""NO"":" & m & ",""NAME"":" & QS(LcName(m)) & ",""TYPE"":""USER"",""DESC"":""""}"
    Next m
    For i = 1 To nShared
        SbPush buf, nb, QS(CStr(nCase + i)) & ":{""NO"":" & nCase + i & ",""NAME"":" & QS(shNm(i)) & ",""TYPE"":" & IIf(shDC(i), """D""", """EV""") & ",""DESC"":""""}"
    Next i
    Add "db/STLD", "{""Assign"":{" & SbJoin(buf, nb) & "}}"
    ' self weight: ONE body-force record per case (abutment rule M14), FV [ax, ay, -fDC] in group DC
    nb = 0
    For m = 1 To nCase
        fDC = FacDC(m)
        SeisInertia m, ax, ay
        apF(m, 1) = apF(m, 1) + ax * wPlate: apF(m, 2) = apF(m, 2) + ay * wPlate: apF(m, 3) = apF(m, 3) - fDC * wPlate
        apF(m, 4) = apF(m, 4) - fDC * wPy: apF(m, 5) = apF(m, 5) + fDC * wPx: apF(m, 6) = apF(m, 6) + ay * wPx - ax * wPy
        If ldSetup <> 2 And Abs(ax) + Abs(ay) + Abs(fDC) > EPS Then
            nBodfW = nBodfW + 1
            SbPush buf, nb, QS(CStr(nBodfW)) & ":{""LCNAME"":" & QS(csName(m)) & ",""GROUP_NAME"":""DC"",""FV"":[" & JN(ax) & "," & JN(ay) & "," & JN(-fDC) & "]}"
        End If
    Next m
    ' setup 2: one unfactored self-weight record per shared DC case (the seismic inertia hook has no place there: TODO if Q1 changes)
    For i = 1 To nShared
        If shDC(i) Then
            nBodfW = nBodfW + 1
            SbPush buf, nb, QS(CStr(nBodfW)) & ":{""LCNAME"":" & QS(shNm(i)) & ",""GROUP_NAME"":""DC"",""FV"":[0,0,-1]}"
        End If
    Next i
    If nb > 0 Then Add "db/BODF", "{""Assign"":{" & SbJoin(buf, nb) & "}}"
    ' column forces on the load nodes (F13 a)
    Dim cbuf() As String
    nb = 0: ReDim buf(1 To nCol + 1)
    For c = 1 To nCol
        ReDim cbuf(1 To nCase): nIt = 0
        x = nX(NodeIdx(LOAD0 + c)): y = nY(NodeIdx(LOAD0 + c)): z = nZ(NodeIdx(LOAD0 + c))
        For m = 1 To nCase
            BaseToNodal m, c, w
            If Abs(w(1)) + Abs(w(2)) + Abs(w(3)) + Abs(w(4)) + Abs(w(5)) + Abs(w(6)) > EPS Then
                nIt = nIt + 1
                cbuf(nIt) = CnldItem(nIt, LcName(m), "AYAK", w)
            End If
            apF(m, 1) = apF(m, 1) + w(1): apF(m, 2) = apF(m, 2) + w(2): apF(m, 3) = apF(m, 3) + w(3)
            apF(m, 4) = apF(m, 4) + w(4) + y * w(3) - z * w(2)
            apF(m, 5) = apF(m, 5) + w(5) + z * w(1) - x * w(3)
            apF(m, 6) = apF(m, 6) + w(6) + x * w(2) - y * w(1)
        Next m
        If nIt > 0 Then
            SbPush buf, nb, QS(CStr(LOAD0 + c)) & ":{""ITEMS"":[" & SbJoin(cbuf, nIt) & "]}"
            nCnldN = nCnldN + 1: nCnldI = nCnldI + nIt
        End If
    Next c
    If nb > 0 Then Add "db/CNLD", "{""Assign"":{" & SbJoin(buf, nb) & "}}"
    ' fill (F13 c): the same items on every fill plate, so they are written once and repeated; cut by size (R3)
    ReDim items(1 To nCase + 4): ReDim prLc(1 To nCase + 4): ReDim prVal(1 To nCase + 4): nIt = 0
    For m = 1 To nCase
        pEV = -FacEV(m) * hFill * gFill
        If Abs(pEV) > EPS And nFillPl > 0 Then
            If ldSetup <> 2 Then
                nIt = nIt + 1
                items(nIt) = PresItem(nIt, csName(m), "EV", pEV)
                prLc(nIt) = csName(m): prVal(nIt) = pEV
            End If
            apF(m, 3) = apF(m, 3) + pEV * fillA
            apF(m, 4) = apF(m, 4) + pEV * fillAy: apF(m, 5) = apF(m, 5) - pEV * fillAx
        End If
    Next m
    ' setup 2: the unfactored fill on the shared EV cases
    For i = 1 To nShared
        If Not shDC(i) Then
            nIt = nIt + 1
            items(nIt) = PresItem(nIt, shNm(i), "EV", -hFill * gFill)
            prLc(nIt) = shNm(i): prVal(nIt) = -hFill * gFill
        End If
    Next i
    nPr = nIt
    If nIt > 0 Then
        it = SbJoin(items, nIt)
        ReDim buf(1 To 64): nb = 0: curLen = 0
        For i = 1 To nPlate
            If FillPlate(i) Then
                rec = QS(CStr(eId(i))) & ":{""ITEMS"":[" & it & "]}"
                If nb > 0 And curLen + Len(rec) > PRES_BYTES Then
                    Add "db/PRES", "{""Assign"":{" & SbJoin(buf, nb) & "}}": nPresReq = nPresReq + 1
                    ReDim buf(1 To 64): nb = 0: curLen = 0
                End If
                SbPush buf, nb, rec
                curLen = curLen + Len(rec) + 1
                nPresE = nPresE + 1: nPresI = nPresI + nIt
            End If
        Next i
        If nb > 0 Then Add "db/PRES", "{""Assign"":{" & SbJoin(buf, nb) & "}}": nPresReq = nPresReq + 1
    End If
    AddCombos
    AddEnvelopes
    Add "db/BCCT", "{""Assign"":{""1"":{""bSPT"":true,""bSPR"":true,""bGSPR"":true,""bCGLINK"":true,""bSSSF"":true,""bPSSF"":true,""bRLS"":true,""bCDOF"":false," & _
        """vBOUNDARY"":[" & BcctBound() & "],""vLOADANAL"":[" & BcctRows() & "]}}}"
End Sub

Private Sub RigdNote(keys As Object, slv As Object, ByVal master As Long, ByVal slave As Long)
    keys(master) = 1
    If slv.Exists(slave) Then Err.Raise vbObjectError + 57, , "Rigid links: node " & slave & " would be a slave twice (R2)."
    slv(slave) = master
End Sub

Private Sub SbPush(buf() As String, ByRef n As Long, ByVal s As String)
    n = n + 1
    If n > UBound(buf) Then ReDim Preserve buf(1 To 2 * UBound(buf))
    buf(n) = s
End Sub

Private Function SbJoin(buf() As String, ByVal n As Long) As String
    Dim a() As String, i As Long
    If n = 0 Then Exit Function
    If n = UBound(buf) Then SbJoin = Join(buf, ","): Exit Function
    ReDim a(1 To n)
    For i = 1 To n: a(i) = buf(i): Next i
    SbJoin = Join(a, ",")
End Function

' F15: per pier ENV_SER_<pier> (Servis), ENV_STR_<pier> (STR), ENV_DEP_<pier> (TKDY, H-TKDY) over its cases, for MIDAS_KAZIK
' and GSD_OKU; then ENV_STR and ENV_DEP over the cases of every pier of the model (owner 2026-12-29: one Dayanim and one Deprem
' per group; MIDAS_TEMEL_SEKIL reads these two names), written last so the numbers of the others do not move
Private Sub AddEnvelopes()
    Dim k As Long, e As Long, t As String
    For k = 1 To nPier
        If pierIn(k) Then
            For e = 1 To 3
                AddEnv t, EnvName(Choose(e, "ENV_SER", "ENV_STR", "ENV_DEP"), pierNm(k)), e, k
            Next e
        End If
    Next k
    AddEnv t, "ENV_STR", 2, 0
    AddEnv t, "ENV_DEP", 3, 0
    If t <> "" Then Add "db/LCOM-GEN", "{""Assign"":{" & t & "}}"
End Sub

' one envelope record added to t: the cases of kind e (1 Servis, 2 STR, 3 TKDY / H-TKDY) of pier k, k = 0 every pier; an
' envelope without a member is not written
Private Sub AddEnv(ByRef t As String, ByVal nm As String, ByVal e As Long, ByVal k As Long)
    Dim m As Long, its As String, kind As Long
    For m = 1 To nCase
        If k = 0 Or csPier(m) = k Then
            Select Case csCls(m)
                Case C_SER: kind = 1
                Case C_STRMAX, C_STR4MAX, C_STRMIN: kind = 2
                Case C_TKDY, C_HTKDY: kind = 3
                Case Else: kind = 0
            End Select
            If kind = e Then its = its & IIf(its = "", "", ",") & "{""ANAL"":""" & IIf(ldSetup = 2, "CB", "ST") & """,""LCNAME"":" & QS(csName(m)) & ",""FACTOR"":1}": nEnvMemW = nEnvMemW + 1
        End If
    Next m
    If its = "" Then Exit Sub
    nEnvW = nEnvW + 1
    t = t & IIf(t = "", "", ",") & QS(CStr(nCombW + nEnvW)) & ":{""NO"":" & nCombW + nEnvW & ",""NAME"":" & QS(nm) & ",""ACTIVE"":""ACTIVE"",""bCB"":true,""iTYPE"":1,""DESC"":"""",""vCOMB"":[" & its & "]}"
End Sub

' setup 2: one add combination per row, '<comb>_<pier>' = 1.0 x '<comb>_<pier>_A' + fDC x DC + fEV x EV (the -EQ copies for a
' case on the cracked set), written before the envelopes
Private Sub AddCombos()
    Dim m As Long, its As String, t As String, eq As Boolean, f As Double, nm As String
    If ldSetup <> 2 Then Exit Sub
    For m = 1 To nCase
        eq = IsSeismicCase(m)
        its = "{""ANAL"":""ST"",""LCNAME"":" & QS(LcName(m)) & ",""FACTOR"":1}": nCombMemW = nCombMemW + 1
        f = FacDC(m): nm = ShName(True, eq)
        If Abs(f) > EPS And nm <> "" Then its = its & ",{""ANAL"":""ST"",""LCNAME"":" & QS(nm) & ",""FACTOR"":" & JN(f) & "}": nCombMemW = nCombMemW + 1
        f = FacEV(m): nm = ShName(False, eq)
        If Abs(f) > EPS And nm <> "" Then its = its & ",{""ANAL"":""ST"",""LCNAME"":" & QS(nm) & ",""FACTOR"":" & JN(f) & "}": nCombMemW = nCombMemW + 1
        nCombW = nCombW + 1
        t = t & IIf(t = "", "", ",") & QS(CStr(nCombW)) & ":{""NO"":" & nCombW & ",""NAME"":" & QS(csName(m)) & ",""ACTIVE"":""ACTIVE"",""bCB"":" & IIf(COMB_BCB, "true", "false") & ",""iTYPE"":0,""DESC"":"""",""vCOMB"":[" & its & "]}"
    Next m
    If t <> "" Then Add "db/LCOM-GEN", "{""Assign"":{" & t & "}}"
End Sub

Private Function CombCount() As Long
    CombCount = nCombW + nEnvW
End Function

Private Function BcctRows() As String
    Dim s As String, m As Long
    For m = 1 To nCase
        s = s & IIf(s = "", "", ",") & "{""TYPE"":""ST"",""BGCNAME"":""" & IIf(IsSeismicCase(m), "EQ", "ST") & """,""LCNAME"":" & QS(LcName(m)) & "}"
    Next m
    For m = 1 To nShared
        s = s & ",{""TYPE"":""ST"",""BGCNAME"":""" & IIf(shEQ(m), "EQ", "ST") & """,""LCNAME"":" & QS(shNm(m)) & "}"
    Next m
    BcctRows = s & ",{""TYPE"":""MV"",""BGCNAME"":""ST""},{""TYPE"":""SM"",""BGCNAME"":""ST""},{""TYPE"":""ULAT"",""BGCNAME"":""EQ""},{""TYPE"":""THRSEV"",""BGCNAME"":""EQ""}," & _
        "{""TYPE"":""THNS"",""BGCNAME"":""UNCHANGED""},{""TYPE"":""PO"",""BGCNAME"":""UNCHANGED""}"
End Function

Private Function MatJ(ByVal no As Long, ByVal nm As String, ByVal den As Double) As String
    MatJ = QS(CStr(no)) & ":{""TYPE"":""CONC"",""NAME"":" & QS(nm) & ",""HE_SPEC"":0,""HE_COND"":0,""bMASS_DENS"":false,""DAMP_RAT"":0.05,""PARAM"":[{""P_TYPE"":2,""ELAST"":" & JN(eConc) & _
        ",""POISN"":0.2,""THERMAL"":0.00001,""DEN"":" & JN(den) & "}]}"
End Function

Private Function ThkJ(ByVal no As Long, ByVal t As Double, ByVal off As Double) As String
    ThkJ = QS(CStr(no)) & ":{""NAME"":" & QS(CStr(no)) & ",""TYPE"":""VALUE"",""bINOUT"":false,""T_IN"":" & JN(t) & ",""T_OUT"":0,""OFFSET"":" & IIf(Abs(off) > EPS, 2, 0) & ",""O_VALUE"":" & JN(off) & "}"
End Function

' uniform plate pressure in local z (negative = down on a footing with local z up)
Private Function PresItem(ByVal id As Long, ByVal lc As String, ByVal grp As String, ByVal p As Double) As String
    PresItem = "{""ID"":" & id & ",""LCNAME"":" & QS(lc) & ",""GROUP_NAME"":" & QS(grp) & ",""CMD"":""PRES"",""ELEM_TYPE"":""PLATE"",""FACE_EDGE_TYPE"":""FACE"",""DIRECTION"":""LZ"",""FORCES"":[" & JN(p) & ",0,0,0,0]}"
End Function

' nodal load with moments (MX proven live by MIDAS_USTYAPI, MY / MZ by the docs)
Private Function CnldItem(ByVal id As Long, ByVal lc As String, ByVal grp As String, w() As Double) As String
    CnldItem = "{""ID"":" & id & ",""LCNAME"":" & QS(lc) & ",""GROUP_NAME"":" & QS(grp) & ",""FX"":" & JN(w(1)) & ",""FY"":" & JN(w(2)) & ",""FZ"":" & JN(w(3)) & _
        ",""MX"":" & JN(w(4)) & ",""MY"":" & JN(w(5)) & ",""MZ"":" & JN(w(6)) & "}"
End Function

' colours of thickness 1 (footing): W rgb, HF rgb, HE rgb
Private Function ThkColor(ByVal id As Long) As String
    ThkColor = "106,67,0,255,192,87,106,67,0"
End Function

' one db/CO_T or db/CO_S record (the schema spells the opacity switch bBLEMD)
Private Function ColJ(ByVal key As String, ByVal c As String) As String
    Dim v As Variant
    v = Split(c, ",")
    ColJ = QS(key) & ":{""W_R"":" & v(0) & ",""W_G"":" & v(1) & ",""W_B"":" & v(2) & ",""HF_R"":" & v(3) & ",""HF_G"":" & v(4) & ",""HF_B"":" & v(5) & _
        ",""HE_R"":" & v(6) & ",""HE_G"":" & v(7) & ",""HE_B"":" & v(8) & ",""bBLEMD"":false,""FACT"":0.5}"
End Function

' record "key" of a GET answer (spaces removed) holds the 9 colour numbers, in any field order
Private Function ColHas(ByVal resp As String, ByVal key As String, ByVal c As String) As Boolean
    Dim p As Long, q As Long, rec As String, v As Variant, f As Variant, i As Long
    p = InStr(resp, """" & key & """:{")
    If p = 0 Then Exit Function
    q = InStr(p, resp, "}")
    If q = 0 Then Exit Function
    rec = Mid$(resp, p, q - p + 1)
    v = Split(c, ",")
    f = Array("W_R", "W_G", "W_B", "HF_R", "HF_G", "HF_B", "HE_R", "HE_G", "HE_B")
    For i = 0 To 8
        If InStr(rec, """" & f(i) & """:" & v(i) & ",") = 0 And InStr(rec, """" & f(i) & """:" & v(i) & "}") = 0 Then Exit Function
    Next i
    ColHas = True
End Function

' structure groups (F18, R4): KAZIK, TEMEL, KAZIK_RJT as the abutment builder; AYAK_BAG = the footing plates under the
' columns (E_LIST) with the load nodes and the footing nodes linked to them (N_LIST); a group without elements is skipped
Private Function GrupJ() As String
    Dim nmA As Variant, g As Long, i As Long, j As Long, c As Long, eL As String, nL As String, d As Object, s As String, inG As Boolean, k As Long, kv As Variant
    nmA = Array("KAZIK", "TEMEL", "KAZIK_RJT", "AYAK_BAG")
    For g = 0 To UBound(nmA)
        eL = "": Set d = CreateObject("Scripting.Dictionary")
        For i = 1 To eCnt
            Select Case nmA(g)
                Case "KAZIK": inG = (eKind(i) = 2)
                Case "TEMEL": inG = (eMem(i) = M_FOOT And eKind(i) = 1)
                Case "KAZIK_RJT": inG = (eKind(i) = 2) Or (eKind(i) = 1 And ePrj(i))
                Case "AYAK_BAG": inG = (eKind(i) = 1 And Not FillPlate(i))
            End Select
            If inG Then
                eL = eL & IIf(eL = "", "", ",") & eId(i)
                If nmA(g) <> "AYAK_BAG" Then
                    For j = 1 To IIf(eKind(i) = 1, eNn(i), 2)
                        d(eNds(i, j)) = 1
                    Next j
                End If
            End If
        Next i
        If nmA(g) = "KAZIK" Then
            For i = 0 To nP - 1: d(pileMaster(i)) = 1: Next i
        End If
        If nmA(g) = "AYAK_BAG" Then
            For c = 1 To nCol
                d(LOAD0 + c) = 1
                For Each kv In lkSet(c).Keys: d(CLng(kv)) = 1: Next kv
            Next c
        End If
        If eL <> "" Then
            nL = ""
            For Each kv In SortedLongKeys(d)
                nL = nL & IIf(nL = "", "", ",") & kv
            Next kv
            k = k + 1
            s = s & IIf(s = "", "", ",") & QS(CStr(k)) & ":{""NAME"":" & QS(CStr(nmA(g))) & ",""P_TYPE"":0,""N_LIST"":[" & nL & "],""E_LIST"":[" & eL & "]}"
        End If
    Next g
    nGrupW = k
    GrupJ = s
End Function

Private Sub Add(ByVal ep As String, ByVal body As String)
    payloads.Add Array("PUT", ep, body, False)
End Sub

' dry run: NNN_<table>.json (numbered from 000, R3) and summary.txt
Private Sub WritePayloads(ByVal dirPath As String)
    Dim i As Long, p As Variant, t0 As Double, ws As Double, mct As String, why As String
    t0 = Timer
    MakeDir dirPath
    outBytes = 0: presBytes = 0: maxReq = 0
    For i = 1 To payloads.Count
        p = payloads(i)
        WriteText dirPath & "\" & Format(i - 1, "000") & "_" & Replace(Replace(p(1), "db/", ""), "/", "_") & ".json", CStr(p(2))
        outBytes = outBytes + Len(CStr(p(2)))
        If p(1) = "db/PRES" Then presBytes = presBytes + Len(CStr(p(2)))
        If Len(CStr(p(2))) > maxReq Then maxReq = Len(CStr(p(2)))
    Next i
    mct = TemelMct(why)
    If mct <> "" Then WriteText dirPath & "\TEMEL_whole.mct", mct Else WriteText dirPath & "\TEMEL_whole_FALLBACK.txt", why
    ws = Timer - t0
    If ws < 0 Then ws = ws + 86400#
    WriteText dirPath & "\summary.txt", Summary(True) & "Dry run: payloads built in " & Format(prepSec, "0.0") & " s, written in " & Format(ws, "0.0") & " s (" & payloads.Count & " files)." & vbCrLf
End Sub

' ============================================================================
'  send and check (live; blocked while SIGN_MEASURED is False)
' ============================================================================
Private Function SendAll(Optional ByVal saveModel As Boolean = True) As String
    Dim rep As String, i As Long, p As Variant, resp As String, t0 As Single, cleanRep As String, mct As String, why As String, mctPath As String, mctNote As String, nApi As Long, tImp As Single, pjOld As String, rest As String, okImp As Boolean
    t0 = Timer
    If Not GetKey() Then SendAll = "FAIL: no MAPI key.": Exit Function
    McCloseHttp
    If Not Api("GET", "db/NODE", "", resp) Then SendAll = "FAIL: Civil NX does not answer (db/NODE): " & Left$(resp, 300): Exit Function
    If Not ModelOk(rep) Then SendAll = rep: Exit Function
    rep = ""
    mct = TemelMct(why)
    For i = 1 To payloads.Count
        If mct = "" Or Not InMct(CStr(payloads(i)(1))) Then nApi = nApi + 1
    Next i
    If mct <> "" Then
        ProgReset 3 + nApi + 8
        cleanRep = "No clean pass: the MCT import replaces the open model."
    ElseIf ModelIsEmpty() Then
        ProgReset 2 + nApi + 8
        cleanRep = "Clean pass skipped: the open model is empty."
    Else
        ProgReset 2 * (UBound(CleanTables()) + 1) + 2 + nApi + 8
        cleanRep = CleanModel()
    End If
    If Left$(cleanRep, 7) = "STOPPED" Then SendAll = cleanRep & vbCrLf & "Nothing was written.": Exit Function
    ' doc/IMPORTMXT replaces the whole model, so it runs before every table sent by API
    If mct <> "" Then
        mctPath = Environ$("TEMP") & "\midas_temel.mct"
        WriteText mctPath, mct
        If Not Api("GET", "db/PJCF", "", pjOld) Then pjOld = ""
        Prog "whole model (one MCT import, " & Format$(Len(mct) / 1024#, "0") & " kB)"
        tImp = Timer
        okImp = McApi("POST", "doc/IMPORTMXT", "{""Argument"":" & QS(mctPath) & "}", resp, 1, 3600000)
        If okImp Then
            Prog "check that nothing of the old model is left"
            rest = LeftOver()
            If rest <> "" Then
                ProgReset 2 * (UBound(CleanTables()) + 1) + 3 + nApi + 8
                cleanRep = CleanModel()
                If Left$(cleanRep, 7) = "STOPPED" Then SendAll = cleanRep & vbCrLf & "Model is incomplete; nothing saved.": Exit Function
                cleanRep = "The first import left records of the old model (" & rest & "): cleaned and imported again. " & cleanRep
                Prog "whole model (second MCT import)"
                okImp = McApi("POST", "doc/IMPORTMXT", "{""Argument"":" & QS(mctPath) & "}", resp, 1, 3600000)
            End If
        End If
        If okImp Then
            mctNote = "Whole model by one MCT import (" & Format$(SecSince(tImp), "0") & " s), " & nApi & " tables by API after it."
            PjBack pjOld
        ElseIf McStatus() = 400 Then
            ' the file was refused: every table by API, as before 2026-12-31
            mctNote = "The MCT import was refused (" & mctPath & "): " & Left$(resp, 200) & vbCrLf & "Every table was sent by API."
            mct = ""
            ProgReset 2 * (UBound(CleanTables()) + 1) + 1 + payloads.Count + 8
            cleanRep = CleanModel()
            If Left$(cleanRep, 7) = "STOPPED" Then SendAll = mctNote & vbCrLf & cleanRep & vbCrLf & "Model is incomplete; nothing saved.": Exit Function
        Else
            SendAll = cleanRep & vbCrLf & "FAIL: MCT import of the whole model (" & mctPath & "): " & Left$(resp, 300) & vbCrLf & "Model is incomplete; nothing saved."
            Exit Function
        End If
    Else
        mctNote = "No MCT (" & why & "): every table was sent by API."
    End If
    For i = 1 To payloads.Count
        p = payloads(i)
        If mct <> "" And InMct(CStr(p(1))) Then GoTo NextTable
        Prog "table " & i & "/" & payloads.Count & "  " & p(1) & "  " & Format$(Len(CStr(p(2))) / 1024#, "0") & " kB"
        If Not Api(CStr(p(0)), CStr(p(1)), CStr(p(2)), resp) Then
            SendAll = cleanRep & vbCrLf & "FAIL at step " & i & " (" & p(1) & "):" & vbCrLf & Left$(resp, 600) & vbCrLf & vbCrLf & "Model is incomplete; nothing saved."
            Exit Function
        End If
NextTable:
    Next i
    rep = ReadBack()
    Prog "save"
    If InStr(rep, "FAIL") > 0 Then
        rep = rep & "NOT SAVED: the read-back failed." & vbCrLf
    ElseIf Not saveModel Then
        rep = rep & "Not saved (saveModel = False)." & vbCrLf
    ElseIf Api("POST", "doc/SAVE", "{""Argument"":{}}", resp) Then
        rep = rep & "Saved (open model file)." & vbCrLf
    Else
        rep = rep & "FAIL save: " & Left$(resp, 300) & vbCrLf
    End If
    If warnText <> "" Then rep = rep & "WARNINGS:" & vbCrLf & warnText
    SendAll = cleanRep & vbCrLf & mctNote & vbCrLf & "All " & payloads.Count & " tables sent (" & Format(SecSince(t0), "0") & " s)." & vbCrLf & rep & vbCrLf & AppliedTable() & vbCrLf & OpenItems() & vbCrLf & SCRIPT_ID & " " & SCRIPT_VERSION & ", group " & grpNo & " " & grpName
End Function

Private Function SecSince(ByVal t0 As Single) As Double
    SecSince = Timer - t0
    If SecSince < 0 Then SecSince = SecSince + 86400#
End Function

' tables the MCT does not hold must be empty after the import, else a part of the old model is still there; the counts of the
' tables it holds are checked by the read-back
Private Function LeftOver() As String
    Dim t As Variant, resp As String
    For Each t In CleanTables()
        If Not InMct("db/" & t) Then
            If Not Api("GET", "db/" & t, "", resp) Then
                LeftOver = LeftOver & IIf(LeftOver = "", "", ", ") & t & " not readable"
            ElseIf TableHasRecords(resp, CStr(t)) Then
                LeftOver = LeftOver & IIf(LeftOver = "", "", ", ") & t
            End If
        End If
    Next t
End Function

' the import blanks the project info: the texts that stood there (address, ...) are written back before the macro's own ones
Private Sub PjBack(ByVal raw As String)
    Dim root As Object, r As Object, k As Variant, s As String, resp As String
    On Error GoTo Quit
    Set root = ParseJson(raw)
    If root Is Nothing Then Exit Sub
    If Not root.Exists("PJCF") Then Exit Sub
    Set r = root("PJCF")("1")
    For Each k In r.Keys
        If VarType(r(k)) = vbString And InStr("|FILE_NAME|DIR|FILE_SIZE|CREATED|MODIFIED|", "|" & k & "|") = 0 Then s = s & IIf(s = "", "", ",") & QS(CStr(k)) & ":" & QS(CStr(r(k)))
    Next k
    If s <> "" Then Call Api("PUT", "db/PJCF", "{""Assign"":{""1"":{" & s & "}}}", resp)
Quit:
End Sub

Private Function InMct(ByVal ep As String) As Boolean
    InMct = InStr(MCT_TABLES, "|" & Mid$(ep, 4) & "|") > 0
End Function

' ---------------------------------------------------------------------------
'  the whole model as one MCT (owner 2026-12-31), record forms of the Civil NX
'  exports models/MCT/ALT_1AS_T_P1.mct and 1AS_KA1_K.mct; every table but PRES is
'  written from its payload, the fill from prLc / prVal. A record the writer
'  does not know -> "" and the reason in why (then every table goes by API).
' ---------------------------------------------------------------------------
Private Sub MctLine(ByVal s As String)
    If mctCnt > UBound(mctBuf) Then ReDim Preserve mctBuf(0 To 2 * UBound(mctBuf) + 1)
    mctBuf(mctCnt) = s: mctCnt = mctCnt + 1
End Sub

' a long line broken at spaces with " \" (as Civil NX exports groups)
Private Sub MctLong(ByVal s As String)
    Dim cut As Long
    Do While Len(s) > 100
        cut = InStrRev(s, " ", 100)
        If cut <= 9 Then cut = InStr(101, s, " ")
        If cut = 0 Then Exit Do
        MctLine Left$(s, cut - 1) & " \"
        s = "        " & Mid$(s, cut + 1)
    Loop
    MctLine s
End Sub

Private Function MctN(ByVal v As Variant) As String
    If VarType(v) = vbBoolean Then MctN = IIf(v, "YES", "NO") Else MctN = JN(CDbl(v))
End Function

' a name inside an MCT line: a comma, a semicolon or a letter outside ASCII would break the record
Private Function MctT(ByVal v As Variant) As String
    Dim i As Long, c As Long
    MctT = CStr(v)
    For i = 1 To Len(MctT)
        c = AscW(Mid$(MctT, i, 1)) And &HFFFF&
        If c < 32 Or c > 126 Or c = 44 Or c = 59 Then mctBad = "the name '" & MctT & "' cannot stand in an MCT": Exit Function
    Next i
End Function

' every value of an array field, ", " before each one
Private Function MctAll(ByVal r As Object, ByVal f As String) As String
    Dim a As Variant, i As Long
    a = r(f)
    For i = LBound(a) To UBound(a): MctAll = MctAll & ", " & MctN(a(i)): Next i
End Function

' the first n values of an array field, ", " before each one
Private Function MctFirst(ByVal r As Object, ByVal f As String, ByVal n As Long) As String
    Dim a As Variant, i As Long
    a = r(f)
    For i = LBound(a) To LBound(a) + n - 1: MctFirst = MctFirst & ", " & MctN(a(i)): Next i
End Function

' node / element numbers as MCT ranges, a space between: 1to790 791to1318by17 1320
Private Function MctRng(ByVal arr As Variant) As String
    Dim a() As Long, n As Long, i As Long, j As Long, t As Long, st As Long, o As String
    If Not IsArray(arr) Then Exit Function
    n = UBound(arr) - LBound(arr) + 1
    If n < 1 Then Exit Function
    ReDim a(1 To n)
    For i = 1 To n: a(i) = CLng(arr(LBound(arr) + i - 1)): Next i
    For i = 2 To n                                  ' insertion sort: the lists come nearly sorted
        t = a(i): j = i - 1
        Do While j >= 1
            If a(j) <= t Then Exit Do
            a(j + 1) = a(j): j = j - 1
        Loop
        a(j + 1) = t
    Next i
    i = 1
    Do While i <= n
        j = i
        If i + 2 <= n Then
            st = a(i + 1) - a(i)
            Do While j < n
                If a(j + 1) - a(j) <> st Then Exit Do
                j = j + 1
            Loop
        End If
        If j - i >= 2 Then
            o = o & " " & a(i) & "to" & a(j) & IIf(st = 1, "", "by" & st)
            i = j + 1
        Else
            o = o & " " & a(i)
            i = i + 1
        End If
    Loop
    MctRng = Mid$(o, 2)
End Function

Private Function TemelMct(ByRef why As String) As String
    Dim tabs As Object, i As Long, j As Long, n As Long, p As Variant, t As String, d As Object, asg As Object, td As Object, k As Variant, r As Object, b As Object, x As Object
    Dim a As Variant, s As String, v As Variant, lc As String, sw As Object, nl As Object, pr As Object, c As Collection, fp() As Long, runs As Variant
    why = "": mctBad = ""
    Set tabs = CreateObject("Scripting.Dictionary")
    For i = 1 To payloads.Count
        p = payloads(i): t = Mid$(CStr(p(1)), 4)
        If t <> "PRES" And InMct(CStr(p(1))) Then
            Set d = ParseJson(CStr(p(2)))
            If d Is Nothing Then why = "payload " & i & " (" & t & ") does not parse": Exit Function
            If Not tabs.Exists(t) Then tabs.Add t, CreateObject("Scripting.Dictionary")
            Set td = tabs(t): Set asg = d("Assign")
            For Each k In asg.Keys: Set td(k) = asg(k): Next k
        End If
    Next i
    For Each v In Array("UNIT", "STYP", "MATL", "SECT", "THIK", "NODE", "ELEM", "GRUP", "BNGR", "LDGR", "NSPR", "RIGD", "ELNK", "SECF", "STLD")
        If Not tabs.Exists(v) Then why = "no " & v & " table": Exit Function
    Next v
    ReDim mctBuf(0 To 16383): mctCnt = 0

    Set r = tabs("UNIT")("1")
    MctLine "*UNIT    ; Unit System": MctLine "   " & r("FORCE") & ", " & r("DIST") & ", " & r("HEAT") & ", " & r("TEMPER")
    Set r = tabs("STYP")("1")
    ' columns of the exports: iSTYP, iMASS, iSMAS, bMASSOFFSET, bSELFWEIGHT, GRAV, TEMPER, bALIGNBEAM, bALIGNSLAB, bROTRIGID, nMassAtNode;
    ' measured 2026-12-31: the fourth column is the opposite of the API field bMASSOFFSET (API false = YES)
    MctLine "*STRUCTYPE    ; Structure Type"
    MctLine "   " & MctN(r("STYP")) & ", " & MctN(r("MASS")) & ", " & MctN(r("SMASS")) & ", " & IIf(r("bMASSOFFSET"), "NO", "YES") & ", " & MctN(r("bSELFWEIGHT")) & ", " & _
            MctN(r("GRAV")) & ", " & MctN(r("TEMP")) & ", " & MctN(r("bALIGNBEAM")) & ", " & MctN(r("bALIGNSLAB")) & ", NO, 1"
    MctLine "*NODE    ; Nodes"
    Set td = tabs("NODE")
    For Each k In td.Keys
        Set r = td(k): MctLine "   " & k & ", " & MctN(r("X")) & ", " & MctN(r("Y")) & ", " & MctN(r("Z"))
    Next k
    MctLine "*ELEMENT    ; Elements"
    Set td = tabs("ELEM")
    For Each k In td.Keys
        Set r = td(k)
        Select Case r("TYPE")
            Case "BEAM": MctLine "   " & k & ", BEAM, " & MctN(r("MATL")) & ", " & MctN(r("SECT")) & MctFirst(r, "NODE", 2) & ", " & MctN(r("ANGLE")) & ", " & MctN(r("STYPE"))
            Case "PLATE": MctLine "   " & k & ", PLATE, " & MctN(r("MATL")) & ", " & MctN(r("SECT")) & MctFirst(r, "NODE", 4) & ", " & MctN(r("STYPE")) & ", 0"
            Case Else: why = "element " & k & " type " & r("TYPE"): Exit Function
        End Select
    Next k
    MctLine "*GROUP    ; Group"
    Set td = tabs("GRUP")
    For Each k In td.Keys
        Set r = td(k): MctLong "   " & MctT(r("NAME")) & ", " & MctRng(r("N_LIST")) & ", " & MctRng(r("E_LIST")) & ", " & MctN(r("P_TYPE"))
    Next k
    MctLine "*BNDR-GROUP    ; Boundary Group"
    Set td = tabs("BNGR")
    For Each k In td.Keys
        Set r = td(k): MctLine "   " & MctT(r("NAME")) & ", " & MctN(r("AUTOTYPE"))
    Next k
    MctLine "*LOAD-GROUP    ; Load Group"
    Set td = tabs("LDGR")
    For Each k In td.Keys
        Set r = td(k): MctLine "   " & MctT(r("NAME"))
    Next k
    MctLine "*MATERIAL    ; Material"
    Set td = tabs("MATL")
    For Each k In td.Keys
        Set r = td(k): a = r("PARAM"): Set x = a(LBound(a))
        If CLng(x("P_TYPE")) <> 2 Then why = "material " & k & " P_TYPE " & x("P_TYPE"): Exit Function
        MctLine "   " & k & ", " & r("TYPE") & ", " & MctT(r("NAME")) & ", " & MctN(r("HE_SPEC")) & ", " & MctN(r("HE_COND")) & ", , C, " & MctN(r("bMASS_DENS")) & ", " & MctN(r("DAMP_RAT")) & _
                ", 2, " & MctN(x("ELAST")) & ", " & MctN(x("POISN")) & ", " & MctN(x("THERMAL")) & ", " & MctN(x("DEN")) & ", 0"
    Next k
    MctLine "*SECTION    ; Section"
    Set td = tabs("SECT")
    For Each k In td.Keys
        Set r = td(k)
        If r("SECTTYPE") <> "DBUSER" Then why = "section " & k & " type " & r("SECTTYPE"): Exit Function
        Set b = r("SECT_BEFORE"): Set x = b("SECT_I")
        MctLine "   " & k & ", DBUSER, " & MctT(r("SECT_NAME")) & ", " & b("OFFSET_PT") & ", " & MctN(b("OFFSET_CENTER")) & ", " & MctN(b("USER_OFFSET_REF")) & ", " & _
            MctN(b("HORZ_OFFSET_OPT")) & ", " & MctN(b("USERDEF_OFFSET_YI")) & ", " & MctN(b("VERT_OFFSET_OPT")) & ", " & MctN(b("USERDEF_OFFSET_ZI")) & ", " & _
            MctN(b("USE_SHEAR_DEFORM")) & ", " & MctN(b("USE_WARPING_EFFECT")) & ", " & b("SHAPE") & ", " & MctN(b("DATATYPE")) & MctAll(x, "vSIZE")
    Next k
    MctLine "*THICKNESS    ; Thickness"
    Set td = tabs("THIK")
    For Each k In td.Keys
        Set r = td(k)
        If r("TYPE") <> "VALUE" Or CBool(r("bINOUT")) Or CDbl(r("OFFSET")) <> 0 Then why = "thickness " & k & " form": Exit Function
        MctLine "   " & k & ", VALUE, " & MctT(r("NAME")) & ", YES, " & MctN(r("T_IN")) & ", 0, NO, -1, 0"
    Next k
    MctLine "*STLDCASE    ; Static Load Cases"
    Set td = tabs("STLD")
    For Each k In td.Keys
        Set r = td(k): MctLine "   " & MctT(r("NAME")) & ", " & r("TYPE") & ", "
    Next k
    MctLine "*SPRING    ; Point Spring Supports"
    Set td = tabs("NSPR")
    For Each k In td.Keys
        Set r = td(k): a = r("ITEMS")
        For j = LBound(a) To UBound(a)
            Set x = a(j)
            If x("TYPE") <> "LINEAR" Then why = "spring " & k & " type " & x("TYPE"): Exit Function
            MctLine "   " & k & ", LINEAR" & MctAll(x, "F_S") & MctAll(x, "SDR") & ", " & MctN(x("DAMPING")) & MctAll(x, "Cr") & ", " & MctT(x("GROUP_NAME")) & ", " & MctN(x("FormType")) & ", " & MctN(x("EFFAREA")) & MctAll(x, "DK")
        Next j
    Next k
    MctLine "*ELASTICLINK    ; Elastic Link"
    Set td = tabs("ELNK")
    For Each k In td.Keys
        Set r = td(k)
        If r("LINK") <> "RIGID" Then why = "elastic link " & k & " type " & r("LINK"): Exit Function
        MctLine "   " & k & MctFirst(r, "NODE", 2) & ", RIGID, " & MctN(r("ANGLE")) & ", NO, 0, 0, " & MctT(r("BNGR_NAME"))
    Next k
    MctLine "*RIGIDLINK    ; Rigid Link"
    Set td = tabs("RIGD")
    For Each k In td.Keys
        Set r = td(k): a = r("ITEMS")
        For j = LBound(a) To UBound(a)
            Set x = a(j): MctLong "   " & k & ", " & MctN(x("DOF")) & ", " & MctRng(x("S_NODE")) & ", " & MctT(x("GROUP_NAME"))
        Next j
    Next k
    MctLine "*SECT-SCALE    ; Section Stiffness Scale Factor"
    Set td = tabs("SECF")
    For Each k In td.Keys
        Set r = td(k): a = r("ITEMS")
        For j = LBound(a) To UBound(a)
            Set x = a(j)
            If CBool(x("bDiffIJ")) Then why = "section factor " & k & " differs at I and J": Exit Function
            MctLine "   " & k & ", " & MctN(x("AREA_SF")) & ", " & MctN(x("ASY_SF")) & ", " & MctN(x("ASZ_SF")) & ", " & MctN(x("IXX_SF")) & ", " & MctN(x("IYY_SF")) & ", " & MctN(x("IZZ_SF")) & ", " & _
                    MctN(x("WGT_SF")) & ", " & MctT(x("GROUP_NAME")) & ", " & MctN(x("IPART")) & ", NO"
        Next j
    Next k
    ' loads, one block per case: self weight, column forces, fill
    Set sw = CreateObject("Scripting.Dictionary"): Set nl = CreateObject("Scripting.Dictionary"): Set pr = CreateObject("Scripting.Dictionary")
    If tabs.Exists("BODF") Then
        Set td = tabs("BODF")
        For Each k In td.Keys
            Set r = td(k)
            If sw.Exists(r("LCNAME")) Then why = "two self-weight records in " & r("LCNAME"): Exit Function
            sw(r("LCNAME")) = "   " & Mid$(MctAll(r, "FV"), 3) & ", " & MctT(r("GROUP_NAME"))
        Next k
    End If
    If tabs.Exists("CNLD") Then
        Set td = tabs("CNLD")
        For Each k In td.Keys
            Set r = td(k): a = r("ITEMS")
            For j = LBound(a) To UBound(a)
                Set x = a(j)
                If Not nl.Exists(x("LCNAME")) Then nl.Add x("LCNAME"), New Collection
                Set c = nl(x("LCNAME"))
                c.Add "   " & k & ", " & MctN(x("FX")) & ", " & MctN(x("FY")) & ", " & MctN(x("FZ")) & ", " & MctN(x("MX")) & ", " & MctN(x("MY")) & ", " & MctN(x("MZ")) & ", " & MctT(x("GROUP_NAME")) & ", "
            Next j
        Next k
    End If
    If nPr > 0 And nPresE > 0 Then
        ReDim fp(1 To nPresE)
        For i = 1 To nPlate
            If FillPlate(i) Then n = n + 1: fp(n) = eId(i)
        Next i
        runs = Split(MctRng(fp), " ")
        For i = 1 To nPr: pr(prLc(i)) = prVal(i): Next i
        If pr.Count <> nPr Then why = "two fill pressures in one case": Exit Function
    End If
    Set td = tabs("STLD")
    For Each k In td.Keys
        lc = td(k)("NAME")
        If sw.Exists(lc) Or nl.Exists(lc) Or pr.Exists(lc) Then
            MctLine "*USE-STLD, " & lc
            If sw.Exists(lc) Then MctLine "*SELFWEIGHT    ; Self Weight": MctLine CStr(sw(lc))
            If nl.Exists(lc) Then
                MctLine "*CONLOAD    ; Nodal Loads"
                Set c = nl(lc)
                For j = 1 To c.Count: MctLine CStr(c(j)): Next j
            End If
            If pr.Exists(lc) Then
                MctLine "*PRESSURE    ; Pressure Loads"
                For Each v In runs
                    MctLine "   " & v & ", PRES , PLATE, FACE, LZ, 0, 0, 0, NO, " & JN(CDbl(pr(lc))) & ", 0, 0, 0, 0, EV, 0"
                Next v
            End If
        End If
    Next k
    MctLine "*ENDDATA"
    If mctBad <> "" Then why = mctBad: Exit Function
    ReDim Preserve mctBuf(0 To mctCnt - 1)
    TemelMct = Join(mctBuf, vbCrLf) & vbCrLf
    Erase mctBuf
End Function

' read back every table written and compare counts and key values; any FAIL = the model is not saved
Private Function ReadBack() As String
    Dim r As String, resp As String, raw As String, i As Long, miss As String, dup As String, bad As String, n As Long
    r = "Read-back:" & vbCrLf
    Prog "read-back nodes"
    If RbGet("db/NODE", resp, r) Then r = r & RbN("nodes", CountOf(resp, """X"":"), nCnt)
    Prog "read-back elements"
    If RbGet("db/ELEM", resp, r) Then r = r & RbN("elements", CountOf(resp, """TYPE"":"), eCnt) & RbN("plates", CountOf(resp, """TYPE"":""PLATE"""), nPlate)
    If RbGet("db/THIK", resp, r) Then r = r & RbN("thickness records", CountOf(resp, """T_IN"":"), 1)
    Prog "read-back groups"
    If RbGet("db/GRUP", resp, r) Then r = r & RbN("structure groups", CountOf(resp, """E_LIST"":"), nGrupW)
    If RbGet("db/BNGR", resp, r) Then r = r & "  boundary groups Sismik / Statik" & IIf(nSet = 2, " / YAY_ST / YAY_EQ", "") & " " & _
        IIf(InStr(resp, """Sismik""") > 0 And InStr(resp, """Statik""") > 0 And (nSet = 1 Or (InStr(resp, """YAY_ST""") > 0 And InStr(resp, """YAY_EQ""") > 0)), "OK", "FAIL") & vbCrLf
    Prog "read-back supports"
    r = r & SpringCheck()
    If RbGet("db/RIGD", resp, r) Then r = r & RbN("rigid link records", CountOf(resp, """S_NODE"":"), nRigdRec) & RbN("rigid link slaves", SlaveCount(resp), nRigdSlv)
    If RbGet("db/ELNK", resp, r) Then r = r & RbN("pile links (rigid elastic)", CountOf(resp, """LINK"":""RIGID"""), nP)
    If RbGet("db/SECF", resp, r) Then r = r & RbN("pile stiffness factor records", CountOf(resp, """IYY_SF"":"), 1)
    Prog "read-back colours"
    If RbGet("db/CO_T", resp, r) Then r = r & "  footing thickness colour: " & IIf(ColHas(resp, "1", ThkColor(1)), "OK", "FAIL") & vbCrLf
    If RbGet("db/CO_S", resp, r) Then r = r & "  pile section colour: " & IIf(ColHas(resp, "1", PILE_COLOR), "OK", "FAIL") & vbCrLf
    Prog "read-back load groups and cases"
    If RbGet("db/LDGR", resp, r) Then
        miss = ""
        If InStr(resp, """NAME"":""AYAK""") = 0 Then miss = miss & " AYAK"
        If InStr(resp, """NAME"":""DC""") = 0 Then miss = miss & " DC"
        If InStr(resp, """NAME"":""EV""") = 0 Then miss = miss & " EV"
        r = r & RbN("load groups", CountOf(resp, """NAME"":"), 3) & IIf(miss = "", "", "  load groups missing:" & miss & "  FAIL" & vbCrLf)
    End If
    ' R1: RbGet removes every space, so the names are compared without their spaces
    If RbGet("db/STLD", resp, r) Then
        miss = ""
        For i = 1 To nCase
            If InStr(resp, """NAME"":" & QS(Replace(LcName(i), " ", ""))) = 0 Then miss = miss & " " & LcName(i)
        Next i
        For i = 1 To nShared
            If InStr(resp, """NAME"":" & QS(shNm(i))) = 0 Then miss = miss & " " & shNm(i)
        Next i
        r = r & RbN("load cases", CountOf(resp, """NAME"":"), nCase + nShared) & IIf(miss = "", "", "  load cases missing:" & miss & "  FAIL" & vbCrLf)
    End If
    Prog "read-back loads"
    If RbGet("db/BODF", resp, r) Then
        dup = ""
        For i = 1 To nCase
            If CountOf(resp, """LCNAME"":" & QS(Replace(LcName(i), " ", ""))) > 1 Then dup = dup & " " & LcName(i)
        Next i
        r = r & RbN("self-weight records", CountOf(resp, """FV"":"), nBodfW) & IIf(dup = "", "", "  more than one self-weight record in:" & dup & "  FAIL" & vbCrLf)
    End If
    If Api("GET", "db/CNLD", "", raw) Then
        resp = Replace(Replace(raw, " ", ""), "\/", "/")
        r = r & RbN("load nodes with loads", CountOf(resp, """ITEMS"":"), nCnldN) & RbN("nodal load items", CountOf(resp, """FX"":"), nCnldI) & CnldSums(raw)
    Else
        r = r & "  db/CNLD not readable  FAIL" & vbCrLf
    End If
    r = r & PresSample()
    Prog "read-back combinations"
    If RbGet("db/LCOM-GEN", resp, r) Then
        r = r & RbN(IIf(ldSetup = 2, "combinations + envelopes", "envelopes"), CountOf(resp, """iTYPE"":"), CombCount())
        ' review 2026-11-30: a member dropped from vCOMB would pass the envelope count, so the members are counted too
        If ldSetup = 2 Then
            r = r & RbN("combinations", CountOf(resp, """iTYPE"":0"), nCombW) & RbN("combination members", CountOf(resp, """ANAL"":""ST"""), nCombMemW) & _
                RbN("envelope members", CountOf(resp, """ANAL"":""CB"""), nEnvMemW)
        Else
            r = r & RbN("envelope members", CountOf(resp, """ANAL"":""ST"""), nEnvMemW)
        End If
    End If
    If RbGet("db/BCCT", resp, r) Then
        r = r & RbN("cases on the cracked boundary set EQ", CountOf(resp, """TYPE"":""ST"",""BGCNAME"":""EQ"""), nSeisW) & _
            RbN("cases on the boundary set ST", CountOf(resp, """TYPE"":""ST"",""BGCNAME"":""ST"""), nCase + nShared - nSeisW)
    End If
    ReadBack = r
End Function

' slaves listed in every S_NODE array of a RIGD answer (spaces removed)
Private Function SlaveCount(ByVal resp As String) As Long
    Dim p As Long, q As Long, a As String
    p = InStr(resp, """S_NODE"":[")
    Do While p > 0
        q = InStr(p, resp, "]")
        If q = 0 Then Exit Do
        a = Mid$(resp, p + 10, q - p - 10)
        If Len(a) > 0 Then SlaveCount = SlaveCount + CountOf(a, ",") + 1
        p = InStr(q, resp, """S_NODE"":[")
    Loop
End Function

' per case: sums of the six nodal components read back against the ones sent
' number of a parsed JSON answer: a Double from a db GET (never through CStr: decimal comma), a String from post/TABLE
Private Function NumV(ByVal v As Variant) As Double
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbString Then NumV = Val(v) Else NumV = CDbl(v)
End Function

Private Function CnldSums(ByVal raw As String) As String
    Dim root As Object, tb As Object, nd As Variant, its As Variant, i As Long, m As Long, k As Variant, got As Object, sent As Object, w(1 To 6) As Double
    Dim c As Long, a As Variant, j As Long, bad As Long, comp As Variant
    On Error GoTo Quit
    Set root = ParseJson(raw)
    If root Is Nothing Then GoTo Quit
    For Each k In root.Keys
        If UCase$(CStr(k)) = "CNLD" Then Set tb = root(k)
    Next k
    If tb Is Nothing Then GoTo Quit
    Set got = CreateObject("Scripting.Dictionary"): Set sent = CreateObject("Scripting.Dictionary")
    comp = Array("FX", "FY", "FZ", "MX", "MY", "MZ")
    For Each nd In tb.Keys
        its = tb(nd)("ITEMS")
        For i = LBound(its) To UBound(its)
            k = Replace(CStr(its(i)("LCNAME")), " ", "")
            If Not got.Exists(k) Then got(k) = Array(0#, 0#, 0#, 0#, 0#, 0#)
            a = got(k)
            For j = 0 To 5: a(j) = a(j) + NumV(its(i)(comp(j))): Next j
            got(k) = a
        Next i
    Next nd
    For m = 1 To nCase
        a = Array(0#, 0#, 0#, 0#, 0#, 0#)
        For c = 1 To nCol
            BaseToNodal m, c, w
            For j = 0 To 5: a(j) = a(j) + w(j + 1): Next j
        Next c
        k = Replace(LcName(m), " ", "")
        If Not got.Exists(k) Then
            ' a case whose six components are all zero sends no CNLD item
            For j = 0 To 5
                If Abs(a(j)) > 0.01 Then bad = bad + 1: Exit For
            Next j
        Else
            For j = 0 To 5
                If Abs(got(k)(j) - a(j)) > 0.01 + 0.0001 * Abs(a(j)) Then bad = bad + 1: Exit For
            Next j
        End If
    Next m
    CnldSums = "  nodal load sums FX..MZ per case equal to the sent ones: " & IIf(bad = 0, nCase & " / " & nCase & " OK", bad & " case(s) differ  FAIL") & vbCrLf
    Exit Function
Quit:
    CnldSums = "  nodal load sums per case: CNLD answer could not be parsed  FAIL" & vbCrLf
End Function

' R3: no GET of the whole PRES table; a sample of fill plates read by key (single-key GET is not measured yet, M5),
' so an unreadable sample is a note, not a FAIL; the reaction totals of L2 are the real check
Private Function PresSample() As String
    Dim i As Long, n As Long, ok As Long, resp As String, ids As Collection, id As Variant, want As Long
    If nPresE = 0 Then PresSample = "  fill pressures: none written" & vbCrLf: Exit Function
    want = nPresI \ nPresE
    Set ids = New Collection
    For i = 1 To nPlate
        If FillPlate(i) Then
            n = n + 1
            If n = 1 Or n = nPresE \ 2 Or n = nPresE Then ids.Add eId(i)
        End If
    Next i
    n = 0
    For Each id In ids
        If Api("GET", "db/PRES/" & id, "", resp) Then
            n = n + 1
            If CountOf(Replace(resp, " ", ""), """CMD"":") = want Then ok = ok + 1
        End If
    Next id
    If n = 0 Then
        PresSample = "  fill pressures: sample by key not readable (not checked; " & nPresE & " plates x " & want & " items sent)" & vbCrLf
    Else
        PresSample = "  fill pressures, sample of " & n & " plate(s) by key: " & ok & " with " & want & " items" & IIf(ok = n, "", "  FAIL") & vbCrLf
    End If
End Function

Private Function RbGet(ByVal ep As String, ByRef resp As String, ByRef r As String) As Boolean
    If Api("GET", ep, "", resp) Then
        resp = Replace(Replace(resp, " ", ""), "\/", "/")
        RbGet = True
    Else
        r = r & "  " & ep & " not readable  FAIL" & vbCrLf
    End If
End Function

Private Function RbN(ByVal what As String, ByVal n As Long, ByVal want As Long) As String
    RbN = "  " & what & " " & n & " / " & want & IIf(n = want, "", "  FAIL") & vbCrLf
End Function

' piles: one spring record per pile node; every item's SDx / SDy / SDz against the payload (py-springs-plan 4)
Private Function SpringCheck() As String
    Dim resp As String, n As Long, i As Long, p As Long, q As Long, seg As String, t As Long, a As Long, b As Long, nums As Variant, k As Long
    Dim nCmp As Long, nBad As Long, nShort As Long, bad As String, v As Double, w As Double
    If Not Api("GET", "db/NSPR", "", resp) Then SpringCheck = "  springs: FAIL (db/NSPR not readable)" & vbCrLf: Exit Function
    resp = Replace(Replace(Replace(resp, " ", ""), vbCr, ""), vbLf, "")
    n = CountOf(resp, """ITEMS"":")
    SpringCheck = "  pile springs " & n & " / " & nSpring & IIf(n = nSpring, "", "  FAIL") & vbCrLf
    For i = 1 To nSpring
        p = InStr(1, resp, """" & sprId(i) & """:{""ITEMS"":[", vbBinaryCompare)
        If p = 0 Then
            nShort = nShort + nSet
        Else
            q = InStr(p + 12, resp, """ITEMS"":[", vbBinaryCompare)
            If q = 0 Then q = Len(resp) + 1
            seg = Mid$(resp, p, q - p)
            a = 1
            For t = 1 To nSet
                a = InStr(a, seg, """SDR"":[", vbBinaryCompare)
                If a = 0 Then nShort = nShort + 1: Exit For
                b = InStr(a, seg, "]", vbBinaryCompare)
                nums = Split(Mid$(seg, a + 7, b - a - 7), ",")
                For k = 1 To 3
                    v = Val(nums(k - 1)): w = sprV(i, t, k)
                    nCmp = nCmp + 1
                    If Abs(v - w) > 0.000001 * Max2(1#, Abs(w)) Then
                        nBad = nBad + 1
                        If Len(bad) < 200 Then bad = bad & " " & sprId(i) & "/" & t & "/" & k
                    End If
                Next k
                a = b
            Next t
        End If
    Next i
    SpringCheck = SpringCheck & "  spring values " & nCmp & " compared, " & nBad & " differ" & IIf(nShort > 0, ", " & nShort & " item(s) missing in the read-back", "") & _
        IIf(nBad + nShort > 0, "  FAIL" & bad, "") & vbCrLf
End Function

Private Function ModelIsEmpty() As Boolean
    Dim t As Variant, resp As String
    For Each t In Array("NODE", "ELEM", "MATL", "STLD")
        If Not Api("GET", "db/" & t, "", resp) Then Exit Function
        If TableHasRecords(resp, CStr(t)) Then Exit Function
    Next t
    ModelIsEmpty = True
End Function

' do not wipe a bridge, superstructure or abutment model by mistake (any case: the builders write the PJCF comment through Pj, in capitals)
Private Function ModelOk(ByRef msg As String) As Boolean
    Dim p As String, txt As String
    ModelOk = True
    If Not Api("GET", "db/PJCF", "", p) Then Exit Function
    If InStr(1, p, "midas-ustyapi-build", vbTextCompare) > 0 Or InStr(1, p, "midas-bridge-build", vbTextCompare) > 0 Then
        txt = "The model open in Civil NX was built by " & IIf(InStr(1, p, "midas-ustyapi-build", vbTextCompare) > 0, "MIDAS_USTYAPI", "MIDAS_KOPRU") & ", not by this macro."
    ElseIf InStr(1, p, "midas-abutment-build", vbTextCompare) > 0 Then
        txt = "The model open in Civil NX is an abutment model (MIDAS_KENARAYAK)."
    Else
        Exit Function
    End If
    If askUser Then
        If UiMsg(txt & vbCrLf & vbCrLf & "WIPE it anyway?", vbYesNo + vbExclamation + vbDefaultButton2, MSG_TITLE) = vbYes Then Exit Function
    End If
    msg = "STOPPED: " & txt & " Nothing was changed. Open an empty file or a foundation model."
    ModelOk = False
End Function

Private Function CleanTables() As Variant
    CleanTables = Array("LCOM-CONC", "LCOM-GEN", "BCCT", "EIGV", "SPLC", "SPFC", "PRES", "CNLD", "BODF", "STLD", "LDGR", "PSSF", "SECF", "NSPR", "ELNK", "RIGD", "CONS", "BNGR", "GRUP", "ELEM", "NODE", "THIK", "SECT", "MATL")
End Function

Private Function CleanModel() As String
    Dim t As Variant, resp As String, remain As String, nTry As Long, leftTbl As Collection, keys As String
    Set leftTbl = New Collection
    For Each t In CleanTables(): leftTbl.Add CStr(t): Next t
    For nTry = 1 To 3
        If nTry > 1 Then
            For Each t In leftTbl
                Prog "clean pass " & nTry & "  delete by key " & t
                If Api("GET", "db/" & t, "", resp) Then
                    keys = TopKeys(resp)
                    If keys <> "" Then Call Api("DELETE", "db/" & t, "{""Argument"":[" & keys & "]}", resp)
                End If
            Next t
        Else
            For Each t In leftTbl
                Prog "clean pass 1  delete " & t
                Call Api("DELETE", "db/" & t, "{}", resp)
            Next t
        End If
        remain = ""
        Set leftTbl = New Collection
        For Each t In CleanTables()
            Prog "clean pass " & nTry & "  check " & t
            If Not Api("GET", "db/" & t, "", resp) Then
                remain = remain & "  " & t & " (cannot read: " & Left$(resp, 80) & ")" & vbCrLf
                leftTbl.Add CStr(t)
            ElseIf TableHasRecords(resp, CStr(t)) Then
                remain = remain & "  " & t & vbCrLf
                leftTbl.Add CStr(t)
            End If
        Next t
        If remain = "" Then Exit For
    Next nTry
    If remain = "" Then
        CleanModel = "Clean pass: OK (" & (UBound(CleanTables()) + 1) & " tables deleted and read back empty)."
    Else
        CleanModel = "STOPPED: the clean pass could not empty the model open in Civil NX. Still holding records:" & vbCrLf & remain & _
            "Delete them by hand in Civil NX (or open an empty model) and run again."
    End If
End Function

' ============================================================================
'  texts
' ============================================================================
Private Function Summary(ByVal full As Boolean) As String
    Dim s As String, k As Long, m As Long, nCls(1 To 6) As Long, longest As String, nIn As Long, inL As String, outL As String, nm As Long
    For m = 1 To nCase
        nCls(csCls(m)) = nCls(csCls(m)) + 1
        If Len(csName(m)) > Len(longest) Then longest = csName(m)
    Next m
    For k = 1 To nPier
        If pierIn(k) Then
            nIn = nIn + 1: inL = inL & IIf(inL = "", "", ", ") & pierNm(k) & " (" & pierNCase(k) & ")"
        Else
            outL = outL & IIf(outL = "", "", ", ") & pierNm(k)
        End If
    Next k
    If Not SIGN_MEASURED Then s = "PROVISIONAL: SIGN_MEASURED = False; live builds are blocked." & vbCrLf
    If nSet = 2 And Not TWO_SETS_MEASURED Then s = s & "PROVISIONAL: two spring sets on one node not measured (M-P1); the live Karma build with Zemin yaylari " & yayGate & " is blocked." & vbCrLf
    s = s & "Load setup " & SetupName() & Choose(ldSetup, " (every row one factored case with its own self weight and fill)", _
        " (every row a case with the column forces + a combination with the shared " & Join(ShList(), ", ") & ")", " (one pier only, as setup 1)") & vbCrLf
    s = s & "Model: " & ModelName() & Choose(mdlKind, " (all rows; seismic cases on the cracked set EQ)", " (rows that are not seismic, nothing cracked)", " (seismic rows only, everything cracked)") & vbCrLf
    s = s & "Group " & grpNo & " '" & grpName & "', data sheet '" & dsName & "': " & nPier & " pier(s), in the model " & nIn & ": " & inL & IIf(outL = "", "", "; left out (no rows): " & outL) & vbCrLf
    s = s & "Footing " & JN(fLx) & " (X, along the bridge) x " & JN(fLy) & " (Y, along the cap) x " & JN(tFt) & " m; " & nCol & " column(s) " & secTyp & " " & JN(cEn) & " x " & JN(cBoy) & IIf(hollow, " wall " & JN(cT), " solid") & _
        IIf(nCol > 1, " at " & JN(sCol) & " m", "") & "; linked footing nodes " & nLinkN & " (" & IIf(hollow, "wall ring", "whole section") & ")" & vbCrLf
    s = s & "Mesh " & JN(meshM) & " m" & meshNote & ": " & nXL & " x " & nYL & " lines, " & nCnt & " nodes, " & nPlate & " plates, " & eCnt - nPlate & " pile elements; fill plates " & nFillPl & " = " & JN(Round(fillA, 3)) & " m2 (Lx Ly - column area = " & _
        JN(Round(fLx * fLy - nCol * ColArea(), 3)) & ", difference " & JN(Round(fillA - (fLx * fLy - nCol * ColArea()), 3)) & ")" & vbCrLf
    s = s & "Piles " & nPx & " x " & nPy & " D " & JN(pDia) & " m, spacing " & JN(sPx) & " / " & JN(sPy) & ", edge " & JN(Round(cPx, 3)) & " / " & JN(Round(cPy, 3)) & ", length " & JN(lPile) & " m" & lenNote & " in " & nSeg & " elements; " & _
        SpringLine() & "; cracked Iyy / Izz x " & JN(fPile) & vbCrLf
    If yayGate > 1 Then s = s & SpringSummary(full)
    s = s & "Rigid links: " & nRigdRec & " records, " & nRigdSlv & " slaves (no node twice, no chained link); pile links " & nP & " rigid elastic links, footing node to pile top" & vbCrLf
    s = s & "Fill: " & JN(hFill) & " m x " & JN(gFill) & " kN/m3; plate weight " & JN(Round(wPlate, 1)) & " kN" & vbCrLf
    s = s & "Load cases: " & nCase & " (Servis " & nCls(C_SER) & ", STR Maks " & nCls(C_STRMAX) & ", STR-4 Maks " & nCls(C_STR4MAX) & ", STR Min " & nCls(C_STRMIN) & ", TKDY " & nCls(C_TKDY) & ", H-TKDY " & nCls(C_HTKDY) & _
        ")" & IIf(ldSetup = 2, " + " & nShared & " shared (" & Join(ShList(), ", ") & "); combinations " & nCombW & " (" & nCombMemW & " members)", "") & "; on EQ " & nSeisW & ", on ST " & nCase + nShared - nSeisW & _
        "; envelopes " & nEnvW & " (" & nEnvMemW & " members); longest " & IIf(ldSetup = 2, "combination", "case") & " name " & Len(longest) & " characters (" & longest & ")" & IIf(ldSetup = 2, ", longest case name " & Len(longest) + Len(A_SFX), "") & vbCrLf
    If nCritOut > 0 Then s = s & "Rows of the other piers of the group left out (Kritik ayak): " & nCritOut & vbCrLf
    If nGateOut > 0 Then s = s & "Rows left out by the model choice (" & ModelName() & "): " & nGateOut & vbCrLf
    If nLeft > 0 Then s = s & "Rows of an unknown class left out: " & nLeft & ": " & leftL & vbCrLf
    s = s & "Factors T_YUK_KATSAYI (DC / EV): "
    For k = 1 To 6: s = s & ClassName(k) & " " & JN(facT(1, k)) & " / " & JN(facT(2, k)) & IIf(k < 6, ", ", vbCrLf): Next k
    s = s & "Sent as one MCT import, project info, colours, envelopes and boundary assignment by API after it (table by table when Civil NX refuses the file)" & vbCrLf
    s = s & "Payload: " & payloads.Count & " tables; PRES " & nPresE & " plates x " & IIf(nPresE > 0, nPresI \ nPresE, 0) & " = " & nPresI & " items in " & nPresReq & " request(s)" & _
        IIf(outBytes > 0, ", " & Format(presBytes / 1048576#, "0.00") & " MB; all tables " & Format(outBytes / 1048576#, "0.00") & " MB, largest request " & Format(maxReq / 1048576#, "0.000") & " MB", "") & vbCrLf
    s = s & "Reader limits: GSD rows with all heads " & nP * nCase & " / " & GSD_MAX & IIf(nP * nCase > GSD_MAX, " (over: pick elements in the GSD read)", "") & "; pile rows " & nP * nIn & " / " & PILE_ROWS_MAX & IIf(nP * nIn > PILE_ROWS_MAX, " (over)", "") & vbCrLf
    s = s & "Sign map (rows FX FY FZ MX MY MZ, columns Pu My Mz Vy Vz T): " & BASE_MAP & IIf(SIGN_MEASURED, "", " (PROVISIONAL)") & vbCrLf
    If warnText <> "" Then s = s & "WARNINGS:" & vbCrLf & warnText
    If full Then
        s = s & AppliedTable()
    Else
        s = s & AppliedRange()
    End If
    Summary = s & OpenItems()
End Function

Private Function ShList() As Variant
    Dim a() As String, i As Long
    If nShared = 0 Then ShList = Array("none"): Exit Function
    ReDim a(0 To nShared - 1)
    For i = 1 To nShared: a(i - 1) = shNm(i): Next i
    ShList = a
End Function

' plan area of one column outline (exact; the mesh follows the grid, the fill difference is printed)
Private Function ColArea() As Double
    Dim r As Double
    Select Case secTyp
        Case "KUTU", "DIKDORTGEN": ColArea = cEn * cBoy
        Case "DAIRESEL": ColArea = PI_ * cEn * cEn / 4#
        Case "OVAL"
            r = Min2(cEn, cBoy) / 2#
            ColArea = PI_ * r * r + 2# * r * (Max2(cEn, cBoy) - 2# * r)
    End Select
End Function

' applied load totals per case about the footing centre (0, 0, 0): self weight, column loads, fill. The macro does not run
' the analysis: Civil NX's reaction totals of each case should equal minus these
Private Function AppliedTable() As String
    Dim t As String, m As Long
    t = "Applied loads per " & IIf(ldSetup = 2, "combination (factored members)", "load case") & " (kN, kN.m about the footing centre at mid-plane):" & vbCrLf
    For m = 1 To nCase
        t = t & "  " & csName(m) & ": FX " & JN(Round(apF(m, 1), 2)) & ", FY " & JN(Round(apF(m, 2), 2)) & ", FZ " & JN(Round(apF(m, 3), 2)) & _
            ", MX " & JN(Round(apF(m, 4), 2)) & ", MY " & JN(Round(apF(m, 5), 2)) & ", MZ " & JN(Round(apF(m, 6), 2)) & vbCrLf
    Next m
    AppliedTable = t
End Function

' window: the range of the applied totals per pier
Private Function AppliedRange() As String
    Dim t As String, k As Long, m As Long, j As Long, lo(1 To 6) As Double, hi(1 To 6) As Double, n As Long
    t = "Applied loads per pier, smallest .. largest over its cases (kN, kN.m about the footing centre):" & vbCrLf
    For k = 1 To nPier
        n = 0
        For m = 1 To nCase
            If csPier(m) = k Then
                n = n + 1
                For j = 1 To 6
                    If n = 1 Then
                        lo(j) = apF(m, j): hi(j) = apF(m, j)
                    Else
                        lo(j) = Min2(lo(j), apF(m, j)): hi(j) = Max2(hi(j), apF(m, j))
                    End If
                Next j
            End If
        Next m
        If n > 0 Then
            t = t & "  " & pierNm(k) & " (" & n & "): "
            For j = 1 To 6
                t = t & Choose(j, "FX", "FY", "FZ", "MX", "MY", "MZ") & " " & JN(Round(lo(j), 0)) & ".." & JN(Round(hi(j), 0)) & IIf(j < 6, ", ", vbCrLf)
            Next j
        End If
    Next k
    AppliedRange = t
End Function

Private Function OpenItems() As String
    Dim su As String
    If ldSetup = 2 Then
        su = "load setup 2 (owner 2026-11-30): shared cases DC (self weight, BODF) and EV (fill as plate pressure outside the column outlines), with copies DC-EQ / EV-EQ on the cracked set; " & _
             "each combination row = its pier-only case x 1 + fDC x DC + fEV x EV; "
    Else
        su = IIf(ldSetup = 3, "load setup 3 (owner 2026-11-30): the chosen pier only; ", "") & _
             "one factored load case per combination row, no component cases; self weight by BODF x fDC, fill as plate pressure outside the column outlines x fEV; "
    End If
    OpenItems = "Owner rules (plan D1-D9, 2026-11-27 / 2026-11-30): " & su & _
        IIf(yayGate > 1, "pile springs (owner 2026-11-30, py-springs-plan) " & YayName() & ": static p-y curves of the PY sheet, " & IIf(yayGate = 4, "initial slope p1 / y1 (gate 4)", "secant at the typed y / z") & ", nearest curve, " & _
        IIf(pmMd = 2, "one typed Pm ortalama per direction on every pile (Pm = Ortalama, owner 2026-12-01, G11), ", "Pm per pile row from the front (largest X / Y), ") & "t-z on the shaft, Q-z alone at the tip; " & IIf(yayGate = 4, "gate 4 = the TKDY 7.3.3 initial stiffness for static and EQ cases (owner poll 2026-12-03); ", "the EQ set is the secant at y_EQ, not the TKDY 7.3.3 initial stiffness (owner P5); "), "") & _
        "no seismic inertia of footing and fill (Q1 a, hook SeisInertia); no water; footing not reduced, piles Iyy / Izz x T_RIJITLIK_KAZIK in the cracked set; " & _
        "column base forces act at the footing top. Measured 2026-11-30: sign map (L0), case names (L1), pier link with 142 slaves (group 1, no chained links). Open: the GSD name length." & vbCrLf
End Function

Private Sub Warn(ByVal t As String)
    warnText = warnText & "- " & t & vbCrLf
End Sub

' ============================================================================
'  sign test L0 (scripted only; plan 9 L0). Builds, on an EMPTY model, two fixed-base columns as MIDAS_KOPRU builds them
'  (I top, J base; element angle 0 and -20), six unit load cases at the tops in global axes, runs the analysis, reads the
'  J-end forces as MIDAS_AYAK does and the base reactions, and derives the 6 x 6 table: action on the footing top
'  (= minus the reaction, column 2 turned into its pier frame) against the J-end forces. NOT RUN yet (needs the owner's go;
'  doc/ANAL writes the open file). The table is reported only: BASE_MAP and SIGN_MEASURED are changed by hand after it.
' ============================================================================
Public Sub MIDAS_TEMEL_ISARET_TEST(ByVal reportFile As String, ByVal apiKey As String, Optional ByVal outDir As String = "")
    Dim rep As String
    On Error GoTo Fail
    askUser = False: warnText = ""
    L0Payloads
    If Len(outDir) > 0 Then
        MakeDir outDir
        Dim i As Long, p As Variant
        For i = 1 To payloads.Count
            p = payloads(i)
            WriteText outDir & "\" & Format(i - 1, "000") & "_" & Replace(Replace(p(1), "db/", ""), "/", "_") & ".json", CStr(p(2))
        Next i
        WriteText reportFile, "Sign test payloads written to " & outDir & " (no HTTP)."
        Exit Sub
    End If
    McSetKey apiKey
    rep = L0Run()
    WriteText reportFile, rep
    Application.StatusBar = False
    Exit Sub
Fail:
    WriteText reportFile, "FAIL: " & Err.Description
    Application.StatusBar = False
End Sub

Private Function L0Cases() As Variant
    L0Cases = Array("L0_FX", "L0_FY", "L0_FZ", "L0_MX", "L0_MY", "L0_MZ")
End Function

Private Sub L0Payloads()
    Dim k As Long, it As String, lc As Variant, s As String, a(1 To 6) As Double, j As Long
    Set payloads = New Collection
    eConc = 30000000#: clsConc = "SIGNTEST"
    Add "db/UNIT", "{""Assign"":{""1"":{""FORCE"":""KN"",""DIST"":""M"",""HEAT"":""J"",""TEMPER"":""C""}}}"
    Add "db/PJCF", "{""Assign"":{""1"":{""TITLE"":""L0 sign test"",""COMMENT"":" & QS(SCRIPT_ID & " " & SCRIPT_VERSION & " SIGN TEST L0") & "}}}"
    Add "db/MATL", "{""Assign"":{" & MatJ(1, "SIGNTEST", 0) & "}}"
    Add "db/SECT", "{""Assign"":{""1"":{""SECTTYPE"":""DBUSER"",""SECT_NAME"":""SIGNTEST"",""SECT_BEFORE"":{""OFFSET_PT"":""CC"",""OFFSET_CENTER"":0,""USER_OFFSET_REF"":0,""HORZ_OFFSET_OPT"":0,""USERDEF_OFFSET_YI"":0," & _
        """VERT_OFFSET_OPT"":0,""USERDEF_OFFSET_ZI"":0,""USE_SHEAR_DEFORM"":true,""USE_WARPING_EFFECT"":false,""SHAPE"":""SB"",""DATATYPE"":2,""SECT_I"":{""vSIZE"":[4,6.5,0,0,0,0,0,0,0,0]}}}}}"
    Add "db/NODE", "{""Assign"":{""1"":{""X"":0,""Y"":0,""Z"":10},""2"":{""X"":0,""Y"":0,""Z"":0},""3"":{""X"":30,""Y"":0,""Z"":10},""4"":{""X"":30,""Y"":0,""Z"":0}}}"
    Add "db/ELEM", "{""Assign"":{""1"":{""TYPE"":""BEAM"",""MATL"":1,""SECT"":1,""NODE"":[1,2,0,0,0,0,0,0],""ANGLE"":0,""STYPE"":0},""2"":{""TYPE"":""BEAM"",""MATL"":1,""SECT"":1,""NODE"":[3,4,0,0,0,0,0,0],""ANGLE"":-20,""STYPE"":0}}}"
    Add "db/CONS", "{""Assign"":{""2"":{""ITEMS"":[{""ID"":1,""GROUP_NAME"":"""",""CONSTRAINT"":""1111111""}]},""4"":{""ITEMS"":[{""ID"":1,""GROUP_NAME"":"""",""CONSTRAINT"":""1111111""}]}}}"
    s = "": k = 0
    For Each lc In L0Cases()
        k = k + 1
        s = s & IIf(s = "", "", ",") & QS(CStr(k)) & ":{""NO"":" & k & ",""NAME"":" & QS(CStr(lc)) & ",""TYPE"":""USER"",""DESC"":""""}"
    Next lc
    Add "db/STLD", "{""Assign"":{" & s & "}}"
    it = "": k = 0
    For Each lc In L0Cases()
        k = k + 1
        For j = 1 To 6: a(j) = IIf(j = k, 1, 0): Next j
        it = it & IIf(it = "", "", ",") & CnldItem(k, CStr(lc), "", a)
    Next lc
    Add "db/CNLD", "{""Assign"":{""1"":{""ITEMS"":[" & it & "]},""3"":{""ITEMS"":[" & it & "]}}}"
End Sub

Private Function L0Run() As String
    Dim resp As String, i As Long, p As Variant, r As String, lcs As String, lc As Variant, bf As Object, rx As Object, c As Long, k As Long, j As Long
    Dim b(1 To 6, 1 To 6) As Double, a(1 To 6, 1 To 6) As Double, mp As Variant, ang As Double, cs As Double, sn As Double, t As Variant, res As Double
    If Not GetKey() Then L0Run = "FAIL: no MAPI key.": Exit Function
    McCloseHttp
    If Not Api("GET", "db/NODE", "", resp) Then L0Run = "FAIL: Civil NX does not answer (db/NODE): " & Left$(resp, 300): Exit Function
    If Not ModelIsEmpty() Then L0Run = "STOPPED: the sign test runs on an EMPTY scratch model only (doc/ANAL writes the open file). Nothing was changed.": Exit Function
    For i = 1 To payloads.Count
        p = payloads(i)
        If Not Api(CStr(p(0)), CStr(p(1)), CStr(p(2)), resp) Then L0Run = "FAIL at " & p(1) & ": " & Left$(resp, 600): Exit Function
    Next i
    If Not Api("POST", "doc/ANAL", "{}", resp) Then L0Run = "FAIL doc/ANAL: " & Left$(resp, 300): Exit Function
    For Each lc In L0Cases(): lcs = lcs & IIf(lcs = "", "", ",") & QS(CStr(lc) & "(ST)"): Next lc
    If Not Api("POST", "post/TABLE", "{""Argument"":{""TABLE_NAME"":""F"",""TABLE_TYPE"":""BEAMFORCE"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""},""NODE_ELEMS"":{""KEYS"":[1,2]},""LOAD_CASE_NAMES"":[" & lcs & "],""PARTS"":[""PartJ""]}}", resp) Then
        L0Run = "FAIL beam forces: " & Left$(resp, 300): Exit Function
    End If
    r = "Raw beam forces: " & Left$(resp, 3000) & vbCrLf
    Set bf = L0Rows(resp, "F", Array("Axial", "Moment-y", "Moment-z", "Shear-y", "Shear-z", "Torsion"), "Elem")
    If Not Api("POST", "post/TABLE", "{""Argument"":{""TABLE_NAME"":""R"",""TABLE_TYPE"":""REACTIONG"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""},""NODE_ELEMS"":{""KEYS"":[2,4]},""LOAD_CASE_NAMES"":[" & lcs & "]}}", resp) Then
        L0Run = r & "FAIL reactions: " & Left$(resp, 300): Exit Function
    End If
    r = r & "Raw reactions: " & Left$(resp, 3000) & vbCrLf
    Set rx = L0Rows(resp, "R", Array("FX", "FY", "FZ", "MX", "MY", "MZ"), "Node")
    If bf Is Nothing Or rx Is Nothing Then L0Run = r & "FAIL: the tables could not be read by their headers (see the raw answers)." : Exit Function
    For c = 1 To 2
        ang = IIf(c = 1, 0, -20) * PI_ / 180#
        ' pier frame of column c: global turned by -angle about Z (convention to confirm: column 2 must give column 1's table)
        cs = Cos(-ang): sn = Sin(-ang)
        For k = 1 To 6
            lc = L0Cases()(k - 1)
            t = bf(c & "|" & lc)
            b(1, k) = -t(0): b(2, k) = t(1): b(3, k) = t(2): b(4, k) = t(3): b(5, k) = t(4): b(6, k) = t(5)
            t = rx(CStr(2 * c) & "|" & lc)
            a(1, k) = -(cs * t(0) + sn * t(1)): a(2, k) = -(-sn * t(0) + cs * t(1)): a(3, k) = -t(2)
            a(4, k) = -(cs * t(3) + sn * t(4)): a(5, k) = -(-sn * t(3) + cs * t(4)): a(6, k) = -t(5)
        Next k
        mp = L0Solve(a, b)
        r = r & "Column " & c & " (angle " & IIf(c = 1, "0", "-20") & "): map rows FX FY FZ MX MY MZ, columns Pu My Mz Vy Vz T" & vbCrLf
        For i = 1 To 6
            r = r & "  "
            For j = 1 To 6: r = r & Format(mp(i, j), "0.000") & IIf(j < 6, ", ", vbCrLf): Next j
        Next i
        res = 0
        For i = 1 To 6
            For k = 1 To 6
                t = 0
                For j = 1 To 6: t = t + Round(mp(i, j), 0) * b(j, k): Next j
                If Abs(t - a(i, k)) > res Then res = Abs(t - a(i, k))
            Next k
        Next i
        r = r & "  closure with the map rounded to whole numbers: largest difference " & Format(res, "0.000000") & IIf(res < 0.001, "  OK", "  CHECK") & vbCrLf
    Next c
    L0Run = r & "Compare with BASE_MAP (" & BASE_MAP & ") and the owner's ER23:EX25 conversion; set BASE_MAP and SIGN_MEASURED by hand." & vbCrLf & _
        "The open file now holds the sign-test model and its results (doc/ANAL writes the file)."
End Function

' rows of a post/TABLE answer: key '<elem or node>|<load case>' -> the columns named in cols
Private Function L0Rows(ByVal resp As String, ByVal tbl As String, cols As Variant, ByVal keyCol As String) As Object
    Dim root As Object, tb As Object, head As Variant, data As Variant, ix() As Long, i As Long, j As Long, iK As Long, iL As Long, d As Object, v() As Double, nm As String
    On Error GoTo Quit
    Set root = ParseJson(resp)
    If root Is Nothing Then GoTo Quit
    If Not root.Exists(tbl) Then GoTo Quit
    Set tb = root(tbl)
    head = tb("HEAD"): data = tb("DATA")
    ReDim ix(0 To UBound(cols))
    For j = LBound(head) To UBound(head)
        If CStr(head(j)) = keyCol Then iK = j
        If CStr(head(j)) = "Load" Then iL = j
        For i = 0 To UBound(cols)
            If CStr(head(j)) = cols(i) Then ix(i) = j
        Next i
    Next j
    If iK = 0 Or iL = 0 Then GoTo Quit
    For i = 0 To UBound(cols)
        If ix(i) = 0 Then GoTo Quit
    Next i
    Set d = CreateObject("Scripting.Dictionary")
    For i = LBound(data) To UBound(data)
        ReDim v(0 To UBound(cols))
        For j = 0 To UBound(cols): v(j) = Val(CStr(data(i)(ix(j)))): Next j
        nm = CStr(data(i)(iL))
        If InStr(nm, "(") > 0 Then nm = Left$(nm, InStr(nm, "(") - 1)
        d(CStr(CLng(Val(CStr(data(i)(iK))))) & "|" & nm) = v
    Next i
    Set L0Rows = d
Quit:
End Function

' M = A B^-1 (6 x 6), Gauss-Jordan with partial pivoting
Private Function L0Solve(a() As Double, b() As Double) As Variant
    Dim w(1 To 6, 1 To 12) As Double, i As Long, j As Long, k As Long, pv As Long, t As Double, inv(1 To 6, 1 To 6) As Double, m(1 To 6, 1 To 6) As Double
    For i = 1 To 6
        For j = 1 To 6: w(i, j) = b(i, j): w(i, j + 6) = IIf(i = j, 1, 0): Next j
    Next i
    For k = 1 To 6
        pv = k
        For i = k + 1 To 6
            If Abs(w(i, k)) > Abs(w(pv, k)) Then pv = i
        Next i
        If Abs(w(pv, k)) < 1E-12 Then Err.Raise vbObjectError + 70, , "Sign test: the J-end force table is singular."
        For j = 1 To 12: t = w(k, j): w(k, j) = w(pv, j): w(pv, j) = t: Next j
        t = w(k, k)
        For j = 1 To 12: w(k, j) = w(k, j) / t: Next j
        For i = 1 To 6
            If i <> k Then
                t = w(i, k)
                For j = 1 To 12: w(i, j) = w(i, j) - t * w(k, j): Next j
            End If
        Next i
    Next k
    For i = 1 To 6
        For j = 1 To 6: inv(i, j) = w(i, j + 6): Next j
    Next i
    For i = 1 To 6
        For j = 1 To 6
            t = 0
            For k = 1 To 6: t = t + a(i, k) * inv(k, j): Next k
            m(i, j) = t
        Next j
    Next i
    L0Solve = m
End Function

' ============================================================================
'  helpers
' ============================================================================
Private Function NV(ByVal nm As String) As Double
    NV = Num(NmRange(ThisWorkbook, nm).Cells(1, 1).Value, nm)
End Function

Private Function NSOr(ByVal nm As String) As String
    Dim v As Variant
    On Error Resume Next
    v = ThisWorkbook.Names(nm).RefersToRange.Cells(1, 1).Value
    If Err.Number = 0 And Not IsError(v) Then NSOr = CStr(v)
    On Error GoTo 0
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

Private Function CellTxt(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsNull(v) Then Exit Function
    CellTxt = Trim$(CStr(v))
End Function

Private Function SortedLongKeys(d As Object) As Variant
    Dim a() As Long, i As Long, j As Long, t As Long, k As Variant
    If d.Count = 0 Then SortedLongKeys = Array(): Exit Function
    ReDim a(1 To d.Count)
    For Each k In d.Keys
        i = i + 1: a(i) = CLng(k)
    Next k
    For i = 2 To UBound(a)
        t = a(i): j = i - 1
        Do While j >= 1
            If a(j) <= t Then Exit Do
            a(j + 1) = a(j): j = j - 1
        Loop
        a(j + 1) = t
    Next i
    SortedLongKeys = a
End Function

' the values of a list, ascending, as a 1-based array
Private Function SortedDoubles(lst As Variant) As Variant
    Dim a() As Double, i As Long, j As Long, t As Double, n As Long, v As Variant
    For Each v In lst: n = n + 1: Next v
    ReDim a(1 To n)
    n = 0
    For Each v In lst: n = n + 1: a(n) = CDbl(v): Next v
    For i = 2 To n
        t = a(i): j = i - 1
        Do While j >= 1
            If a(j) <= t Then Exit Do
            a(j + 1) = a(j): j = j - 1
        Loop
        a(j + 1) = t
    Next i
    SortedDoubles = a
End Function

Private Function WbName(wb As Workbook, ByVal nm As String) As Name
    Dim n As Name
    On Error Resume Next
    Set n = wb.Names(nm)
    On Error GoTo 0
    If Not n Is Nothing Then
        If TypeOf n.Parent Is Workbook Then Set WbName = n: Exit Function
    End If
    For Each n In wb.Names
        If StrComp(n.Name, nm, vbTextCompare) = 0 Then
            If TypeOf n.Parent Is Workbook Then Set WbName = n: Exit Function
        End If
    Next n
End Function

Private Function NameOnSheet(nm As Name, ws As Worksheet) As Boolean
    On Error Resume Next
    NameOnSheet = (TypeOf nm.Parent Is Worksheet)
    If NameOnSheet Then NameOnSheet = (nm.Parent.Name = ws.Name)
    On Error GoTo 0
End Function

Private Function SheetNameObj(ws As Worksheet, ByVal nm As String) As Name
    Dim n As Name
    On Error Resume Next
    Set n = ws.Names(nm)
    On Error GoTo 0
    If n Is Nothing Then Exit Function
    If NameOnSheet(n, ws) Then Set SheetNameObj = n
End Function

Private Function SheetRangeOpt(ws As Worksheet, ByVal nm As String) As Range
    Dim n As Name, r As Range
    Set n = SheetNameObj(ws, nm)
    If n Is Nothing Then Exit Function
    On Error Resume Next
    Set r = n.RefersToRange
    On Error GoTo 0
    If r Is Nothing Then Exit Function
    If r.Worksheet.Name <> ws.Name Then Exit Function
    Set SheetRangeOpt = r
End Function

Private Function NameNumber(ws As Worksheet, ByVal nm As String) As Long
    Dim n As Name, v As String
    Set n = SheetNameObj(ws, nm)
    If n Is Nothing Then Exit Function
    v = Trim$(Mid$(n.RefersTo, 2))
    If Len(v) > 0 And Len(v) <= 6 Then
        If v Like String$(Len(v), "#") Then NameNumber = CLng(v)
    End If
End Function

Private Function SheetOf(wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set SheetOf = wb.Worksheets(nm)
    On Error GoTo 0
End Function

Private Sub ProgReset(ByVal total As Long)
    progStep = 0
    progTotal = IIf(total < 1, 1, total)
End Sub

Private Sub Prog(ByVal stepName As String)
    Dim pct As Long, filled As Long
    progStep = progStep + 1
    If progTotal < 1 Then progTotal = 1
    pct = CLng((progStep - 1) * 100 / progTotal)
    If pct < 0 Then pct = 0
    If pct > 100 Then pct = 100
    filled = CLng(pct * PROG_BAR_WIDTH / 100)
    UiProgress pct, stepName
    On Error Resume Next
    Application.StatusBar = "MIDAS_TEMEL  [" & String(filled, ChrW(9608)) & String(PROG_BAR_WIDTH - filled, ChrW(9617)) & _
        "] " & pct & "%   (" & progStep & "/" & progTotal & ")  " & stepName
    On Error GoTo 0
    DoEvents
End Sub

Private Function Api(ByVal method As String, ByVal ep As String, ByVal body As String, ByRef resp As String) As Boolean
    Api = McApi(method, ep, body, resp)
    If McStatus() = 404 And Left$(ep, 4) = "doc/" Then McForgetKey
End Function

Private Function GetKey() As Boolean
    GetKey = McGetKey(ThisWorkbook, askUser, MSG_TITLE)
End Function

Private Function Pj(ByVal s As String) As String
    Dim i As Long, c As Long, o As String
    s = Fold(s)
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        If c >= 32 And c <= 126 Then o = o & ChrW(c) Else o = o & "?"
    Next i
    Pj = Left$(o, 80)
End Function

Private Function U(ByVal s As String) As String
    Dim p As Long
    p = InStr(s, "\u")
    Do While p > 0
        s = Left$(s, p - 1) & ChrW(CLng("&H" & Mid$(s, p + 2, 4))) & Mid$(s, p + 6)
        p = InStr(p + 1, s, "\u")
    Loop
    U = s
End Function

' a file or folder chosen on the page of the project input app when the macro runs from there (PANEL.UiFile, called by
' name: an older PANEL has none); "?" = not from the app, the Excel window asks as always; "" = cancelled
Private Function AppFile(ByVal prompt As String, ByVal filt As String, Optional ByVal start As String = "", Optional ByVal want As String = "", Optional ByVal folder As Boolean = False) As String
    Dim v As Variant
    AppFile = "?"
    On Error Resume Next
    v = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PANEL.UiFile", prompt, filt, start, want, folder)
    If Err.Number = 0 Then
        If VarType(v) = vbString Then AppFile = v
    End If
End Function
