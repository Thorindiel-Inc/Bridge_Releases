Attribute VB_Name = "MIDAS_KOPRU"
Option Explicit
' file calls for the result file of a big RTI run (over 2 GB, which Open ... For Binary cannot address); read only
Private Declare PtrSafe Function NfCreate Lib "kernel32" Alias "CreateFileW" (ByVal f As LongPtr, ByVal acc As Long, ByVal shr As Long, ByVal sec As LongPtr, ByVal disp As Long, ByVal flg As Long, ByVal tmpl As LongPtr) As LongPtr
Private Declare PtrSafe Function NfGetSize Lib "kernel32" Alias "GetFileSizeEx" (ByVal h As LongPtr, ByRef n As Currency) As Long
Private Declare PtrSafe Function NfSetPos Lib "kernel32" Alias "SetFilePointerEx" (ByVal h As LongPtr, ByVal d As Currency, ByRef p As Currency, ByVal how As Long) As Long
Private Declare PtrSafe Function NfRead Lib "kernel32" Alias "ReadFile" (ByVal h As LongPtr, ByRef buf As Any, ByVal n As Long, ByRef got As Long, ByVal ov As LongPtr) As Long
Private Declare PtrSafe Function NfCloseH Lib "kernel32" Alias "CloseHandle" (ByVal h As LongPtr) As Long
' ============================================================================
'  MIDAS_KOPRU - builds the general whole-bridge model in MIDAS Civil NX through the MAPI
'  REST API (reference models/ALTYAPI.mct). Runs from the 1-3A workbook.
'  Step A (owner 2026-11-05): geometry - deck stick per span, deck-end slabs, bearings
'  on every girder, pier caps, piers, fixed bases and abutment bearing nodes.
'  Step B (owner 2026-11-06): loads (values from 1-3A, not from ALTYAPI), LM71 lanes, spectra,
'  TKDY stiffness factors, combinations of 1_GIRIS Tablo 14 / 15. No rail layer yet.
'  RTI = rail layer, track springs and stages, see the RTI BRANCH section.
'  Three models (owner 2026-11-06): STATIC = all loads, full stiffness, no mass / spectra.
'  SEISMIC = only what the response spectrum needs: DC, DW_1, DW_2, LL_KUTLE (80 kN/m static
'  train case, one track at most: owner 2026-11-16), loads to masses, Ritz, spectra, EQ cases, TKDY / H-TKDY combinations; stiffness
'  factors with no boundary group (a group + db/BCCT did not reach the modes), so EVERY case
'  in that model runs at the reduced stiffness. Earthquake level (owner 2026-11-16): the window picks DD1 / DD2 / DD2a / DD3
'  for the EQ cases (elastic SPECTRUM curve, default DD2a); DD1 also sets torsion x 0.2 on caps and piers and shear
'  areas x 0.5 on the deck (not the connection slab). P-Delta (owner 2026-11-13): axial force from DC, DW_1,
'  DW_2 and LL_KUTLE with the TKDY combination factors (Tablo 14), the gravity part of the TKDY
'  combinations and of the mass; the static model has none (owner: deflections there are small).
' ----------------------------------------------------------------------------
'  Button macro: MIDAS_KOPRU_OLUSTUR
'    0. asks STATIC, SEISMIC or RTI
'    1. reads sarkiklik (G_SARKIKLIK) and ky, kv (labels on the first 4<letter>_KDME sheet)
'    2. asks element length, bearing link length, fixed horizontal stiffness kh
'    3. reads 1-3A: span list, G_AYAK_TABLOSU (one row per axis), span table right of
'       G_SABIT_UC (fixed end SOL / SAG, Yatay Gabari, Kiris, Mesnet: left bearing of each
'       span, row 'Son' = last right), G_BASLIK_KESIT, G_BASLIK_BOYU, girder data;
'       G_AYAK_KOLON (optional; Kolon Sayisi, Kolon Araligi on the rows of the pier table, INPUT L:M): columns
'       per pier (owner 2026-11-13).
'       One deck section per Yatay Gabari + Kiris combination. Joint spacing: B25, or the
'       cell of the same Hesap Acikligi in B25:G25 when filled.
'    4. summary; Yes = clean pass on the model open in Civil NX, MCT import of the
'       composite deck section (no JSON form; IMPORTMXT replaces the model, so it runs
'       first), all tables, read-back, doc/SAVE. Linear RTI (2026-12-18d): the whole model as
'       one MCT, one doc/IMPORTMXT, then only the tables the MCT does not carry by API
'  Dry run (no dialogs, no HTTP): MIDAS_KOPRU_PAYLOAD outDir [, seismicModel [, rtiModel [, rtiNonlinear [, eqLvl
'    [, temel [, yayTip [, tMesh [, pmMode [, kenar [, kMesh]]]]]]]]]]; MIDAS_KOPRU_BUILD takes the same last six (foundation
'    and abutment gates, see below)
'  Levels: deck node Z 0 (section offset CT), bearing top -(H + tc), bearing bottom = bearing seat
'  (cap top for a rectangle or when the bearings sit on the web of the inverted T, flange top when they
'  sit on its ledges); cap nodes at the cap centroid (offset CC), pier top = cap bottom, pier base =
'  pier top - table height (foundation top to cap bottom; owner 2026-11-09). Several columns (owner 2026-11-13):
'  equally spaced along the cap, symmetric about the axis, the section of the pier row, each one rigid to the cap
'  node above it, fixed base; the macro stops when they overlap or do not fit the cap length. A column within
'  10 cm of a cap node already there (bearing, centre) is tied to that node instead of a new one (owner 2026-11-13).
'  X: A1 bearing axis = 0; pier bearings at e from the pier axis, e = (axis spacing - Hesap Acikligi) / 2
'  (end spans: axis spacing - Hesap Acikligi); the two spans at a pier must agree (owner 2026-11-09).
'  Plan: G_AKS_XY (axis X / Y from the DXF, DXF_OKU; A1 first, span count + 1 rows, chords checked
'  against the span list) filled = each span a straight chord between its axes, caps on the
'  bisector of the two chords, piers and bearing links turned with them; model X = chord A1 to A2.
'  Empty table = straight. Level deck.
'  Numbers stay below 10500 so the rail layer (RTI) can be added later.
'  MAPI key: read by MIDAS_CORE (name G_MAPI_KEY, then INPUT!T3, then MIDAS_MAPI_KEY, then asked; memory only).
'  Foundation gate (owner 2026-12-01, docs/global-input/bridge-py-gate-plan.md 13.2 / 14): window field Temel = Sabit
'  (default: fixed pier bases, payloads as 2026-11-19b) / Kazik grubu (Statik and Sismik models; RTI is always Sabit):
'  every KAZIKLI pier stands on footing plates, piles and LINEAR pile springs from the sheet TEMEL_YAY; see the
'  FOUNDATION GATE section. Its nodes and elements follow the bridge, so the bridge numbers stay those of Sabit.
'  Abutment gate (owner 2026-12-04, docs/global-input/bridge-abutment-gate-plan.md): window field Kenar ayak (Sismik) =
'  Sabit (default: abutment bearing bottoms fixed, payloads as 2026-12-03a) / Kazikli model (seismic model only): every
'  KAZIKLI abutment of the sheet KA_YAY (pulled from KA1 / KA2 by KA_YAY_CEK) is built under its bearings (tied by one seat
'  rigid link per abutment, as the owner's example model) after the
'  pier foundations; see the ABUTMENT GATE section. 2026-12-11b (EK-2 p-y plan stage B4, abutment half): each end
'  carries an abutment type (KA1-KA4, G_KA_TIPI); a type used at both ends is built at its other end as a copy of its
'  design end (KA_SECIM), on that end's own axis and skew; abutment p-y bands come from EK-2 (stale-stamp stop).
'  2026-12-11c: messages and notes name the PY sheet of EK-2 (were '8'8 PY sheet'); text only, payloads unchanged.
'  2026-12-14a (EK-2 spring groups plan D15): the kh layers and pile tip kv come from EK-2 too (pulled into TEMEL_YAY /
'  KA_YAY by TEMEL_YAY_CEK / KA_YAY_CEK), so the EK-2 stale-stamp stop (EK-2 saved after the pull, or no EK-2 stamp)
'  applies to every Yay tipi, Lineer kh included; messages name EK-2 as the kh source; spring code and payloads unchanged.
'  2026-12-17a (docs/plans/abutment-inertial-axial-plan.md, owner polls E1-E10): with the abutment gate on, EH on the
'  abutment walls in the H-TKDY-EQ-Y combinations only and the envelope ENV_DEP_Y (TKDY and H-TKDY, Y main).
'  2026-12-18a (owner polls 2026-12-18): RTI on slab track. G_HAT_TIPI Slab-Track no longer stops the RTI build:
'  rail springs on the deck follow UIC 774-3 1.2.2 (direct fastenings, 0.5 mm, 40 / 60 kN/m), the embankments keep the
'  ballast law (2 mm, 12 / 60), the rail node over each deck end carries both halves (trilinear). Ballast: unchanged.
'  2026-12-18c (owner polls 2026-12-18): DeckGapCheck in BearingOffsets: gap at a pier joint along the axis from the
'  modelled deck ends; gap <= 0 stops every build kind before Civil NX, 0 < gap < 25 mm (railway) warns.
'  2026-12-21c (owner polls 2026-12-21): OVAL piers on pile footings, as MIDAS_TEMEL 2026-12-21a: solid, round ends on the
'  longer side, footing nodes inside the outline linked to the column base, mesh lines at the 45-degree points too. En must be larger than Boy.
'  2026-12-21d (owner polls 2026-12-21): second phase column stiffness. Seismic model with DD1: window field 'Kolon rijitligi' =
'  Moment-egrilik (default; bending factors per pier and axis from the sheet KOLON_RIJITLIK, TKDY 5.4.3.2 / EK 5B) or
'  0.5 (sabit) as before. Scripted: eqLvl "DD1 MK" = moment-curvature, "DD1" = 0.5. Project comment ' SEISMIC DD1 MK'.
' ============================================================================

Private Const SCRIPT_ID As String = "midas-bridge-build"
Private Const SCRIPT_VERSION As String = "2026-12-28c"
Private Const SCRIPT_CHANGELOG As String = "Abutments in the bridge model: wing and ear walls of both sides have local x horizontal and local y up, as MIDAS_KENARAYAK 2026-12-28a. 2026-12-28b: Static model: IVME/FREN is an envelope on a single-track bridge, braking + traction stay added on two tracks (EN 1991-2 6.5.3(9)P). " & _
    "2026-12-28a: The small RTI model of a combined run is built when the file name of the full model has a blank. 2026-12-24a: RTI model file (MCT): mass offset and self weight to mass were written in each other's column (offset on, self weight off); now as in the Civil NX exports. No effect on an RTI analysis. 2026-12-22b: Short ranked run (owner 2026-12-22), new entry of the live load list: a first model with TU+, TU- and braking alone at the axes is solved, the train positions are ranked, a second model with only the worst ones is built and solved. The full run stays. " & _
    "2026-12-22a: Combined run and small model: vertical rail link rigid again, as in the other RTI models (owner 2026-12-22), no pad springs. " & _
    "2026-12-21b2: RTI small model (owner 2026-12-21), fourth entry of the live load list, for bridges with more than 25 piers after the solve of the combined run: reads every stage from the solver's file, builds, solves and saves a new model with only the governing stages and writes their values beside it for MIDAS_RTI. " & _
    "2026-12-21b: RTI combined run (owner 2026-12-21), new entry of the live load list: braking or traction + LM71 (four axles, alpha, no dynamic factor) + deck temperature in one stage per train position, temperature first (the build solves TU+ / TU- once and starts the loaded track springs at that slip); rail pads 60 kN/mm at 0.65 m in this run; asks a folder and writes two new model files there, the open model is not changed. The other runs are unchanged. " & _
    "2026-12-21a: RTI nonlinear live load stages (owner 2026-12-21): LM71 with four real axle loads of 250 kN x alpha x phi, 1.6 m apart at the middle of the span, instead of a line load over 6.4 m; the uniform load stops over these 6.4 m (new load groups LU_<span> fill the gap where a span has no axles); total unchanged, every other model unchanged. " & _
    "2026-12-21f: Up to 16 kh layers per EK-2 spring group. " & _
    "2026-12-21d: Second phase column stiffness (owner 2026-12-21): Sismik with DD1 takes the bending stiffness of every column from moment-curvature (TKDY 5.4.3.2, EK 5B: 8'7 steel, dead load axial, N-M window, pulled by KOLON_RIJITLIK_CEK), one factor along and one across the bridge, as element stiffness factors (db/ESSF, sections unchanged); window field Kolon rijitligi Moment-egrilik / 0.5 (sabit). A missing or stale factor stops the build. Every other model unchanged. " & _
    "2026-12-21c: OVAL piers on pile footings (owner 2026-12-21): with Temel = Kazik grubu an OVAL pier no longer stops the build; solid oval, round ends on the longer side, every footing node inside it linked to the column base, footing mesh lines also at the 45-degree points of the round ends, as MIDAS_TEMEL. An OVAL pier with Boy >= En stops before Civil NX, which refuses that section. Every other pier type unchanged. " & _
    "2026-12-19a: Structure groups per pier (owner 2026-12-18): with Temel = Kazik grubu every KAZIKLI pier also gets SG_KAZIK_P<n> (its piles) and SG_TEMEL_P<n> (its footing plates) after the existing groups, for MIDAS_KINEMATIK; SG_KAZIK / SG_TEMEL and every other table unchanged. " & _
    "2026-12-18d: RTI build by one MCT (owner 2026-12-18): linear RTI writes the whole model as one MCT and imports it in one call (52 spans 204 s against 4685 s by API); PJCF, STCT, DYNF and colours by API after it; an unknown record form falls back to the API path; the dry run writes 00_RTI_whole.mct. " & _
    "2026-12-18c: Deck overlap stop (owner 2026-12-18): the build stops before Civil NX when two decks overlap at a pier joint (gap along the axis from the modelled deck ends, bearing + (joint spacing - Hesap Acikligi) / 2, at least the sag length), naming the pier, spans, type, joint spacing and the overlap in mm; a gap under 25 mm (railway) gives a warning; payloads unchanged otherwise. " & _
    "2026-12-18b: Pile length per pier (owner 2026-12-18): a pier with its own length in TEMEL_YAY part 4 column E (8'8 T_KAZIK_BOY_AYAK, TEMEL_YAY_CEK 2026-12-18a) gets piles of that length, an empty cell the group's T_KAZIK_BOY (payloads as 2026-12-18a when all are empty); soil-layer warning at the deepest tip of the group, p-y / t-z warnings name the pier. " & _
    "2026-12-18a: RTI on slab track (G_HAT_TIPI Slab-Track, owner 2026-12-18): no stop any more; deck springs UIC 774-3 1.2.2 0.5 mm 40 / 60 kN/m, embankment ballast 2 mm 12 / 60, deck-end node = sum of both halves; ballast payloads unchanged. 2026-12-17a: Kenar ayak Kazikli model: earth pressures on the abutment walls in the H-TKDY Y combinations (EHA x 1, EQ-X x 0.3, EQ-Y both ways in one envelope, window field Enine dinamik itki Var / Yok) and the envelope ENV_DEP_Y for the abutment piles; needs a pull by KA_YAY_CEK 2026-12-17a; without that gate payloads unchanged. 2026-12-14a: kh layers and tip kv come from EK-2 too (EK-2 spring groups, D15): the EK-2 stale-stamp stop (EK-2 saved after the pull) now applies to every Yay tipi, Lineer kh included; messages name EK-2; payloads unchanged. 2026-12-11c: Messages name the PY sheet of EK-2 (text only). 2026-12-11b: Abutments by type (KA_YAY_CEK"
Private Const SCRIPT_NEEDS As String = "midas-core,column-stiffness-pull"   ' UPDATE adds this module when the workbook lacks it
' macro-window row(s) of this module (PANEL reads them): order|group|title|macro|sheet|text|fields[|modules]
'@TOOL 60|MIDAS modelleri|K\u00F6pr\u00FC genel modeli|MIDAS_KOPRU_OLUSTUR||A\u00E7\u0131k modeli siler, yenisini kurar.|model~Model~c~Statik/Sismik/RTI;mesh~Eleman boyu (m)~n~1.5;link~Mesnet link boyu (m)~n~0.35;kfix~Sabit yatay rijitlik kh (kN/m)~n~100000;ll~Hareketli y\u00FCk (RTI)~c~Do\u011Frusal (MV)/Do\u011Frusal olmayan/Birle\u015Fik: tam/Birle\u015Fik: k\u00FC\u00E7\u00FCk model/Birle\u015Fik: k\u0131sa~model=3;dd~Deprem d\u00FCzeyi (Sismik)~c~DD2a/DD1/DD2/DD3~model=2;kr~Kolon rijitli\u011Fi~c~Moment-e\u011Frilik/0.5 (sabit)~dd=2;temel~Temel (Statik/Sismik)~c~Sabit/Kaz\u0131k grubu~model=1,2;tmesh~Temel a\u011F boyu (m)~n~1~temel=2;kenar~Kenar ayak (Sismik)~c~Sabit/Kaz\u0131kl\u0131 model~model=2;kmesh~Kenar ayak a\u011F boyu (m)~n~1~kenar=2;eqy~Enine dinamik itki (EQ-Y)~c~Var (dolgu k\u00FCtlesi + EQ-Y)/Yok (yaln\u0131z dolgu k\u00FCtlesi)~kenar=2;yay~Yay tipi (Kaz\u0131k)~c~p-y ba\u015Flang\u0131\u00E7/Sekant/Lineer kh~temel=2/kenar=2;pm~Pm (Kaz\u0131k)~c~Sat\u0131r (ger\u00E7ek)/Ortalama~yay=1,2

Private Const MSG_TITLE As String = "MIDAS_KOPRU"
Private Const DEF_MESH As Double = 1.5          ' deck element length (m)
Private Const DEF_LINK_LEN As Double = 0.35     ' bearing link length (m)
Private Const DEF_K_FIX As Double = 100000#     ' fixed horizontal bearing stiffness kh (kN/m)
Private Const N_PIER_EL As Long = 5             ' at least this many equal elements per pier
Private Const COL_MERGE As Double = 0.1         ' a column this close to a cap node (bearing, centre) is tied to it (owner 2026-11-13)
Private Const MAX_PIER_EL As Double = 3#        ' and no element longer than this (m) (owner 2026-11-05)
Private Const GRAV_STYP As Double = 9.806
Private Const SEC_CAP As Long = 3
Private Const SEC_DECK0 As Long = 20          ' deck type d: section 1 for d = 1, else SEC_DECK0 + d
Private Const SEC_SLAB0 As Long = 40          ' slab of deck type d: section 2 for d = 1, else SEC_SLAB0 + d
Private Const SEC_PIER0 As Long = 60
Private Const SECT_FILL_TINT As Double = 0.45  ' 3D fill = section colour moved this far toward white
Private Const SECT_SHADE_STEP As Double = 0.18 ' each further deck or pier type this much darker
Private Const MAX_TYPES As Long = 20
Private Const PI As Double = 3.14159265358979
Private Const NUM_LIMIT As Long = 10500         ' rail layer numbers start here
Private Const SOLVE_H As Double = 0.05          ' deck section solver: coarse cell size (m); fine = half
' Step B constants (code values; the workbooks hold them as report text only)
Private Const RAIL_OVER_BALLAST As Double = 0.16 ' sleeper + rail above the ballast: 0.81 m rail level of RTI.mct with 0.60 + 0.05
Private Const WL_HEIGHT As Double = 4#          ' train wind above rail level (2_YUKLER C252)
Private Const CF_HEIGHT As Double = 1.8         ' centrifugal force above rail level (2_YUKLER C160)
Private Const BRAKE_Q As Double = 20#           ' kN/m x alpha (EN 1991-2 6.5.3, 2_YUKLER C150)
Private Const BRAKE_L As Double = 300#          ' m, longest braking length: windows of whole spans, see BrakeWindows
Private Const TRAC_Q As Double = 33#            ' kN/m x alpha (2_YUKLER C144)
Private Const TRAC_L As Double = 30#            ' m, traction length per span case
Private Const RTI_EMB As Double = 100#         ' embankment each side (UIC 774-3 minimum, owner 2026-11-06)
Private Const LM71_Q As Double = 80#            ' kN/m per track, LM71 uniform load (nonlinear live load stages)
Private Const LM71_AX As Double = 1000#         ' kN per track, four 250 kN axles
Private Const LM71_AXL As Double = 6.4          ' m, length the axles replace the uniform load on
Private Const LM71_AXS As Double = 1.6          ' m, axle spacing (EN 1991-2 Figure 6.1)
Private Const TRK_U0 As Double = 0.002          ' m, ballast track law: displacement at the plateau
Private Const TRK_Q_UNL As Double = 12#         ' kN/m per track, unloaded, moderate maintenance (owner 2026-11-05)
Private Const TRK_Q_LOAD As Double = 60#        ' kN/m per track, loaded
Private Const MIN_JOINT_GAP As Double = 0.025   ' m, smallest deck gap at a pier joint without a warning; railway bridges only (owner 2026-12-18), highway bridges will need their own value
Private Const TRK_SLAB_U0 As Double = 0.0005    ' m, slab track on the deck: UIC 774-3 1.2.2 direct fastenings (owner 2026-12-18)
Private Const TRK_SLAB_Q_UNL As Double = 40#    ' kN/m per track, unloaded slab track
Private Const TRK_SLAB_Q_LOAD As Double = 60#   ' kN/m per track, loaded slab track
Private Const CB_AXLE As Double = 28#           ' m, middle of the LM71 axles behind the train head, combined run
Private Const CB_PIERS As Long = 25             ' more piers than this: full run + small model (owner 2026-12-21)
Private Const CB_TOP As Long = 30               ' short run: train positions taken from each list; 15 later if the governing ones stand near the top (owner 2026-12-22)
Private Const CB_ENDS As Long = 4               ' short run: acceleration positions at each end of the bridge (axes and mid-spans)
Private Const GV_KEYS As String = "SAXMAX,SAXMIN,DB,DV,DU,DABS,DVC,DHC"   ' keys of the record MIDAS_RTI reads
Private Const SLIP_TOL As Double = 0.000001     ' m, a function point this close to the origin is the origin
Private Const RAIL_E As Double = 210000000#     ' kN/m2
Private Const RAIL_SIZE As String = "0.172,0.144,0.033,0.051,0.3,0.015,0,0,0,0" ' m: H, B1, tw, tf1, B2, tf2 of 2 x UIC 60 per track
Private Const SEC_RAIL As Long = 90
Private Const MAT_RAIL As Long = 9
Private Const EQ_FUNC As String = "DD2a"        ' default level: KOS 1, KK level, elastic (owner 2026-11-06)
Private Const EQ_LEVELS As String = "DD2a/DD1/DD2/DD3"   ' order of the window list; the EQ cases use the picked curve (owner 2026-11-16)
Private Const EQ_TORS_DD1 As Double = 0.2      ' DD1: torsion factor on caps and piers (owner 2026-11-16)
Private Const EQ_SHEAR_DD1 As Double = 0.5     ' DD1: shear area factor Asy, Asz on the deck, not the connection slab (owner 2026-11-16)
Private Const EQ_STIFF As Double = 0.5          ' TKDY effective bending stiffness: deck, cap, pier
Private Const EQ_STIFF_SLAB As Double = 0.25    ' TKDY: connection slab
Private Const RITZ_X As Long = 35, RITZ_Y As Long = 35, RITZ_Z As Long = 30   ' for now (owner 2026-11-06)
Private Const PDEL_ITER As Long = 5            ' seismic model P-Delta iterations (owner's model 2026-11-13)
Private Const PDEL_TOL As Double = 0.00001     ' and convergence tolerance
Private Const LINK_ON_SKEW As Boolean = False   ' bearing link axes along the girders on a skewed support (owner 2026-11-09); True = along the support line
Private Const MASS_CASE As String = "LL_KUTLE"  ' uniform train load x Tablo 14 TKDY LL factor: mass and TKDY combinations (owner 2026-11-06)
Private Const MASS_TRACKS As Long = 1           ' LL_KUTLE carries at most this many tracks (owner 2026-11-16)
Private Const BMLD_CHUNK As Long = 60
Private Const Q_BAL As Long = 1, Q_KERB As Long = 2, Q_RAIL As Long = 3, Q_PANEL As Long = 4, Q_PROT As Long = 5, Q_TRK As Long = 6, Q_ENL As Long = 7
' foundation gate (2026-12-01a): constants of the copied MIDAS_TEMEL 2026-11-30b rules keep their values
Private Const SEC_PILE0 As Long = 100           ' pile section k = SEC_PILE0 + k (one per pile diameter and EQ factor)
Private Const MAT_PILE As Long = 4              ' weightless pile material (DEN 0), pier concrete E
Private Const FD_EPS As Double = 0.000001       ' MIDAS_TEMEL EPS
Private Const FD_LTOL As Double = 0.0005        ' MIDAS_TEMEL LTOL: node on an outline
Private Const FD_CHUNK As Long = 1200           ' records per PUT of the large gate-on tables (MIDAS_TEMEL 4 x CHUNK)
Private Const FD_PRES_BYTES As Long = 400000    ' PRES request size (MIDAS_TEMEL PRES_BYTES)
Private Const FD_BG As String = "BG_TEMEL"      ' boundary group of the footing links and the pile springs
Private Const TY_SHEET As String = "TEMEL_YAY"  ' hidden pull sheet of the main workbook (contract 13.2)
Private Const TYPE_PILED As String = "KAZIKLI"
' TEMEL_YAY part 1 = the PY band layout of the EK-2 PY sheet (frozen reference tools/foundation_build/PY_SAYFA.bas; the MIDAS_TEMEL PY_ constants)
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
Private Const PY_KTOL As Double = 0.000001      ' relative: the sheet's secant against the one computed here
Private Const PY_BW As Long = 11                ' band width (columns)
Private Const PY_ROWS As Long = 1310            ' rows of part 1
' combination classes = columns of T_YUK_KATSAYI (TEMEL_YAY group table Z:AE)
Private Const C_SER As Long = 1, C_STRMAX As Long = 2, C_STR4MAX As Long = 3, C_STRMIN As Long = 4, C_TKDY As Long = 5, C_HTKDY As Long = 6

' ---- inputs ----
Private nG As Long, sG As Double, Hg As Double, Lc As Double, deckW As Double
Private tc As Double, eG As Double, eS As Double, eO As Double, denG As Double, denS As Double, clsG As String, clsS As String, clsO As String
Private sark As Double, kyB As Double, kEB As Double, jointL As Double, eAx As Double
Private capS(1 To 5) As Double, capL As Double, capRect As Boolean, capYc As Double, brgW As Double, brgL As Double
Private eLs() As Double, eRs() As Double, ePier() As Double, seatOnLedge() As Boolean
Private nSp As Long, spL() As Double, fixLeft() As Boolean
Private pH() As Double, pSec() As Long     ' pier 1..nSp-1: height, section number
Private pCols() As Long, pSpc() As Double  ' pier 1..nSp-1: number of columns, spacing along the cap (m)
Private nColTied As Long                   ' columns tied to a cap node within COL_MERGE
Private nPS As Long, psTyp() As String, psEn() As Double, psBoy() As Double, psT() As Double
' column stiffness (owner 2026-12-21): choice, on / off, row of each pier in KOLON_RIJITLIK, factors per pier, pier of each element
Private Const CR_SHEET As String = "KOLON_RIJITLIK"
Private crReq As Long, crOn As Boolean, crTab As Range, crRow() As Long, crKy() As Double, crKz() As Double, crEl() As Long, crStamp As String
' deck types: one per Yatay Gabari + Kiris combination
Private nDk As Long, spType() As Long, tHes(1 To MAX_TYPES) As Long, tGab(1 To MAX_TYPES) As Long
Private tNG(1 To MAX_TYPES) As Long, tSG(1 To MAX_TYPES) As Double, tHg(1 To MAX_TYPES) As Double, tLc(1 To MAX_TYPES) As Double
Private tW(1 To MAX_TYPES) As Double, tJoint(1 To MAX_TYPES) As Double, tKb(1 To MAX_TYPES, 1 To 12) As Double, tName(1 To MAX_TYPES) As String
Private tJ(1 To MAX_TYPES) As Double, tAsy(1 To MAX_TYPES) As Double, tAsz(1 To MAX_TYPES) As Double
Private meshDx As Double, linkLen As Double, kFix As Double
Private kb(1 To 12) As Double, kbY(1 To 12) As Double
Private projName As String, clientName As String, bridgeName As String
Private warnText As String, askUser As Boolean, seisMode As Boolean, rtiMode As Boolean
Private rigMap As Object, nTrk As Long, rN(1 To 2) As Long, rNode() As Long, rGr() As Long, rSt() As Double, rTr() As Double, rAng() As Double, rOn() As Boolean
Private rFirst() As Long, rLast() As Long, xNo As Long, xX() As Double, xY() As Double, xZ() As Double, reCnt As Long, rE1() As Long, rE2() As Long, rET() As Long, rEI() As Long
Private rtiCB As Boolean, cbPhase As Long, cbDry As Boolean, cbSlipFile As String, cbF1 As String, cbF2 As String, cbNStg As Long   ' combined run; phase 1 = temperature stages only, 2 = full model, 3 = small model; cbF1 / cbF2 = the .mcb of each
Private cbShort As Boolean, cbMir As Boolean, cbTxt As String   ' short ranked run: phase 1 = ranking model, 3 = second model; True = braking the other way is the mirror; lists for the report
Private slP() As Double, slM() As Double, slOk As Boolean, wL1() As String, wL2() As String   ' slip of every rail spring under TU+ / TU-; axle group of every window
Private cbNf As String, cbSel As Object, cbRec As String, gvV(1 To 8) As Double, gvS(1 To 8) As String, gvP(1 To 8) As String, nfH As LongPtr, nfLen As Double   ' small model: result file of the full run, chosen stages, record, governing values
Private rtiNL As Boolean, nLL As Long, lpA() As Long, lpB() As Long, lpX() As Long
Private nWin As Long, wNm() As String, wA() As Double, wB() As Double, wC() As Double, wD() As Double, wE() As Double, wF() As Double, wBr() As Boolean, wTr() As Boolean, wS() As Long, cut1() As Double, cut2() As Double
Private bgUsed As Object, lgUsed As Object, railItems As Object, fnIds As Object
Private slabTrk As Boolean, rTrS() As Double, fnS As Object, fnB As Object  ' slab track: slab part of each rail node's tributary (owner 2026-12-18)

' ---- model ----
Private nodeKey As Object
Private nX() As Double, nY() As Double, nZ() As Double, nCnt As Long
Private eMat() As Long, eSec() As Long, eN1() As Long, eN2() As Long, eCnt As Long
Private grpDeck As String, grpCap As String, grpPier As String
Private rigdJson As String, elnkJson As String, consJson As String, nLink As Long
Private capSlaves As Object, polyArea As Double, deckArea As Double
' plan: axis points, cap direction (unit), span chord direction (unit), chord length, heading (deg)
Private pxA() As Double, pyA() As Double, rxA() As Double, ryA() As Double, cxS() As Double, cyS() As Double, lenS() As Double, phiS() As Double, phiA() As Double
Private pierAng As Object, maxOff As Double, nAxXY As Long
Private nodeAng As Object   ' node local axis (deg about Z, local x from global X) per node, owner 2026-11-19: cap and pier
                            ' nodes along phiA (skew included), bearing nodes and RTI ground supports along phiS of their span
Private gCz As Double, gIy As Double, gIz As Double, gPer As Double
Private dkLog As String
' Step B
Private tQ(1 To MAX_TYPES, 1 To 7) As Double, tKL(1 To MAX_TYPES) As Double, tKR(1 To MAX_TYPES) As Double, tH1(1 To MAX_TYPES) As Double, tH2(1 To MAX_TYPES) As Double, tPhi(1 To MAX_TYPES) As Double
Private wG As Double, wV As Double, alphaLM As Double, qsk As Double, tuPos As Double, tuNeg As Double, vDes As Double, qvk As Double, railH As Double
Private facRows As Object, dcMax As Double, dcMin As Double, dcMax4 As Double, dwMax As Double, dwMin As Double, eqMain As Double, eqOther As Double
Private specNames As Collection, specJson As Collection, phiByElem As Boolean
Private eqLevel As String   ' spectrum curve of the EQ cases (DD1 / DD2 / DD2a / DD3)
Private skS() As Double, skA() As Double   ' skew per span / per axis (deg), + = support line turned counter-clockwise in plan
Private spR() As Double, dkA() As Long, dkB() As Long, mnA() As Long, mnB() As Long, dxS() As Double
Private brgNode() As Long, brgSpan() As Long, nBrg As Long
Private nFW As Long, fwA() As Long, fwB() As Long
Private loadItems As Object, loadIds As Object, hasCF As Boolean, nCfSpans As Long, cfMax As Double, combNo As Long
' foundation gate (2026-12-01a): window / scripted choice, set on every entry path; fndOn is decided in ReadFoundation
Private fdReq As Long, fdYay As Long, fdMesh As Double, fdPm As Long, fndOn As Boolean, nFnd As Long, tyStamp As String, cleanExtra As String
Private fdPile() As Boolean, fdLab() As String, fdTyp() As String, fdH() As Double, fdEn() As Double, fdBoy() As Double, fdD() As Double, fdGrp() As Long
Private fdL() As Double, curPier As Long   ' the pier's own pile length (TEMEL_YAY part 4 E; 0 = its group's T_KAZIK_BOY); pier being founded (0 = abutment)
Private fdBase As Object, evFac(1 To 6) As Double
' TEMEL_YAY foundation groups used by the KAZIKLI piers
Private nTg As Long, tgNo() As Long, tgRow() As Long, tgName() As String, tgPiers() As String, tgNpx() As Long, tgNpy() As Long, tgSpx() As Double, tgSpy() As Double
Private tgL() As Double, tgDz() As Double, tgKv() As Double, tgMesh() As Double, tgFp() As Double, tgHf() As Double, tgGf() As Double, tgEv() As Double, tgBand() As Long
Private tgLayN() As Long, tgLayD() As Double, tgLayK() As Double, tgPyN() As Long, tgPyD() As Double, tgPyK() As Double
Private tgTzN() As Long, tgTzBot() As Double, tgTzK() As Double, tgQzK() As Double, tgPmX() As Double, tgPmY() As Double
Private tgPmAX() As Double, tgPmAY() As Double   ' Pm Ortalama X / Y of the group (PY band row 9 / 11, column +6; owner G11)
Private tgPyWL() As Double, tgTzWL() As Double, tgSumKh() As Double, tgSumPy() As Double   ' WL = longest pile already warned about
Private bandV As Variant, pyCol As Long, pyWs As Worksheet
' the pier being founded (names of the copied MIDAS_TEMEL rules)
Private secTyp As String, cEn As Double, cBoy As Double, cT As Double, hollow As Boolean, nCol As Long, sCol As Double, curG As Long
Private fLx As Double, fLy As Double, tFt As Double, pDia As Double, zFt As Double, cPx As Double, cPy As Double
Private nPx As Long, nPy As Long, sPx As Double, sPy As Double, lPile As Double, dzPile As Double, kvTip As Double, fPile As Double, hFill As Double, gFill As Double
Private colYc() As Double, fxL() As Double, nFxL As Long, fyL() As Double, nFyL As Long, ftId() As Long, fnP As Long, fnSeg As Long, segL As Double
' foundation model
Private nCnt0 As Long, eCnt0 As Long, nPl As Long, nPresPl As Long, plN() As Long, plThk() As Long, plP() As Double
Private nThk As Long, thkV() As Double, nPileSec As Long, pkD() As Double, pkF() As Double
Private ftRigd As String, rgBuf() As String, nRg As Long, rgM As Object, rgS As Object
Private nSpring As Long, spBuf() As String, sprId() As Long, sprX() As Double, sprY() As Double, sprZ() As Double
' abutment gate (2026-12-04a, docs/global-input/bridge-abutment-gate-plan.md): window / scripted choice, set on every entry
' path; kaOn is decided in ReadAbutments (seismic model only)
Private Const KY_SHEET As String = "KA_YAY"     ' hidden pull sheet of the main workbook (KA_YAY_CEK)
Private Const KA_WTOL As Double = 0.01          ' a bearing bottom this far beyond a wing-wall axis is reported (warning only)
Private kaEqY As Long, kaPEha(1 To 2) As Double, kaPEqx(1 To 2) As Double, kaPEqy(1 To 2) As Double, kaPEgim(1 To 2) As Double   ' EH of the walls: kaEqY 1 = with EQ-Y, 2 = without
Private kaPr As Object, kaNEh As Long, kaRes(1 To 2, 1 To 4) As Double   ' plate -> PRES items, loaded plates, resultants (kN)
Private kaReq As Long, kaMesh As Double, kaOn As Boolean, kaMod(1 To 2) As Boolean, kaStamp As String, kaG(1 To 2) As Long
Private kaTyp(1 To 2) As String              ' abutment type of each end (KA_YAY stamp column J, KA_YAY_CEK 2026-12-11a); "" = older pull
Private kaV(1 To 2) As Object, kaD(1 To 2) As Double, kaFPl(1 To 2) As Double, kaPEv(1 To 2) As Double, kaPEvOn(1 To 2) As Double
Private kaWOut(1 To 2) As Double, kaGFill As Double, kaInfo(1 To 2) As String
Private kaNLo(1 To 2) As Long, kaLo() As Long, kaLoY() As Double, kaW As Object, kaF As Object, kaNCo As Long, kaNMas As Long, kaNPs As Long, kaNEv As Long
' the pier part of the foundation model (FOUNDATION summary and groups SG_KAZIK / SG_TEMEL); abutments follow it
Private nCntP As Long, eCntP As Long, nPlP As Long, nSprP As Long, nPresP As Long, nThkP As Long, nPileSecP As Long
Private nPg As Long, pgPier() As Long, pgB0() As Long, pgB1() As Long, pgP0() As Long, pgP1() As Long   ' per founded pier: first / last pile beam and footing plate (groups SG_KAZIK_P<n> / SG_TEMEL_P<n>)
Private plMt() As Long, plPsf() As Double, thkO() As Double, thkP() As String
' KA_GEO port (tools/bridge_py/KA_GEO.bas 2026-12-04a = MIDAS_KENARAYAK 2026-11-19d geometry from plain numbers)
Private Const KG_EPS As Double = 0.000001
Private Const KG_PI As Double = 3.14159265358979
Private Const KG_FOOT As Long = 1
Private Const KG_STEM As Long = 2
Private Const KG_BACK As Long = 3
Private Const KG_WINGL As Long = 4
Private Const KG_WINGR As Long = 5
Private Const KG_EARL As Long = 6
Private Const KG_EARR As Long = 7

' ---- inputs ----
Private kgNm As String, kgPiled As Boolean, kgSkew As Double
Private kgB As Double, kgL As Double, kgTFt As Double, kgTSt As Double, kgTBw As Double, kgTWg As Double, kgTEr As Double
Private kgHStem As Double, kgHBack As Double, kgHeel As Double, kgToe As Double, kgWOut As Double
Private kgLEar As Double, kgHTip As Double, kgHRoot As Double, kgOffEar As Double
Private kgPDia As Double, kgNPx As Long, kgNPy As Long, kgSPx As Double, kgSPy As Double, kgLPile As Double, kgDz As Double, kgMesh As Double
Private kgGw() As Double, kgNGw As Long        ' girder positions w along the stem line from the footing centre line (optional)

' ---- derived geometry ----
Private kgTan As Double, kgCos As Double, kgE0 As Double, kgXW1 As Double, kgXW2 As Double, kgFi1 As Double, kgFi2 As Double
Private kgVBk As Double, kgVFr As Double, kgYS As Double, kgTStV As Double, kgFLv As Double, kgToeUsed As Double
Private kgZFt As Double, kgZSeat As Double, kgZTop As Double, kgCPx As Double, kgCPy As Double
Private kgNP As Long, kgNSeg As Long, kgSegL As Double, kgEarOn As Boolean
Private kgUF() As Double, kgNUF As Long, kgVF() As Double, kgNVF As Long, kgZW() As Double, kgNZW As Long, kgVE() As Double, kgNVE As Long

' ---- result (indices from 1) ----
Private kgKey As Object
Private kgNN As Long, kgX() As Double, kgY() As Double, kgZ() As Double
Private kgNE As Long, kgEKind() As Long, kgEMem() As Long, kgENn() As Long, kgENd() As Long, kgET() As Double, kgEOff() As Double, kgERj() As Boolean, kgEPs() As Boolean
Private kgNPl As Long
Private kgNR As Long, kgRM() As Long, kgRS() As Long
Private kgNK As Long, kgKN() As Long, kgKD() As Double, kgKS() As Long, kgKI() As Long, kgKJ() As Long
Private kgSeat() As Long, kgNSeat As Long, kgStem() As Long, kgNStem As Long
Private kgWarn As String, kgECu() As Double, kgECv() As Double   ' plate centre (u, v) of the footing and wing plates (EV and EH rules)

' ---- placement ----
Private kgPlaced As Boolean, kgOx As Double, kgOy As Double, kgTx As Double, kgTy As Double, kgSx As Double, kgSy As Double, kgZ0 As Double
Private kgGX() As Double, kgGY() As Double, kgGZ() As Double

Private payloads As Collection
' whole-model RTI MCT writer (RtiMct)
Private Const MCT_TABLES As String = "|UNIT|STYP|MATL|SECT|NODE|ELEM|GRUP|BNGR|LDGR|STLD|MLFC|SKEW|CONS|ELNK|RIGD|BMLD|CNLD|ETMP|MVCD|LLAN|MVHL|MVLDeu|DYFG|STAG|"
Private mctBuf() As String, mctCnt As Long, mctTabs As Object
Private progStep As Long, progTotal As Long
Private Const PROG_BAR_WIDTH As Long = 24

Public Sub MIDAS_KOPRU_OLUSTUR()
    RunBuild "", False, False, False
End Sub

Public Sub MIDAS_KOPRU_PAYLOAD(ByVal outDir As String, Optional ByVal seismicModel As Boolean = False, Optional ByVal rtiModel As Boolean = False, Optional ByVal rtiNonlinear As Boolean = False, Optional ByVal eqLvl As String = "", _
        Optional ByVal temel As Long = 0, Optional ByVal yayTip As Long = 2, Optional ByVal tMesh As Double = 1, Optional ByVal pmMode As Long = 1, _
        Optional ByVal kenar As Long = 0, Optional ByVal kMesh As Double = 1, Optional ByVal eqyMode As Long = 1, _
        Optional ByVal rtiCombined As Boolean = False, Optional ByVal slipFile As String = "")
    ' slipFile (combined run): lines node;TU+;TU- in m; empty = zero slips; PHASE1 = the temperature model of the first step
    rtiCB = rtiModel And rtiCombined: cbDry = True: slOk = False
    cbPhase = IIf(slipFile = "PHASE1", 1, 2): cbSlipFile = IIf(slipFile = "PHASE1", "", slipFile)
    If rtiCB And Left$(slipFile, 6) = "SMALL:" Then cbPhase = 3: cbSlipFile = "": CbSmallFiles Mid$(slipFile, 7)   ' SMALL:<full model .mcb>
    cbShort = rtiCB And Left$(slipFile, 5) = "SHORT"      ' SHORT1 = its first model, SHORT:<solved .mcb> = its second model (a full model does too)
    If cbShort Then cbSlipFile = "": cbPhase = IIf(slipFile = "SHORT1", 1, 3): If cbPhase = 3 Then CbSmallFiles Mid$(slipFile, 7)
    rtiNL = rtiNonlinear And Not rtiCB
    eqLevel = IIf(eqLvl = "", EQ_FUNC, eqLvl): crReq = 0
    If eqLvl = "DD1 MK" Then eqLevel = "DD1": crReq = 1   ' as the project comment writes it
    fdReq = temel: fdYay = yayTip: fdMesh = tMesh: fdPm = pmMode   ' pmMode 1 Satir (per row), 2 Ortalama (owner G11)
    kaReq = kenar: kaMesh = kMesh   ' abutment gate: 1 = Kenar ayak Kazikli model (seismic model only)
    kaEqY = IIf(eqyMode = 2, 2, 1)   ' 1 fill mass + EQ-Y, 2 fill mass only (owner 2026-12-17, E10)
    RunBuild outDir, True, seismicModel, rtiModel
End Sub

' scripted build, no dialogs (tests)
Public Sub MIDAS_KOPRU_BUILD(ByVal reportFile As String, ByVal apiKey As String, Optional ByVal saveModel As Boolean = True, Optional ByVal seismicModel As Boolean = False, Optional ByVal rtiModel As Boolean = False, Optional ByVal rtiNonlinear As Boolean = False, Optional ByVal eqLvl As String = "", _
        Optional ByVal temel As Long = 0, Optional ByVal yayTip As Long = 2, Optional ByVal tMesh As Double = 1, Optional ByVal pmMode As Long = 1, _
        Optional ByVal kenar As Long = 0, Optional ByVal kMesh As Double = 1, Optional ByVal eqyMode As Long = 1, _
        Optional ByVal rtiCombined As Boolean = False, Optional ByVal cbFolder As String = "")
    ' cbFolder (combined run, needed): existing folder for the two new models, see CbFiles
    Dim rep As String
    On Error GoTo Fail
    warnText = ""
    rtiCB = rtiModel And rtiCombined: cbPhase = 1: cbDry = False: slOk = False
    askUser = False
    If rtiCB And Left$(cbFolder, 6) = "SMALL:" Then cbPhase = 3: CbSmallFiles Mid$(cbFolder, 7)   ' SMALL:<full model .mcb>
    cbShort = rtiCB And Left$(cbFolder, 6) = "SHORT:": If cbShort Then cbFolder = Mid$(cbFolder, 7)   ' SHORT:<folder>
    seisMode = seismicModel: rtiMode = rtiModel: rtiNL = rtiNonlinear And Not rtiCB
    eqLevel = IIf(eqLvl = "", EQ_FUNC, eqLvl): crReq = 0
    If eqLvl = "DD1 MK" Then eqLevel = "DD1": crReq = 1   ' as the project comment writes it
    fdReq = temel: fdYay = yayTip: fdMesh = tMesh: fdPm = pmMode   ' pmMode 1 Satir (per row), 2 Ortalama (owner G11)
    kaReq = kenar: kaMesh = kMesh   ' abutment gate: 1 = Kenar ayak Kazikli model (seismic model only)
    kaEqY = IIf(eqyMode = 2, 2, 1)   ' 1 fill mass + EQ-Y, 2 fill mass only (owner 2026-12-17, E10)
    meshDx = DEF_MESH: linkLen = DEF_LINK_LEN: kFix = DEF_K_FIX
    PrepareModel
    McSetKey apiKey
    askUser = False
    If rtiCB And cbPhase = 3 Then
        rep = SendSmall()
    ElseIf rtiCB Then
        CbFiles cbFolder
        If cbShort Then rep = SendShort() Else rep = SendCombined()
    Else
        rep = SendAll(saveModel)
    End If
    WriteText reportFile, rep
    Application.StatusBar = False
    Exit Sub
Fail:
    WriteText reportFile, "FAIL: " & Err.Description
    Application.StatusBar = False
End Sub

Private Sub PrepareModel()
    Application.StatusBar = "MIDAS_KOPRU: reading inputs..."
    ReadInputs ThisWorkbook
    BuildModel
    If seisMode Then SeisChecks ThisWorkbook
    BuildLoads
    If cbShort Then
        If nTrk > 1 Then Err.Raise vbObjectError + 67, , "RTI short run: not tested on two tracks. Use the full combined run."
        cbMir = CbMirror()
    End If
    If rtiCB And cbPhase = 3 Then CbReadFull
    BuildPayloads
End Sub

Private Sub RunBuild(ByVal outDir As String, ByVal dry As Boolean, ByVal seismicModel As Boolean, ByVal rtiModel As Boolean)
    Dim msg As String, rep As String, v As Variant
    On Error GoTo Fail
    warnText = ""
    meshDx = DEF_MESH: linkLen = DEF_LINK_LEN: kFix = DEF_K_FIX
    askUser = Not dry
    seisMode = seismicModel: rtiMode = rtiModel
    If Not dry Then
        v = UiIdx("model", 1)
        seisMode = (v = 2): rtiMode = (v = 3)
        ' live load gate of the RTI model: 1 moving load (default), 2 moving load + nonlinear stages
        rtiNL = rtiMode And (UiIdx("ll", 1) = 2)
        ' 3 combined run, temperature first (owner 2026-12-21)
        ' 4 its small model, after the solve (owner 2026-12-21)
        rtiCB = rtiMode And (UiIdx("ll", 1) >= 3): cbPhase = IIf(UiIdx("ll", 1) = 4, 3, 1): cbDry = False: slOk = False
        cbShort = rtiCB And (UiIdx("ll", 1) = 5)     ' 5 short ranked run (owner 2026-12-22)
        ' earthquake level of the seismic model (owner 2026-11-16), first item = DD2a
        v = UiIdx("dd", 1)
        If v < 1 Or v > UBound(Split(EQ_LEVELS, "/")) + 1 Then v = 1
        eqLevel = Split(EQ_LEVELS, "/")(v - 1)
        ' column stiffness (owner 2026-12-21): 1 Moment-egrilik (default) / 2 0.5; used with Sismik and DD1 only
        crReq = IIf(UiIdx("kr", 1) = 2, 0, 1)
        ' foundation gate (owner 2026-12-01, G1 / G8 / G9): Temel 1 Sabit (default) / 2 Kazik grubu; Yay tipi 1-3; Temel ag boyu
        fdReq = IIf(UiIdx("temel", 1) = 2, 1, 0)
        fdYay = UiIdx("yay", 1)
        fdMesh = UiNum("tmesh", 1)
        ' Pm (owner 2026-12-01, G11): 1 Satir (gercek) = Pm per row from the front, 2 Ortalama = the group's typed average
        fdPm = UiIdx("pm", 1)
        ' abutment gate (owner 2026-12-04, window option A): Kenar ayak 1 Sabit (default) / 2 Kazikli model, and its mesh
        kaReq = IIf(UiIdx("kenar", 1) = 2, 1, 0)
        kaMesh = UiNum("kmesh", 1)
        kaEqY = IIf(UiIdx("eqy", 1) = 2, 2, 1)
    End If
    If Not dry Then
        If Not AskModelValues() Then Exit Sub
    End If
    If rtiCB And cbPhase = 3 And Not dry Then
        v = CbAskFull()
        If v = "" Then Application.StatusBar = False: Exit Sub
        CbSmallFiles CStr(v)
    ElseIf rtiCB And Not dry Then
        v = CbAskFolder()
        If v = "" Then Application.StatusBar = False: Exit Sub
        CbFiles CStr(v)
    End If
    PrepareModel
    If dry Then
        WritePayloads outDir
        Application.StatusBar = False
        Exit Sub
    End If
    If rtiCB And cbPhase = 3 Then
        msg = FitBox(Summary(), "kopru_summary", 170) & vbCrLf & vbCrLf & "Governing stages of the full run:" & vbCrLf & CbSmallText() & vbCrLf & _
              "YES = one NEW model with only these stages is written, analysed and saved:" & vbCrLf & "  " & cbF2 & vbCrLf & _
              "The model open in Civil NX is closed and not changed: SAVE IT FIRST if you need its last edits." & vbCrLf & _
              "NO = stop, nothing is sent to Civil NX."
    ElseIf rtiCB Then
        msg = FitBox(Summary(), "kopru_summary", 170) & vbCrLf & vbCrLf & _
              "YES = two NEW models are written, analysed (" & IIf(cbShort, "both; Civil NX is busy for about half an hour on a long bridge", "first one only") & ") and saved:" & vbCrLf & "  1. " & cbF1 & vbCrLf & "  2. " & cbF2 & vbCrLf & _
              "The model open in Civil NX is closed and not changed: SAVE IT FIRST if you need its last edits." & vbCrLf & _
              "NO = stop, nothing is sent to Civil NX."
    Else
    msg = FitBox(Summary(), "kopru_summary", 170) & vbCrLf & vbCrLf & _
          "YES = WIPE the open Civil NX model, rebuild it as the " & ModelName() & " model and SAVE it." & vbCrLf & _
          "NO = stop, nothing is sent to Civil NX."
    End If
    If UiMsg(msg, vbYesNo + vbQuestion, MSG_TITLE) <> vbYes Then
        Application.StatusBar = False
        Exit Sub
    End If
    If rtiCB And cbPhase = 3 Then
        rep = SendSmall()
    ElseIf cbShort Then
        rep = SendShort()
    ElseIf rtiCB Then
        rep = SendCombined()
    Else
        rep = SendAll()
    End If
    Application.StatusBar = False
    UiMsg FitBox(rep, "kopru_report", 0), IIf(InStr(rep, "FAIL") > 0, vbExclamation, vbInformation), MSG_TITLE
    Exit Sub
Fail:
    Dim d As String: d = Err.Description
    On Error Resume Next
    Application.StatusBar = False
    Application.ScreenUpdating = True
    If dry Then
        MakeDir outDir
        WriteText outDir & "\ERROR.txt", d
    Else
        UiMsg "Stopped: " & d, vbCritical, MSG_TITLE
    End If
End Sub

Private Function AskModelValues() As Boolean
    meshDx = UiNum("mesh", DEF_MESH)
    linkLen = UiNum("link", DEF_LINK_LEN)
    kFix = UiNum("kfix", DEF_K_FIX)
    AskModelValues = True
End Function

Private Sub ReadInputs(wb As Workbook)
    Dim r As Range, gcol As Long, i As Long, v As Variant, n As Long, t As String
    projName = CStr(NmRange(wb, "G_PROJE_ADI").Cells(1).Value)
    clientName = CStr(NmRange(wb, "G_IDARE_ADI").Cells(1).Value)
    bridgeName = CStr(NmRange(wb, "G_KOPRU_ADI").Cells(1).Value)
    tc = Num(NmRange(wb, "G_TABLIYE_KALINLIGI").Cells(1).Offset(0, 1).Value, "Tabliye Kalinligi (INPUT column C)")
    ' concrete E (owner 2026-11-06): static and seismic = AASHTO Ec (INPUT column C), RTI = Eurocode Ecm (column D)
    Dim eCol As Long, eTxt As String
    eCol = IIf(rtiMode, 3, 2): eTxt = IIf(rtiMode, "Ecm (INPUT column D)", "AASHTO Ec (INPUT column C)")
    Set r = NmRange(wb, "G_KIRIS_BETONU"): clsG = CStr(r.Cells(1, 1).Value)
    eG = Num(r.Cells(1, eCol).Value, "Kiris betonu " & eTxt)
    Set r = NmRange(wb, "G_TABLIYE_BETONU"): clsS = CStr(r.Cells(1, 1).Value)
    eS = Num(r.Cells(1, eCol).Value, "Tabliye betonu " & eTxt)
    Set r = NmRange(wb, "G_DIGER_BETONLAR"): clsO = CStr(r.Cells(1, 1).Value)
    eO = Num(r.Cells(1, eCol).Value, "Diger betonlar " & eTxt)
    denG = Num(NmRange(wb, "G_BIRIM_AGIRLIK_ONGERME").Cells(1).Value, "G_BIRIM_AGIRLIK_ONGERME")
    denS = Num(NmRange(wb, "G_BIRIM_AGIRLIK_BETONARME").Cells(1).Value, "G_BIRIM_AGIRLIK_BETONARME")
    For i = 1 To 5
        capS(i) = Num(NmRange(wb, "G_BASLIK_KESIT").Cells(i).Value, "G_BASLIK_KESIT row " & i)
    Next i
    capL = Num(NmRange(wb, "G_BASLIK_BOYU").Cells(1).Value, "G_BASLIK_BOYU")
    ' B1 = B2 = 0: rectangle H x tw (owner 2026-11-09); else MIDAS invert-T (UDT): web tw on top, bottom flange
    ' tf with outstands B1 / B2 (read from the MIDAS shape table: H B1 B2 tw tf; outstand meaning not verified live)
    capRect = (capS(2) = 0 And capS(3) = 0)
    If capS(1) <= 0 Or capS(4) <= 0 Then Err.Raise vbObjectError + 37, , "G_BASLIK_KESIT: H and tw must be > 0."
    If capRect Then
        capYc = capS(1) / 2
    Else
        If capS(5) <= 0 Or capS(5) >= capS(1) Then Err.Raise vbObjectError + 37, , "G_BASLIK_KESIT: tf must be between 0 and H."
        capYc = (capS(4) * (capS(1) - capS(5)) ^ 2 / 2 + (capS(2) + capS(4) + capS(3)) * capS(5) * (capS(1) - capS(5) / 2)) / _
                (capS(4) * (capS(1) - capS(5)) + (capS(2) + capS(4) + capS(3)) * capS(5))
    End If
    brgW = NumOr0(NmRange(wb, "G_MESNET_ENI").Cells(1).Value) / 100#
    brgL = NumOr0(NmRange(wb, "G_MESNET_BOYU").Cells(1).Value) / 100#

    sark = Num(NmRange(wb, "G_SARKIKLIK").Cells(1).Value, "G_SARKIKLIK") / 100#
    Dim rp As Worksheet: Set rp = FirstKdme(wb)
    kyB = Num(LabelValue(rp, 3, "Elastomer Yanal Kesme Rijitli", 19), "Elastomer Yanal Kesme Rijitligi")
    kEB = Num(LabelValue(rp, 3, "Elastomer Eksenel Rijitli", 19), "Elastomer Eksenel Rijitligi")

    ' spans (axis to axis), both columns of the span list, first empty cell ends the list
    ReDim spL(1 To 60)
    n = 0
    For Each v In Array("G_ACIKLIK_LISTE_1", "G_ACIKLIK_LISTE_2")
        Set r = NmRange(wb, CStr(v))
        For i = 1 To r.Cells.Count
            If IsEmpty(r.Cells(i).Value) Or Not IsNumeric(r.Cells(i).Value) Then GoTo SpansDone
            If CDbl(r.Cells(i).Value) <= 0 Then GoTo SpansDone
            n = n + 1: spL(n) = CDbl(r.Cells(i).Value)
        Next i
    Next v
SpansDone:
    nSp = n
    If nSp < 1 Then Err.Raise vbObjectError + 30, , "Span list is empty (G_ACIKLIK_LISTE_1)."
    ReDim Preserve spL(1 To nSp)

    ' span table: fixed end, Yatay Gabari, Kiris, Mesnet
    ReDim fixLeft(1 To nSp): ReDim spType(1 To nSp)
    Set r = NmRange(wb, "G_SABIT_UC")
    nDk = 0
    For i = 1 To nSp
        spType(i) = DeckType(wb, r, i)
        CheckBearing r.Cells(i).Offset(0, 3).Value, "Span " & i
        t = UCase$(Left$(Trim$(CStr(r.Cells(i).Value)), 2))
        If t = "SO" Then
            fixLeft(i) = True
        ElseIf Left$(t, 1) = "S" Then
            fixLeft(i) = False
        Else
            Err.Raise vbObjectError + 31, , "G_SABIT_UC span " & i & ": write SOL or SAG."
        End If
    Next i
    ' last right bearing: the row 'Son' under the 60 span rows
    If StrComp(Trim$(CStr(r.Cells(r.Rows.Count + 1).Offset(0, -1).Value)), "Son", vbTextCompare) <> 0 Then Err.Raise vbObjectError + 35, , "Span table: row 'Son' not found under the last span row."
    CheckBearing r.Cells(r.Rows.Count + 1).Offset(0, 3).Value, "Last right"
    ReadSkew wb, r

    ' pier table: one row per axis, label in column 1 (P1, P2, ...); height, type, width, length in 2..5
    Dim tb As Range, rr As Long, found As Boolean, q As Long, en As Double, boy As Double, th As Double
    Set tb = NmRange(wb, "G_AYAK_TABLOSU")
    nPS = 0
    ReadColStiff wb
    If nSp > 1 Then
        ReDim pH(1 To nSp - 1): ReDim pSec(1 To nSp - 1)
        ReDim psTyp(1 To nSp): ReDim psEn(1 To nSp): ReDim psBoy(1 To nSp): ReDim psT(1 To nSp)
    End If
    For i = 1 To nSp - 1
        found = False
        For rr = 1 To tb.Rows.Count
            If StrComp(Trim$(CStr(tb.Cells(rr, 1).Value)), "P" & i, vbTextCompare) = 0 Then found = True: Exit For
        Next rr
        If Not found Then Err.Raise vbObjectError + 32, , "G_AYAK_TABLOSU: no row for P" & i & "."
        pH(i) = Num(tb.Cells(rr, 2).Value, "P" & i & " height")
        If pH(i) <= 0 Then Err.Raise vbObjectError + 32, , "P" & i & " height must be > 0."
        t = PierShape(CStr(tb.Cells(rr, 3).Value))
        en = Num(tb.Cells(rr, 4).Value, "P" & i & " En / Cap")
        boy = NumOr0(tb.Cells(rr, 5).Value)
        th = NumOr0(tb.Cells(rr, 6).Value)
        If t <> "SR" And boy <= 0 Then Err.Raise vbObjectError + 32, , "P" & i & " Boy must be > 0."
        ' measured 2026-12-21: Civil NX refuses STRK unless En > Boy (owner: stop before the build)
        If t = "STRK" And boy > en - 0.0001 Then Err.Raise vbObjectError + 32, , "P" & i & " is OVAL with En " & JN(en) & " m, Boy " & JN(boy) & " m: Civil NX builds an oval column only when En (along the cap) is larger than Boy (along the bridge)." & IIf(Abs(boy - en) < 0.0001, " Equal sizes: pick DAIRESEL.", "")
        If t = "B" And (th <= 0 Or 2 * th >= en Or 2 * th >= boy) Then Err.Raise vbObjectError + 32, , "P" & i & " Kalinlik is not valid for a box."
        If crOn Then CrPier i, t, en, boy, th
        For q = 1 To nPS
            If psTyp(q) = t And Abs(psEn(q) - en) < 0.0001 And Abs(psBoy(q) - boy) < 0.0001 And Abs(psT(q) - th) < 0.0001 Then Exit For
        Next q
        If q > nPS Then
            nPS = q: psTyp(q) = t: psEn(q) = en: psBoy(q) = boy: psT(q) = th
        End If
        pSec(i) = SEC_PIER0 + q - 1
    Next i
    ReadPierColumns wb, tb
    ReadFoundation wb, tb
    ReadAbutments wb
    ReadLoadData wb
    For i = 1 To nDk
        If (tJoint(i) - tLc(i)) / 2 <= sark + 0.0005 Then warnText = warnText & "- " & tName(i) & ": joint spacing gives no deck-end slab." & vbCrLf
    Next i
End Sub

' ---- column bending stiffness of the second phase (owner 2026-12-21, TKDY 5.4.3.2 and EK 5B) ----
' Seismic model, DD1, window field 'Kolon rijitligi' = Moment-egrilik: every pier element takes its own two bending
' factors (EI)e / (Ec x I gross) of the sheet KOLON_RIJITLIK (KOLON_RIJITLIK_CEK, from the N-M window: steel of 8'7, first
' bar yield under the dead load) instead of EQ_STIFF. k_yy = along the bridge = Iyy of the pier section (depth = Boy),
' k_zz = across = Izz. Element Stiffness Scale Factor (db/ESSF; owner 2026-12-21: most columns have the same section, only
' the steel differs), so the sections stay one per shape; the pier sections then have no db/SECF record, the element record
' holds the torsion factor too. A missing pier, 8'7 saved after the calculation, or another section size, area or Ec than
' here stops the build. '0.5 (sabit)' and every other model: as before.
Private Sub ReadColStiff(wb As Workbook)
    Dim rS As Range, v As Variant, pth As String, t0 As Double, tf As Double, i As Long, k As Long, miss As String, old As String, may As String
    crOn = False: crStamp = "": Set crTab = Nothing
    ReDim crKy(1 To nSp): ReDim crKz(1 To nSp): ReDim crRow(1 To nSp): ReDim crEl(1 To 500)
    If Not (seisMode And eqLevel = "DD1" And crReq = 1 And nSp > 1) Then Exit Sub
    Set rS = CrRange(wb, "M_KR_DAMGA"): Set crTab = CrRange(wb, "M_KR_TABLO")
    If rS.Columns.Count < 5 Or crTab.Columns.Count <> 21 Then Err.Raise vbObjectError + 90, , CR_SHEET & ": other layout than this macro knows: update the macros and pull again (KOLON_RIJITLIK_CEK)."
    ' stamp: 8'7 must not be newer than the calculation
    pth = FdTxt(rS.Cells(1, 2).Value)
    v = rS.Cells(1, 3).Value
    If VarType(v) <> vbDate Then Err.Raise vbObjectError + 91, , CR_SHEET & ": the stamp (M_KR_DAMGA) holds no 8'7 file time: run KOLON_RIJITLIK_CEK again."
    t0 = CDbl(v)
    If Len(pth) > 0 Then
        On Error Resume Next
        If Len(Dir$(pth)) > 0 Then tf = CDbl(FileDateTime(pth))
        On Error GoTo 0
        If tf > t0 + 1.5 / 86400# Then Err.Raise vbObjectError + 91, , "8'7 was saved after the column stiffness was calculated (" & Format(tf, "yyyy-mm-dd hh:nn:ss") & ", " & CR_SHEET & " holds its save of " & Format(t0, "yyyy-mm-dd hh:nn:ss") & _
            "): save the file again in the N-M window (Kolon rijitligi) and pull it (KOLON_RIJITLIK_CEK), or pick '0.5 (sabit)'. " & pth
        If tf = 0 Then warnText = warnText & "- Column stiffness: 8'7 is not at " & pth & " on this PC, its save time was not checked." & vbCrLf
    End If
    For i = 1 To nSp - 1
        For k = 1 To crTab.Rows.Count
            If StrComp(FdTxt(crTab.Cells(k, 1).Value), "P" & i, vbTextCompare) = 0 Then crRow(i) = k: Exit For
        Next k
        If crRow(i) = 0 Then
            miss = miss & IIf(miss = "", "", ", ") & "P" & i
        Else
            Select Case FdTxt(crTab.Cells(crRow(i), 21).Value)
                Case "ok"
                Case "stale": old = old & IIf(old = "", "", ", ") & "P" & i
                Case Else: may = may & IIf(may = "", "", ", ") & "P" & i
            End Select
        End If
    Next i
    If miss <> "" Then Err.Raise vbObjectError + 92, , "Column stiffness: no factor in " & CR_SHEET & " for " & miss & ": 8'7 needs a pier group with GSD results for them, then save the file again in the N-M window and pull it, or pick '0.5 (sabit)'."
    If old <> "" Then Err.Raise vbObjectError + 92, , "Column stiffness: GSD was read before the last force pull of 8'7 for " & old & ": read GSD again in 8'7, save the file again in the N-M window and pull it, or pick '0.5 (sabit)'."
    If may <> "" Then warnText = warnText & "- Column stiffness: GSD may be older than the forces of 8'7 for " & may & "." & vbCrLf
    v = rS.Cells(1, 4).Value
    crStamp = CR_SHEET & " pulled " & IIf(VarType(v) = vbDate, Format(v, "yyyy-mm-dd hh:nn"), FdTxt(v)) & " from " & Mid$(pth, InStrRev(pth, "\") + 1) & " (8'7 save " & Format(t0, "yyyy-mm-dd hh:nn") & "; " & FdTxt(rS.Cells(1, 5).Value) & ")"
    crOn = True
End Sub

Private Function CrRange(wb As Workbook, ByVal nm As String) As Range
    On Error Resume Next
    Set CrRange = wb.Names(nm).RefersToRange
    On Error GoTo 0
    If CrRange Is Nothing Then Err.Raise vbObjectError + 90, , "Kolon rijitligi = Moment-egrilik needs the sheet " & CR_SHEET & " (name " & nm & "): save the file on the page 'Kolon rijitligi' of the N-M window and run KOLON_RIJITLIK_CEK, or pick '0.5 (sabit)'."
End Function

' the factors of pier i, after its section was checked against the one they were calculated with
Private Sub CrPier(ByVal i As Long, ByVal t As String, ByVal en As Double, ByVal boy As Double, ByVal th As Double)
    Dim k As Long, a As Double, d As String, ec As Double
    k = crRow(i)
    Select Case t
        Case "SR": boy = en: a = Atn(1) * en ^ 2
        Case "B": a = en * boy - (en - 2 * th) * (boy - 2 * th)
        Case "SB": a = en * boy
        Case Else: a = Min2(en, boy) * Abs(en - boy) + Atn(1) * Min2(en, boy) ^ 2     ' oval: round ends on the longer side
    End Select
    ec = Num(crTab.Cells(k, 9).Value, CR_SHEET & " P" & i & " Ec")
    d = CrDiff("En", crTab.Cells(k, 4).Value, en, 0.001) & CrDiff("Boy", crTab.Cells(k, 5).Value, boy, 0.001) & CrDiff("area", crTab.Cells(k, 6).Value, a, 0.01) & CrDiff("Ec", ec / 1000#, eO, 0.001)
    If d <> "" Then Err.Raise vbObjectError + 93, , "Column stiffness: P" & i & " was calculated in 8'7 with another section or concrete:" & d & ". Bring 8'7 up to date (DEGER CAGIR, GSD), save the file again in the N-M window and pull it, or pick '0.5 (sabit)'."
    crKy(i) = Num(crTab.Cells(k, 19).Value, CR_SHEET & " P" & i & " k_yy"): crKz(i) = Num(crTab.Cells(k, 20).Value, CR_SHEET & " P" & i & " k_zz")
    If crKy(i) <= 0 Or crKy(i) > 1 Or crKz(i) <= 0 Or crKz(i) > 1 Then Err.Raise vbObjectError + 93, , "Column stiffness: the factors of P" & i & " (" & JN(crKy(i)) & " / " & JN(crKz(i)) & ") must be above 0 and at most 1: pull again."
End Sub

Private Function CrDiff(ByVal what As String, ByVal v As Variant, ByVal here As Double, ByVal tol As Double) As String
    Dim x As Double
    x = Num(v, CR_SHEET & " " & what)
    If Abs(x - here) > tol * Abs(here) Then CrDiff = " " & what & " " & JN(Round(x, 3)) & " (here " & JN(Round(here, 3)) & ")"
End Function

' element e belongs to pier i
Private Sub CrMark(ByVal e As Long, ByVal i As Long)
    If e > UBound(crEl) Then ReDim Preserve crEl(1 To e * 2)
    crEl(e) = i
End Sub

' db/ESSF of the pier elements: no boundary group, as the section factors of this model; "" when nothing is on
Private Function CrEssf(ByVal fT As Double, ByRef n As Long) As String
    Dim e As Long, s As String
    n = 0
    If Not crOn Then Exit Function
    For e = 1 To UBound(crEl)
        If crEl(e) > 0 Then
            n = n + 1
            s = s & IIf(n = 1, "", ",") & QS(CStr(e)) & ":{""ITEMS"":[{""ID"":1,""AREA_SF"":1,""ASY_SF"":1,""ASZ_SF"":1,""IXX_SF"":" & JN(fT) & ",""IYY_SF"":" & JN(crKy(crEl(e))) & _
                ",""IZZ_SF"":" & JN(crKz(crEl(e))) & ",""WGT_SF"":1,""GROUP_NAME"":"""",""iPart"":""Before""}]}"
        End If
    Next e
    CrEssf = s
End Function

' summary line(s) of the DD1 model, "" for every other model
Private Function CrText() As String
    Dim i As Long, j As Long, s As String, p As String, seen As Boolean
    If Not (seisMode And eqLevel = "DD1") Then Exit Function
    If Not crOn Then CrText = vbCrLf & "Column bending x " & JN(EQ_STIFF) & " (sabit)": Exit Function
    s = vbCrLf & "Column bending by moment-curvature (TKDY 5.4.3.2, EK 5B), element factors along / across the bridge:"
    For i = 1 To nSp - 1
        p = "": seen = False
        For j = 1 To nSp - 1
            If Abs(crKy(i) - crKy(j)) < 0.00005 And Abs(crKz(i) - crKz(j)) < 0.00005 Then
                If j < i Then seen = True: Exit For
                p = p & IIf(p = "", "", ",") & "P" & j
            End If
        Next j
        If Not seen Then s = s & vbCrLf & "  " & JN(crKy(i)) & " / " & JN(crKz(i)) & ": " & p
    Next i
    CrText = s & vbCrLf & "  " & crStamp
End Function

' columns per pier (owner 2026-11-13): optional name G_AYAK_KOLON = 2 columns (Kolon Sayisi, Kolon Araligi in m
' along the cap) on the rows of G_AYAK_TABLOSU (INPUT L:M); no name or an empty count = one column.
' The columns are equally spaced, symmetric about the axis and take the section of the pier row (En along the cap).
Private Sub ReadPierColumns(wb As Workbook, tb As Range)
    Dim r As Range, i As Long, rr As Long, v As Variant, nc As Double, w As Double, reach As Double
    If nSp < 2 Then Exit Sub
    ReDim pCols(1 To nSp - 1): ReDim pSpc(1 To nSp - 1)
    For i = 1 To nSp - 1: pCols(i) = 1: Next i
    On Error Resume Next
    Set r = wb.Names("G_AYAK_KOLON").RefersToRange
    On Error GoTo 0
    If r Is Nothing Then Exit Sub
    If r.Columns.Count <> 2 Or r.Row <> tb.Row Or r.Rows.Count <> tb.Rows.Count Or r.Worksheet.Name <> tb.Worksheet.Name Then _
        Err.Raise vbObjectError + 32, , "G_AYAK_KOLON must be 2 columns (Kolon Sayisi, Kolon Araligi) on the rows of G_AYAK_TABLOSU."
    For i = 1 To nSp - 1
        For rr = 1 To tb.Rows.Count
            If StrComp(Trim$(CStr(tb.Cells(rr, 1).Value)), "P" & i, vbTextCompare) = 0 Then Exit For
        Next rr
        If rr <= tb.Rows.Count Then
            v = r.Cells(rr, 1).Value
            If IsError(v) Then Err.Raise vbObjectError + 32, , "P" & i & " Kolon Sayisi: error value."
            If Trim$(CStr(v)) <> "" Then
                nc = Num(v, "P" & i & " Kolon Sayisi")
                If nc < 1 Or nc <> Int(nc) Then Err.Raise vbObjectError + 32, , "P" & i & " Kolon Sayisi must be a whole number, 1 or more."
                pCols(i) = CLng(nc)
                If pCols(i) > 1 Then
                    pSpc(i) = Num(r.Cells(rr, 2).Value, "P" & i & " Kolon Araligi")
                    w = psEn(pSec(i) - SEC_PIER0 + 1)
                    reach = (pCols(i) - 1) / 2# * pSpc(i) + w / 2
                    If pSpc(i) < w - 0.0005 Then Err.Raise vbObjectError + 32, , "P" & i & ": the columns overlap (Kolon Araligi " & Format(pSpc(i), "0.000") & " m < En " & Format(w, "0.000") & " m)."
                    If reach > capL / 2 + 0.0005 Then Err.Raise vbObjectError + 32, , "P" & i & ": the columns reach " & Format(reach, "0.000") & " m from the axis, cap half length " & Format(capL / 2, "0.000") & " m (G_BASLIK_BOYU)."
                End If
            End If
        End If
    Next i
End Sub

' place of column c of pier i along the cap, from the axis (owner 2026-11-13: equal spacing, symmetric)
Private Function ColV(ByVal i As Long, ByVal c As Long) As Double
    ColV = (c - (pCols(i) + 1) / 2#) * pSpc(i)
End Function

' piers with more than one column, for the summary (empty when every pier has one)
Private Function PierColText() As String
    Dim i As Long
    For i = 1 To nSp - 1
        If pCols(i) > 1 Then PierColText = PierColText & IIf(PierColText = "", "; columns: ", ", ") & "P" & i & " " & pCols(i) & " at " & Format(pSpc(i), "0.00") & " m"
    Next i
    If nColTied > 0 Then PierColText = PierColText & " (" & nColTied & " tied to a cap node within " & Format(COL_MERGE * 100, "0") & " cm)"
End Function

' first span sheet of the 4A chapter: bearing values (only Mesnet - 1 today)
Private Function FirstKdme(wb As Workbook) As Worksheet
    Dim i As Long
    On Error Resume Next
    For i = 1 To 6
        Set FirstKdme = wb.Worksheets("4" & Chr$(64 + i) & "_KDME")
        If Not FirstKdme Is Nothing Then Exit For
    Next i
    On Error GoTo 0
    If FirstKdme Is Nothing Then Err.Raise vbObjectError + 56, , "No span sheet 4<letter>_KDME in this workbook."
End Function

Private Function RailMat() As String
    RailMat = QS(CStr(MAT_RAIL)) & ":{""TYPE"":""USER"",""NAME"":""RAY"",""HE_SPEC"":0,""HE_COND"":0,""PLMT"":0,""P_NAME"":"""",""bMASS_DENS"":false,""DAMP_RAT"":0.02,""PARAM"":[{""P_TYPE"":2,""ELAST"":" & JN(RAIL_E) & ",""POISN"":0.3,""THERMAL"":0.000012,""DEN"":0,""MASS"":0}]}"
End Function

Private Function RailSect() As String
    ' the two UIC 60 rails of one track as one rail-shaped H (owner 2026-11-09): head 2 x 72, web 2 x 16.5,
    ' foot 2 x 150, height 172 mm, as the rail of models/RTI.mct halved; A 0.015342 m2, Iyy 6.064e-5 m4
    ' (2 x UIC 60: 0.01534, 6.076e-5), so the Beam Stress table gives the rail stress directly
    RailSect = DbSect(SEC_RAIL, "RAY", SectHead2("CC", 0, 0), "H", RAIL_SIZE)
End Function

Private Function GrupAll() As String
    Dim s As String, i As Long, t As Long, k As Long, n As Long, nl As String, el As String, ax As String
    s = """4"":{""NAME"":""SG_TUM"",""P_TYPE"":0,""N_LIST"":[" & Seq(1, nCnt) & "," & Seq(NUM_LIMIT, NUM_LIMIT + xNo - 1) & "],""E_LIST"":[" & Seq(1, eCnt) & "," & Seq(NUM_LIMIT, NUM_LIMIT + reCnt - 1) & "]}"
    n = 4
    ' groups the RTI result pull reads: rail elements and nodes per track, track nodes (rigid to the deck
    ' on the bridge, fixed on the embankment) per track, deck end node left / right of every axis
    For t = 1 To nTrk
        nl = "": el = ""
        For i = 1 To rN(t): nl = nl & IIf(nl = "", "", ",") & rNode(t, i): Next i
        For i = 1 To reCnt
            If rET(i) = t Then el = el & IIf(el = "", "", ",") & (NUM_LIMIT + i - 1)
        Next i
        n = n + 1: s = s & "," & QS(CStr(n)) & ":{""NAME"":""SG_RAY_" & t & """,""P_TYPE"":0,""N_LIST"":[" & nl & "],""E_LIST"":[" & el & "]}"
        nl = ""
        For i = 1 To rN(t): nl = nl & IIf(nl = "", "", ",") & rGr(t, i): Next i
        n = n + 1: s = s & "," & QS(CStr(n)) & ":{""NAME"":""SG_IZ_" & t & """,""P_TYPE"":0,""N_LIST"":[" & nl & "]}"
    Next t
    For k = 0 To nSp
        ax = IIf(k = 0, "A1", IIf(k = nSp, "A2", "P" & k))
        If k >= 1 Then n = n + 1: s = s & "," & QS(CStr(n)) & ":{""NAME"":""DE_" & ax & "_L"",""P_TYPE"":0,""N_LIST"":[" & eN2(dkB(k)) & "]}"
        If k < nSp Then n = n + 1: s = s & "," & QS(CStr(n)) & ":{""NAME"":""DE_" & ax & "_R"",""P_TYPE"":0,""N_LIST"":[" & eN1(dkA(k + 1)) & "]}"
    Next k
    GrupAll = s
End Function

Private Function Seq(ByVal a As Long, ByVal b As Long) As String
    Dim i As Long, s() As String
    ReDim s(0 To b - a)
    For i = a To b: s(i - a) = CStr(i): Next i
    Seq = Join(s, ",")
End Function

' deck type of span i: one type per Yatay Gabari + Kiris combination
Private Function DeckType(wb As Workbook, r As Range, ByVal i As Long) As Long
    Dim gab As Long, k As Long, d As Long, t As String, p As Long, c As Range
    gab = CLng(Num(r.Cells(i).Offset(0, 1).Value, "Yatay Gabari, span " & i))
    t = Trim$(CStr(r.Cells(i).Offset(0, 2).Value))
    p = InStrRev(t, "-")
    If p = 0 Then Err.Raise vbObjectError + 36, , "Kiris, span " & i & ": '" & t & "' has no Hesap Acikligi number."
    k = CLng(Val(Mid$(t, p + 1)))
    If k < 1 Or k > 6 Then Err.Raise vbObjectError + 36, , "Kiris, span " & i & ": '" & t & "'."
    For d = 1 To nDk
        If tHes(d) = k And tGab(d) = gab Then DeckType = d: Exit Function
    Next d
    If nDk = MAX_TYPES Then Err.Raise vbObjectError + 37, , "More than " & MAX_TYPES & " deck types."
    nDk = nDk + 1: d = nDk
    tHes(d) = k: tGab(d) = gab
    tLc(d) = Num(NmRange(wb, "G_HESAP_ACIKLIK").Cells(k).Value, "G_HESAP_ACIKLIK " & k)
    tNG(d) = CLng(Num(NmRange(wb, "G_KIRIS_SAYISI").Cells(k).Value, "G_KIRIS_SAYISI " & k))
    tSG(d) = Num(NmRange(wb, "G_KIRIS_ARALIK").Cells(k).Value, "G_KIRIS_ARALIK " & k)
    Hg = Num(NmRange(wb, "G_KIRIS_YUKSEKLIGI").Cells(k).Value, "G_KIRIS_YUKSEKLIGI " & k)
    If tNG(d) < 2 Then Err.Raise vbObjectError + 2, , "G_KIRIS_SAYISI " & k & " must be >= 2."
    tW(d) = Num(NmRange(wb, "G_GABARI_KALDIRIM_SOL").Cells(gab).Value, "G_GABARI_KALDIRIM_SOL") + _
            Num(NmRange(wb, "G_GABARI_HAT_1").Cells(gab).Value, "G_GABARI_HAT_1") + _
            NumOr0(NmRange(wb, "G_GABARI_HAT_2").Cells(gab).Value) + _
            Num(NmRange(wb, "G_GABARI_KALDIRIM_SAG").Cells(gab).Value, "G_GABARI_KALDIRIM_SAG")
    ReadGirder wb, CStr(NmRange(wb, "G_KIRIS_TIPI").Cells(k).Value)
    tHg(d) = Hg
    For p = 1 To 12: tKb(d, p) = kb(p): Next p
    Set c = NmRange(wb, "G_GENLESME_DERZ_ARALIGI").Cells(1, 1)
    tJoint(d) = NumOr0(c.Offset(0, k - 1).Value)
    If tJoint(d) <= 0 Then tJoint(d) = Num(c.Value, "G_GENLESME_DERZ_ARALIGI")
    tName(d) = "Deck type " & d & " (Hesap Acikligi " & k & ", Gabari " & gab & ")"
    tKL(d) = NmRange(wb, "G_GABARI_KALDIRIM_SOL").Cells(gab).Value: tKR(d) = NmRange(wb, "G_GABARI_KALDIRIM_SAG").Cells(gab).Value
    tH1(d) = NmRange(wb, "G_GABARI_HAT_1").Cells(gab).Value: tH2(d) = NumOr0(NmRange(wb, "G_GABARI_HAT_2").Cells(gab).Value)
    For p = 1 To 7
        tQ(d, p) = Num(NmRange(wb, CStr(Array("G_YUK_BALAST", "G_YUK_BORDUR", "G_YUK_KORKULUK", "G_YUK_CEPHE_PANELI", "G_YUK_KORUMA_BETONU", "G_YUK_RAY", "G_YUK_ENLEME")(p - 1))).Cells(k).Value, "Yuk Bilgileri (G_YUK_*), Hesap Acikligi " & k)
    Next p
    tPhi(d) = Num(NmRange(wb, "G_PHI3").Cells(k).Value, "G_PHI3, Hesap Acikligi " & k)
    DeckType = d
End Function

Private Sub UseType(ByVal d As Long)
    Dim i As Long
    nG = tNG(d): sG = tSG(d): Hg = tHg(d): Lc = tLc(d): deckW = tW(d): jointL = tJoint(d)
    For i = 1 To 12: kb(i) = tKb(d, i): Next i
    GirderPolygon
End Sub

Private Function DeckSec(ByVal d As Long) As Long
    DeckSec = IIf(d = 1, 1, SEC_DECK0 + d)
End Function

Private Function SlabSec(ByVal d As Long) As Long
    SlabSec = IIf(d = 1, 2, SEC_SLAB0 + d)
End Function

' 4-7 reports only the first bearing today (owner 2026-11-05: it will report the others later)
Private Sub CheckBearing(ByVal v As Variant, ByVal where As String)
    If Val(Mid$(Trim$(CStr(v)), InStrRev(Trim$(CStr(v)), "-") + 1)) <> 1 Then Err.Raise vbObjectError + 38, , where & ": '" & v & "'. 4-7 reports kv and ky for Mesnet - 1 only for now."
End Sub

' plan of the axes: G_AKS_XY (DXF_OKU) if filled, else straight
' TKDY checks of the seismic model, warnings only (owner 2026-11-09): vertical earthquake (4.2.1.3) and
' deck as one bar line (4.3.2.4). Span = axis to axis chord, width = deck width of the span's deck type.
Private Sub SeisChecks(wb As Workbook)
    Dim i As Long, kos As Double, lMax As Double, iMax As Long, r As Double, rMin As Double, iMin As Long
    kos = NumOr0(NmRange(wb, "G_KOPRU_ONEM_SINIFI").Cells(1).Value)
    rMin = 1E+30
    For i = 1 To nSp
        If lenS(i) > lMax Then lMax = lenS(i): iMax = i
        If tW(spType(i)) > 0 Then
            r = lenS(i) / tW(spType(i))
            If r < rMin Then rMin = r: iMin = i
        End If
    Next i
    If lMax > 80 And (kos = 1 Or kos = 2) Then warnText = warnText & "- Span " & iMax & " is " & Format(lMax, "0.0") & " m (> 80 m) with KOS " & kos & ": TKDY 4.2.1.3 asks for the vertical earthquake when DTS is 1 or 2. The model has no Z spectrum case." & vbCrLf
    If iMin > 0 And rMin <= 2 Then warnText = warnText & "- Span " & iMin & ": span / deck width = " & Format(rMin, "0.00") & " (<= 2). TKDY 4.3.2.4 allows the deck as one bar line only above 2 (otherwise 4.3.2.5)." & vbCrLf
End Sub

' skew (owner 2026-11-09): span table Verevlik column (4 right of G_SABIT_UC, T since 2026-11-13) = 1..5 picks G_VEREVLIK B22:F22, 0 or empty
' = square. Degrees from the normal to the girders, + = support line turned counter-clockwise in plan (A1 -> A2
' left to right). A span has its skew at both ends; the two spans at a pier must agree (one cap, one direction).
Private Sub ReadSkew(wb As Workbook, r As Range)
    Dim i As Long, v As Variant, k As Long, sk As Range
    Set sk = NmRange(wb, "G_VEREVLIK").Cells(1)
    ReDim skS(1 To nSp): ReDim skA(0 To nSp)
    For i = 1 To nSp
        v = r.Cells(i).Offset(0, 4).Value
        k = 0
        If Trim$(CStr(v)) <> "" Then
            If Not IsNumeric(v) Then Err.Raise vbObjectError + 63, , "Span table Verevlik, span " & i & ": '" & v & "' (write 1 to 5 = G_VEREVLIK B22:F22, or 0)."
            k = CLng(v)
            If k <> CDbl(v) Or k < 0 Or k > 5 Then Err.Raise vbObjectError + 63, , "Span table Verevlik, span " & i & ": '" & v & "' (write 1 to 5 = G_VEREVLIK B22:F22, or 0)."
        End If
        If k > 0 Then skS(i) = Num(sk.Offset(0, k - 1).Value, "G_VEREVLIK skew " & k & " (INPUT row 22), span " & i)
        If Abs(skS(i)) >= 85 Then Err.Raise vbObjectError + 63, , "Span " & i & ": skew " & skS(i) & " deg cannot be built."
    Next i
    skA(0) = skS(1): skA(nSp) = skS(nSp)
    For i = 1 To nSp - 1
        If Abs(skS(i) - skS(i + 1)) > 0.0001 Then Err.Raise vbObjectError + 64, , "Spans " & i & " and " & i + 1 & " meet at one pier with skews " & skS(i) & " and " & skS(i + 1) & " deg: one cap has one direction."
        skA(i) = skS(i)
    Next i
End Sub

Private Function SkewText() As String
    Dim i As Long, n As Long, mx As Double
    For i = 0 To nSp
        If skA(i) <> 0 Then n = n + 1
        If Abs(skA(i)) > mx Then mx = Abs(skA(i))
    Next i
    If n = 0 Then SkewText = "Skew: none (square)" Else SkewText = "Skew: " & n & " of " & nSp + 1 & " axes, largest " & Format(mx, "0.0") & " deg; bearing links along the " & IIf(LINK_ON_SKEW, "support line", "girders")
End Function

Private Sub BuildPlan()
    Dim i As Long
    ReDim pxA(0 To nSp): ReDim pyA(0 To nSp): ReDim rxA(0 To nSp): ReDim ryA(0 To nSp)
    ReDim cxS(1 To nSp): ReDim cyS(1 To nSp): ReDim lenS(1 To nSp): ReDim phiS(1 To nSp): ReDim phiA(0 To nSp)
    ReDim spR(1 To nSp)
    nAxXY = ReadAxisXY()
    If nAxXY = 0 Then
        warnText = warnText & "- G_AKS_XY is empty: the bridge is built STRAIGHT. Check the name range or run DXF OKU." & vbCrLf
        For i = 1 To nSp: pxA(i) = pxA(i - 1) + spL(i): Next i
    Else
        ' model X = chord A1 to A2
        Dim a As Double, c As Double, sn As Double, xx As Double
        a = Atn2(pyA(nSp) - pyA(0), pxA(nSp) - pxA(0))
        c = Cos(-a): sn = Sin(-a)
        For i = 0 To nSp
            xx = pxA(i) * c - pyA(i) * sn
            pyA(i) = pxA(i) * sn + pyA(i) * c
            pxA(i) = xx
            If Abs(pyA(i)) > maxOff Then maxOff = Abs(pyA(i))
        Next i
    End If
    For i = 1 To nSp
        lenS(i) = Sqr((pxA(i) - pxA(i - 1)) ^ 2 + (pyA(i) - pyA(i - 1)) ^ 2)
        cxS(i) = (pxA(i) - pxA(i - 1)) / lenS(i): cyS(i) = (pyA(i) - pyA(i - 1)) / lenS(i)
        phiS(i) = Atn2(cyS(i), cxS(i)) * 180 / PI
    Next i
    ' cap direction at an axis = bisector of the normals of its two chords
    Dim nx As Double, ny As Double, q As Double, ck As Double, sq As Double
    For i = 0 To nSp
        If i = 0 Then
            nx = -cyS(1): ny = cxS(1)
        ElseIf i = nSp Then
            nx = -cyS(nSp): ny = cxS(nSp)
        Else
            nx = -cyS(i) - cyS(i + 1): ny = cxS(i) + cxS(i + 1)
        End If
        q = Sqr(nx ^ 2 + ny ^ 2)
        rxA(i) = nx / q: ryA(i) = ny / q
        If skA(i) <> 0 Then
            ck = Cos(skA(i) * PI / 180): sq = Sin(skA(i) * PI / 180)
            q = rxA(i): rxA(i) = q * ck - ryA(i) * sq: ryA(i) = q * sq + ryA(i) * ck
        End If
        phiA(i) = Atn2(ryA(i), rxA(i)) * 180 / PI - 90
    Next i
End Sub

' G_AKS_XY (DXF_OKU): axis X / Y in drawing coordinates, A1 first. Returns the number of points
' (0 = name missing or table empty); fills pxA / pyA relative to A1. Each chord must match its span.
Private Function ReadAxisXY() As Long
    Dim t As Range, r As Long, n As Long, i As Long, x0 As Double, y0 As Double, ch As Double
    On Error Resume Next
    Set t = ThisWorkbook.Names("G_AKS_XY").RefersToRange
    On Error GoTo 0
    If t Is Nothing Then Exit Function
    For r = 1 To t.Rows.Count
        If IsEmpty(t.Cells(r, 1).Value) Then Exit For
        n = n + 1
    Next r
    If n = 0 Then Exit Function
    If n <> nSp + 1 Then Err.Raise vbObjectError + 43, , "G_AKS_XY holds " & n & " axis points, the span list needs " & nSp + 1 & ". Run DXF OKU again."
    x0 = Num(t.Cells(1, 1).Value, "G_AKS_XY X row 1"): y0 = Num(t.Cells(1, 2).Value, "G_AKS_XY Y row 1")
    For i = 0 To nSp
        pxA(i) = Num(t.Cells(i + 1, 1).Value, "G_AKS_XY X row " & i + 1) - x0
        pyA(i) = Num(t.Cells(i + 1, 2).Value, "G_AKS_XY Y row " & i + 1) - y0
        If i > 0 Then
            spR(i) = NumOr0(t.Cells(i, 3).Value)   ' span radius next to the table (DXF_OKU): < 0 left, > 0 right, empty = straight
            ch = Sqr((pxA(i) - pxA(i - 1)) ^ 2 + (pyA(i) - pyA(i - 1)) ^ 2)
            If Abs(ch - spL(i)) > 0.05 Then Err.Raise vbObjectError + 44, , "G_AKS_XY: span " & i & " chord " & Format(ch, "0.000") & " m, span list " & Format(spL(i), "0.000") & " m. Run DXF OKU again."
        End If
    Next i
    ReadAxisXY = n
    For i = 1 To nSp
        If spR(i) <> 0 Then Exit Function
    Next i
    warnText = warnText & "- No span radius next to G_AKS_XY: no centrifugal case. Run DXF OKU if the bridge is on a curve." & vbCrLf
End Function

Private Function Atn2(ByVal yy As Double, ByVal xx As Double) As Double
    If Abs(xx) < 0.000000000001 Then
        Atn2 = IIf(yy >= 0, PI / 2, -PI / 2)
    ElseIf xx > 0 Then
        Atn2 = Atn(yy / xx)
    Else
        Atn2 = Atn(yy / xx) + IIf(yy >= 0, PI, -PI)
    End If
End Function

' node of span i at u along the chord from its left axis, v to the left of it
Private Function SpN(ByVal i As Long, ByVal u As Double, ByVal v As Double, ByVal z As Double) As Long
    SpN = AddNode(pxA(i - 1) + u * cxS(i) - v * cyS(i), pyA(i - 1) + u * cyS(i) + v * cxS(i), z)
End Function

' node on the cap line of axis a at distance v from the axis
Private Function CapN(ByVal a As Long, ByVal v As Double, ByVal z As Double) As Long
    CapN = AddNode(pxA(a) + v * rxA(a), pyA(a) + v * ryA(a), z)
    NodeAxis CapN, phiA(a)
End Function

' node local axis of n (owner 2026-11-19): local x at deg from global X in plan, z up; the first call wins;
' 0 is not sent, so a straight square bridge has no db/SKEW table
Private Sub NodeAxis(ByVal n As Long, ByVal deg As Double)
    If Abs(deg) < 0.0000001 Then Exit Sub
    If Not nodeAng.Exists(n) Then nodeAng(n) = deg
End Sub

Private Function SkewJson() As String
    Dim k As Variant, s As String
    For Each k In SortedLongKeys(nodeAng)
        s = s & IIf(s = "", "", ",") & QS(CStr(k)) & ":{""iMETHOD"":1,""ANGLE_X"":0,""ANGLE_Y"":0,""ANGLE_Z"":" & JN(nodeAng(CLng(k))) & "}"
    Next k
    SkewJson = s
End Function

' INPUT column type -> MIDAS DB user shape
Private Function PierShape(ByVal s As String) As String
    Dim t As String: t = UCase$(Trim$(s))
    If t = "OVAL" Then
        PierShape = "STRK"
    ElseIf t = "KUTU" Then
        PierShape = "B"
    ElseIf InStr(t, "RTGEN") > 0 Then
        PierShape = "SB"
    ElseIf InStr(t, "RESEL") > 0 Then
        PierShape = "SR"
    Else
        Err.Raise vbObjectError + 33, , "Pier type '" & s & "' is not supported yet (OVAL, KUTU, DIKDORTGEN, DAIRESEL)."
    End If
End Function

' bearing offsets from the axes (owner 2026-11-09): e = (axis spacing - Hesap Acikligi) / 2 for inner spans,
' axis spacing - Hesap Acikligi for end spans (A1 / A2 bearing axis on the abutment axis); the two spans at a
' pier must give the same e. Seat: rectangle or e on the web = cap top; inverted T with e beyond the web =
' ledge (flange top). Cap length and width are checked against the bearing size (warnings).
Private Sub BearingOffsets()
    Dim i As Long, Lci As Double, ys As Double, d As Variant, msg As String, half As Double, ep As Double
    ReDim eLs(1 To nSp): ReDim eRs(1 To nSp): ReDim ePier(0 To nSp): ReDim seatOnLedge(0 To nSp)
    For i = 1 To nSp
        Lci = tLc(spType(i))
        If nSp = 1 Then
            eLs(i) = 0: eRs(i) = 0
        ElseIf i = 1 Then
            eLs(i) = 0: eRs(i) = lenS(i) - Lci
        ElseIf i = nSp Then
            eLs(i) = lenS(i) - Lci: eRs(i) = 0
        Else
            eLs(i) = (lenS(i) - Lci) / 2: eRs(i) = eLs(i)
        End If
        If eLs(i) < -0.0005 Or eRs(i) < -0.0005 Then msg = msg & "span " & i & ": axis spacing " & Format(lenS(i), "0.000") & " m < Hesap Acikligi " & Lci & " m; "
    Next i
    For i = 1 To nSp - 1
        If Abs(eRs(i) - eLs(i + 1)) > 0.02 Then msg = msg & "axis " & i & ": " & Format(eRs(i), "0.000") & " m from span " & i & ", " & Format(eLs(i + 1), "0.000") & " m from span " & i + 1 & "; "
        ePier(i) = IIf(eRs(i) > eLs(i + 1), eRs(i), eLs(i + 1))
        seatOnLedge(i) = (Not capRect) And ePier(i) * Cos(skA(i) * PI / 180) > capS(4) / 2 + 0.0005
    Next i
    If msg <> "" Then Err.Raise vbObjectError + 38, , "Axis to bearing distance does not fit the span list and Hesap Acikligi: " & msg
    DeckGapCheck
    ' warnings: bearings on the cap
    For i = 1 To nSp - 1
        ep = ePier(i) * Cos(skA(i) * PI / 180)
        If capRect Or Not seatOnLedge(i) Then
            If ep + brgL / 2 > capS(4) / 2 + 0.0005 Then warnText = warnText & "- Axis " & i & ": bearing (e " & Format(ePier(i), "0.000") & " + " & brgL / 2 & ") reaches past the cap width " & capS(4) & " m." & vbCrLf
        Else
            half = capS(4) / 2 + IIf(capS(2) < capS(3), capS(2), capS(3))
            If ep + brgL / 2 > half + 0.0005 Or ep - brgL / 2 < capS(4) / 2 - 0.0005 Then warnText = warnText & "- Axis " & i & ": bearing (e " & Format(ePier(i), "0.000") & " m, length " & brgL & " m) does not fit on the ledge between " & capS(4) / 2 & " and " & Format(half, "0.000") & " m." & vbCrLf
        End If
        For Each d In Array(spType(i), spType(i + 1))
            ys = (tNG(d) - 1) / 2# * tSG(d) / Cos(skA(i) * PI / 180) + brgW / 2
            If ys > capL / 2 + 0.0005 Then warnText = warnText & "- Axis " & i & ": outer bearing reaches " & Format(ys, "0.000") & " m from the axis, cap half length " & Format(capL / 2, "0.000") & " m." & vbCrLf
        Next d
    Next i
End Sub

' deck overlap at a pier joint (owner 2026-12-18): BuildModel ends each deck at bearing + ext, ext =
' (G_GENLESME_DERZ_ARALIGI of the span's Hesap Acikligi type - Hesap Acikligi) / 2, at least the sag length; the
' gap along the axis at pier i = (eRs(i) - ext(i)) + (eLs(i + 1) - ext(i + 1)); gap <= 0 stops every build kind
' before anything is sent to Civil NX; 0 < gap < MIN_JOINT_GAP gives a warning (owner polls 2026-12-18: gap along the
' axis, modelled deck end, warning below 25 mm for railway bridges only)
Private Sub DeckGapCheck()
    Dim i As Long, d1 As Long, d2 As Long, x1 As Double, x2 As Double, gap As Double, nOv As Long, nSm As Long
    Dim first As String, more As String, small As String
    For i = 1 To nSp - 1
        d1 = spType(i): d2 = spType(i + 1)
        x1 = DeckExt(d1): x2 = DeckExt(d2)
        gap = (eRs(i) - x1) + (eLs(i + 1) - x2)
        If gap <= 0.000001 Then
            nOv = nOv + 1
            If nOv = 1 Then
                first = "P" & i & ": span " & i & " (Hesap Acikligi " & tHes(d1) & " = " & tLc(d1) & " m, joint spacing " & tJoint(d1) & " m, axis spacing " & Format(lenS(i), "0.000") & " m, deck end " & _
                        AxisSide(eRs(i) - x1) & ") and span " & i + 1 & " (Hesap Acikligi " & tHes(d2) & " = " & tLc(d2) & " m, joint spacing " & tJoint(d2) & " m, axis spacing " & _
                        Format(lenS(i + 1), "0.000") & " m, deck end " & AxisSide(eLs(i + 1) - x2) & ") overlap by " & Format(-gap * 1000, "0") & " mm"
            ElseIf nOv <= 13 Then
                more = more & IIf(more = "", "", ", ") & "P" & i & " " & Format(-gap * 1000, "0") & " mm"
            End If
        ElseIf gap < MIN_JOINT_GAP - 0.0000005 Then
            nSm = nSm + 1
            If nSm <= 12 Then small = small & IIf(small = "", "", ", ") & "P" & i & " " & Format(gap * 1000, "0") & " mm"
        End If
    Next i
    If nOv > 13 Then more = more & " and " & nOv - 13 & " more"
    If nOv > 0 Then Err.Raise vbObjectError + 112, , "Decks overlap at " & nOv & " of " & nSp - 1 & " pier joints. " & first & "." & _
        IIf(more = "", "", " Also: " & more & ".") & " Deck length = joint spacing (Genlesme Derzleri Arasi Mesafe, G_GENLESME_DERZ_ARALIGI, INPUT row 25, " & _
        "column of the Hesap Acikligi type), centred on the span's bearings; with the gaps it must fit the axis spacing."
    If nSm > 12 Then small = small & " and " & nSm - 12 & " more"
    If nSm > 0 Then warnText = warnText & "- Deck joint gap below the railway minimum " & Format(MIN_JOINT_GAP * 1000, "0") & " mm at " & nSm & " of " & nSp - 1 & _
        " pier joints: " & small & "; check Genlesme Derzleri Arasi Mesafe (G_GENLESME_DERZ_ARALIGI)." & vbCrLf
End Sub

' a deck end measured from the pier axis: short of it (gap side) or past it into the next span
Private Function AxisSide(ByVal v As Double) As String
    If v < 0 Then AxisSide = Format(-v, "0.000") & " m past the axis" Else AxisSide = Format(v, "0.000") & " m short of the axis"
End Function

' how far the deck runs past its bearing at a pier, as BuildModel builds it: the joint half, at least the sag length
Private Function DeckExt(ByVal d As Long) As Double
    DeckExt = (tJoint(d) - tLc(d)) / 2
    If DeckExt <= sark + 0.0005 Then DeckExt = sark
End Function

Private Sub BuildModel()
    Dim i As Long, j As Long, m As Long, k As Long, a As Long, b As Long, xL As Double, xR As Double, ext As Double
    Dim zLs() As Double, y() As Double, dx As Double, zCap() As Double
    Set nodeKey = CreateObject("Scripting.Dictionary")
    Set capSlaves = CreateObject("Scripting.Dictionary")
    Set rigMap = CreateObject("Scripting.Dictionary")
    nCnt = 0: eCnt = 0: nLink = 0: nBrg = 0: nColTied = 0
    ReDim dkA(1 To nSp): ReDim dkB(1 To nSp): ReDim mnA(1 To nSp): ReDim mnB(1 To nSp): ReDim dxS(1 To nSp)
    ReDim brgNode(1 To 2 * nSp): ReDim brgSpan(1 To 2 * nSp)
    grpDeck = "": grpCap = "": grpPier = "": rigdJson = "": elnkJson = "": consJson = ""
    ReDim nX(1 To 2000): ReDim nY(1 To 2000): ReDim nZ(1 To 2000)
    ReDim eMat(1 To 2000): ReDim eSec(1 To 2000): ReDim eN1(1 To 2000): ReDim eN2(1 To 2000)
    ReDim zLs(1 To nSp): ReDim zCap(0 To nSp)
    Set pierAng = CreateObject("Scripting.Dictionary")
    Set nodeAng = CreateObject("Scripting.Dictionary")
    maxOff = 0
    FndReset
    KaReset
    BuildPlan
    For i = 1 To nSp: zLs(i) = -(tHg(spType(i)) + tc) - linkLen: Next i
    ' cap level at a pier = the lower bearing bottom of its two spans
    For i = 1 To nSp - 1
        zCap(i) = IIf(zLs(i) < zLs(i + 1), zLs(i), zLs(i + 1))
    Next i
    BearingOffsets
    ' zCap = bearing seat; cap top above it by H - tf when the bearings sit on the ledges of the inverted T
    Dim zTop() As Double: ReDim zTop(0 To nSp)
    For i = 1 To nSp - 1
        zTop(i) = zCap(i) + IIf(seatOnLedge(i), capS(1) - capS(5), 0)
    Next i

    For i = 1 To nSp
        UseType spType(i)
        xL = eLs(i)
        xR = lenS(i) - eRs(i)
        If Abs(xR - xL - Lc) > 0.01 Then warnText = warnText & "- Span " & i & ": bearing to bearing " & Format(xR - xL, "0.000") & " m, Hesap Acikligi " & Lc & " m." & vbCrLf
        ext = (jointL - Lc) / 2
        m = CLng((xR - xL) / meshDx): If m < 1 Then m = 1
        dx = (xR - xL) / m
        dxS(i) = dx: dkA(i) = eCnt + 1
        If i > 1 And ext > sark + 0.0005 Then Member grpDeck, 2, SlabSec(spType(i)), SpN(i, xL - ext, 0, 0), SpN(i, xL - sark, 0, 0)
        Member grpDeck, 1, DeckSec(spType(i)), SpN(i, xL - sark, 0, 0), SpN(i, xL, 0, 0)
        mnA(i) = eCnt + 1
        For k = 1 To m
            Member grpDeck, 1, DeckSec(spType(i)), SpN(i, xL + (k - 1) * dx, 0, 0), SpN(i, IIf(k = m, xR, xL + k * dx), 0, 0)
        Next k
        mnB(i) = eCnt
        Member grpDeck, 1, DeckSec(spType(i)), SpN(i, xR, 0, 0), SpN(i, xR + sark, 0, 0)
        If i < nSp And ext > sark + 0.0005 Then Member grpDeck, 2, SlabSec(spType(i)), SpN(i, xR + sark, 0, 0), SpN(i, xR + ext, 0, 0)
        dkB(i) = eCnt
    Next i

    For i = 1 To nSp
        UseType spType(i)
        ReDim y(0 To nG - 1)
        For j = 0 To nG - 1: y(j) = (j - (nG - 1) / 2#) * sG: Next j
        xL = eLs(i)
        xR = lenS(i) - eRs(i)
        BearingLine i, xL, i - 1, (i = 1), fixLeft(i), y, zLs(i) + linkLen, zLs(i), zTop(i - 1) - capYc
        BearingLine i, xR, i, (i = nSp), Not fixLeft(i), y, zLs(i) + linkLen, zLs(i), zTop(i) - capYc
    Next i

    ' caps and piers
    Dim ys As Object, yk As Variant, top As Long, q As Variant, sp As Variant, nEl As Long, cc As Long, vc As Double, vm As Double
    For i = 1 To nSp - 1
        Set ys = CreateObject("Scripting.Dictionary")
        AddX ys, -capL / 2: AddX ys, capL / 2: AddX ys, 0
        For Each sp In Array(i, i + 1)
            For j = 0 To tNG(spType(sp)) - 1: AddX ys, (j - (tNG(spType(sp)) - 1) / 2#) * tSG(spType(sp)) / Cos(skA(i) * PI / 180): Next j
        Next sp
        ' a column within COL_MERGE of a cap node already there (bearing, centre) gets no node of its own (owner 2026-11-13)
        For cc = 1 To pCols(i)
            If NearX(ys, ColV(i, cc), COL_MERGE) = ColV(i, cc) Then AddX ys, ColV(i, cc)
        Next cc
        yk = SortedKeys(ys)
        For k = UBound(yk) To 2 Step -1
            Member grpCap, 3, SEC_CAP, CapN(i, yk(k), zTop(i) - capYc), CapN(i, yk(k - 1), zTop(i) - capYc)
        Next k
        ' pier top = cap bottom (owner 2026-11-09), rigid to the cap centroid node; several columns (owner
        ' 2026-11-13): each one built the same way at its place on the cap
        nEl = -Int(-pH(i) / MAX_PIER_EL + 0.000000001)
        If nEl < N_PIER_EL Then nEl = N_PIER_EL
        For cc = 1 To pCols(i)
            vc = ColV(i, cc): vm = NearX(ys, vc, COL_MERGE)
            If Abs(vm - vc) > 0.0005 Then nColTied = nColTied + 1
            top = CapN(i, vc, zTop(i) - capS(1))
            Rigid CapN(i, vm, zTop(i) - capYc), CStr(top)
            a = top
            For k = 1 To nEl
                b = CapN(i, vc, zTop(i) - capS(1) - pH(i) * k / nEl)
                Member grpPier, 3, pSec(i), a, b
                If crOn Then CrMark eCnt, i
                pierAng(CStr(eCnt)) = -phiA(i)
                a = b
            Next k
            ' foundation gate: the base of a KAZIKLI pier's column goes onto its footing (BuildFoundations), else fixed
            If FdPier(i) Then fdBase(CStr(i) & "|" & cc) = a Else Fix1 a
        Next cc
    Next i
    For Each q In capSlaves.Keys
        Rigid CLng(q), CStr(capSlaves(q))
    Next q
    If nCnt >= NUM_LIMIT Or eCnt >= NUM_LIMIT Then Err.Raise vbObjectError + 34, , "Node or element numbers reach " & NUM_LIMIT & " (reserved for the rail layer)."
    ' foundation gate: numbered after the whole bridge (never in RTI, so the rail layer is not touched)
    If fndOn Or kaOn Then BuildFoundations
    DeckProps
End Sub

' one bearing line: deck node -> rigid -> bearing top nodes -> elastic links -> bottom nodes
' -> rigid to the cap (pier) or fixed (abutment)
Private Sub BearingLine(ByVal sp As Long, ByVal u As Double, ByVal axisNo As Long, ByVal abut As Boolean, ByVal fixedEnd As Boolean, y() As Double, ByVal zU As Double, ByVal zL As Double, ByVal zC As Double)
    Dim j As Long, up As Long, lo As Long, sl As String, cn As Long, kLong As Double, tk As Double, ck As Double
    tk = Tan(skA(axisNo) * PI / 180): ck = Cos(skA(axisNo) * PI / 180)
    kLong = IIf(fixedEnd, kFix, kyB)
    For j = 0 To nG - 1
        up = SpN(sp, u - y(j) * tk, y(j), zU)
        lo = SpN(sp, u - y(j) * tk, y(j), zL)
        NodeAxis up, phiS(sp): NodeAxis lo, phiS(sp)
        sl = sl & IIf(sl = "", "", ",") & up
        nLink = nLink + 1
        elnkJson = elnkJson & IIf(elnkJson = "", "", ",") & QS(CStr(nLink)) & ":{""NODE"":[" & up & "," & lo & "],""ANGLE"":" & JN(-phiS(sp) - IIf(LINK_ON_SKEW, skA(axisNo), 0)) & ",""LINK"":""GEN""," & _
            """R_S"":[false,false,false,false,false,false],""SDR"":[" & JN(kEB) & "," & JN(kFix) & "," & JN(kLong) & ",0,0,0],""bSHEAR"":false,""DR"":[0.5,0.5],""BNGR_NAME"":""BG_MESNET""}"
        If abut Then
            ' abutment gate (owner 2026-12-04, P1 changed: as the example model): the bottom of a modelled abutment's
            ' bearing is a slave of the abutment's seat rigid link, else fixed
            If KaAxis(axisNo) > 0 Then KaLoAdd KaAxis(axisNo), lo, y(j) Else Fix1 lo
        Else
            cn = CapN(axisNo, y(j) / ck, zC)
            If capSlaves.Exists(CStr(cn)) Then
                capSlaves(CStr(cn)) = capSlaves(CStr(cn)) & "," & lo
            Else
                capSlaves(CStr(cn)) = CStr(lo)
            End If
        End If
    Next j
    Rigid SpN(sp, u, 0, 0), sl
    nBrg = nBrg + 1: brgNode(nBrg) = SpN(sp, u, 0, 0): brgSpan(nBrg) = sp
End Sub

Private Sub Rigid(ByVal master As Long, ByVal slaves As String)
    If rigMap.Exists(master) Then
        rigMap(master) = rigMap(master) & "," & slaves
    Else
        rigMap(master) = slaves
    End If
End Sub

Private Function RigdAll() As String
    Dim k As Variant
    For Each k In rigMap.Keys
        RigdAll = RigdAll & IIf(RigdAll = "", "", ",") & QS(CStr(k)) & ":{""ITEMS"":[{""ID"":1,""GROUP_NAME"":""BG_MESNET"",""DOF"":111111,""S_NODE"":[" & rigMap(k) & "]}]}"
    Next k
End Function

Private Sub Fix1(ByVal n As Long)
    consJson = consJson & IIf(consJson = "", "", ",") & QS(CStr(n)) & ":{""ITEMS"":[{""ID"":1,""GROUP_NAME"":""BG_MESNET"",""CONSTRAINT"":""1111110""}]}"
End Sub

Private Sub Member(ByRef grp As String, ByVal mat As Long, ByVal sec As Long, ByVal a As Long, ByVal b As Long)
    Dim e As Long
    e = AddElem(mat, sec, a, b)
    grp = grp & IIf(grp = "", "", ",") & e
End Sub

' girder outline (KIRIS_INPUT), X from the girder axis, Y from the soffit, shifted by xs, ys
Private Function GirderPts(ByVal xs As Double, ByVal ys As Double) As String
    Dim k(1 To 12) As Double, i As Long, yA As Double, yB As Double, yC As Double, yD As Double, p As Variant, s As String
    For i = 1 To 12: k(i) = kb(i): Next i
    yA = Hg - k(7): yB = yA - k(8): yC = yB - k(9): yD = k(12)
    p = Array(k(3) / 2, 0#, k(3) / 2, yD, k(2) / 2, yD + k(11), k(2) / 2, yC, k(2) / 2 + k(4), yB, k(1) / 2, yA, k(1) / 2, Hg, _
              -k(1) / 2, Hg, -k(1) / 2, yA, -(k(2) / 2 + k(4)), yB, -k(2) / 2, yC, -k(2) / 2, yD + k(11), -k(3) / 2, yD, -k(3) / 2, 0#)
    For i = 0 To UBound(p) Step 2
        s = s & IIf(i = 0, "", ", ") & JN(p(i) + xs) & ", " & JN(p(i + 1) + ys)
    Next i
    GirderPts = s
End Function

' girder properties from the outline (polygon formulas): area, centroid above the soffit, I about the
' horizontal and vertical centroid axes, perimeter
Private Sub GirderPolygon()
    Dim a() As String, i As Long, n As Long, px() As Double, py() As Double, q As Long, c As Double
    Dim sa As Double, sy As Double, sxx As Double, syy As Double, per As Double
    a = Split(GirderPts(0, 0), ",")
    n = (UBound(a) + 1) / 2
    ReDim px(1 To n): ReDim py(1 To n)
    For i = 1 To n
        px(i) = Val(a(2 * i - 2)): py(i) = Val(a(2 * i - 1))
    Next i
    For i = 1 To n
        q = IIf(i = n, 1, i + 1)
        c = px(i) * py(q) - px(q) * py(i)
        sa = sa + c
        sy = sy + (py(i) + py(q)) * c
        sxx = sxx + (py(i) ^ 2 + py(i) * py(q) + py(q) ^ 2) * c
        syy = syy + (px(i) ^ 2 + px(i) * px(q) + px(q) ^ 2) * c
        per = per + Sqr((px(q) - px(i)) ^ 2 + (py(q) - py(i)) ^ 2)
    Next i
    polyArea = Abs(sa) / 2
    gCz = Abs(sy / (3 * sa))
    gIy = Abs(sxx) / 12 - polyArea * gCz ^ 2
    gIz = Abs(syy) / 12
    gPer = per
    deckArea = nG * polyArea + deckW * tc * eS / eG
End Sub

' three stiffness lines of a composite part (section properties in the MCT layout)
Private Function StiffLines(ByVal a As Double, ByVal aRaw As Double, ByVal asy As Double, ByVal asz As Double, ByVal ixx As Double, ByVal iyy As Double, ByVal izz As Double, _
        ByVal hw As Double, ByVal hwB As Double, ByVal cTop As Double, ByVal cBot As Double, ByVal per As Double, ByVal cy As Double, ByVal cz As Double) As String
    StiffLines = "       " & JN(a) & ", " & JN(aRaw) & ", " & JN(asy) & ", " & JN(asz) & ", " & JN(ixx) & ", " & JN(iyy) & ", " & JN(izz) & vbCrLf & _
        "       " & JN(hw) & ", " & JN(hw) & ", " & JN(cTop) & ", " & JN(cBot) & ", 0, 0, " & JN(per) & ", 0, " & JN(cy) & ", " & JN(cz) & vbCrLf & _
        "       " & JN(-hw) & ", " & JN(hw) & ", " & JN(hwB) & ", " & JN(-hwB) & ", " & JN(cTop) & ", " & JN(cTop) & ", " & JN(-cBot) & ", " & JN(-cBot) & vbCrLf
End Function

' Composite deck section as MCT (COMPOSITE-GEN): part 1 = girders, part 2 = slab. E values give the part ratio.
' Civil NX refuses this section type with zero stiffness lines (live 2026-11-05), so the properties are
' calculated here: A, I and centroids from the polygons; whole-section J, Asy, Asz from DeckProps (Civil NX keeps them as sent).
Private Function DeckMct() As String
    Dim s As String, d As Long
    s = "*UNIT" & vbCrLf & "   KN   , M, KJ, C" & vbCrLf & "*SECT-PSCVALUE" & vbCrLf
    For d = 1 To nDk
        UseType d
        s = s & DeckOne(d)
    Next d
    DeckMct = s & "*ENDDATA" & vbCrLf
End Function

Private Function DeckOne(ByVal d As Long) As String
    Dim s As String, j As Long, y0 As Double, nr As Double, sum2 As Double, yj As Double
    Dim a1 As Double, iy1 As Double, iz1 As Double, asy1 As Double, asz1 As Double, j1 As Double, hw As Double, hwB As Double, per1 As Double
    Dim a2 As Double, iy2 As Double, iz2 As Double, j2 As Double, per2 As Double, cz2 As Double
    Dim aT As Double, czT As Double, iyT As Double, izT As Double, st1 As String
    y0 = -(Hg + tc) / 2
    nr = eS / eG
    For j = 0 To nG - 1
        yj = (j - (nG - 1) / 2#) * sG
        sum2 = sum2 + yj ^ 2
    Next j
    a1 = nG * polyArea: iy1 = nG * gIy: iz1 = nG * gIz + polyArea * sum2
    asz1 = nG * kb(2) * Hg: asy1 = 0.94 * a1
    j1 = nG * (kb(1) * kb(7) ^ 3 + kb(2) * Hg ^ 3 * 0 + kb(3) * kb(12) ^ 3 + Hg * kb(2) ^ 3) / 3
    hw = (nG - 1) / 2# * sG + kb(1) / 2: hwB = (nG - 1) / 2# * sG + kb(3) / 2: per1 = nG * gPer
    a2 = deckW * tc: iy2 = deckW * tc ^ 3 / 12: iz2 = tc * deckW ^ 3 / 12: per2 = 2 * (deckW + tc): cz2 = Hg + tc / 2
    j2 = deckW * tc ^ 3 / 3
    aT = a1 + nr * a2
    czT = (a1 * gCz + nr * a2 * cz2) / aT
    iyT = iy1 + a1 * (gCz - czT) ^ 2 + nr * (iy2 + a2 * (cz2 - czT) ^ 2)
    izT = iz1 + nr * iz2
    st1 = StiffLines(aT, a1 + a2, tAsy(d), tAsz(d), tJ(d), iyT, izT, hw, hwB, Hg + tc - czT, czT, per2, deckW / 2, czT)
    s = s & " SECT=" & DeckSec(d) & ", COMPOSITE-GEN, USTYAPI" & IIf(d = 1, "", "_" & d) & ", CT, 0, 0, 0, 0, 0, 0, YES, NO, CP_G, YES, YES, 1" & vbCrLf & "       PART=1" & vbCrLf
    s = s & StiffLines(a1, a1, asy1, asz1, j1, iy1, iz1, hw, hwB, Hg - gCz, gCz, per1, deckW / 2, gCz) & st1
    s = s & "       1, YES, YES, " & JN(eG) & ", 0.2" & vbCrLf
    For j = 0 To nG - 1
        s = s & "       OPOLY=" & GirderPts((j - (nG - 1) / 2#) * sG, y0) & vbCrLf
    Next j
    s = s & "       PART=2" & vbCrLf & StiffLines(a2, a2, 5 / 6 * a2, a2, j2, iy2, iz2, deckW / 2, deckW / 2, tc / 2, tc / 2, per2, deckW / 2, cz2) & st1
    s = s & "       1, NO, YES, " & JN(eS) & ", 0.2" & vbCrLf
    s = s & "       OPOLY=" & JN(-deckW / 2) & ", " & JN(y0 + Hg + tc) & ", " & JN(-deckW / 2) & ", " & JN(y0 + Hg) & ", " & JN(deckW / 2) & ", " & JN(y0 + Hg) & ", " & JN(deckW / 2) & ", " & JN(y0 + Hg + tc) & vbCrLf
    DeckOne = s
End Function

' ============================================================================
'  DECK SECTION SOLVER: J, Asy, Asz of the whole composite deck (girders + slab, one
'  merged section, slab scaled by Es / Eg). Civil NX keeps the composite stiffness
'  lines as sent, so these values are calculated here from the real outline.
'  Finite volumes on half the deck (symmetry), grid lines on every section vertex:
'    torsion: div((1/n) grad phi) = -2, phi = 0 on the boundary, J = 2 int phi
'    shear:   div(n grad chi) = -n s / I, free boundary, 1 / As = int tau^2 / n
'  Two grids, Richardson extrapolation. Checked against a numpy solution (2026-11-05).
' ============================================================================
Private Sub DeckProps()
    Dim j1 As Double, y1 As Double, z1 As Double, j2 As Double, y2 As Double, z2 As Double, d As Long
    dkLog = ""
    For d = 1 To nDk
        UseType d
        Application.StatusBar = "MIDAS_KOPRU: deck section properties, type " & d & " of " & nDk & "..."
        SolveGrid SOLVE_H, j1, y1, z1
        SolveGrid SOLVE_H / 2, j2, y2, z2
        tJ(d) = 2 * j2 - j1: tAsy(d) = 2 * y2 - y1: tAsz(d) = 2 * z2 - z1
        dkLog = dkLog & tName(d) & ": " & tNG(d) & " x " & tSG(d) & " m, H " & tHg(d) & ", deck " & tW(d) & " m, joint " & tJoint(d) & " m, J " & Format(tJ(d), "0.0000") & _
                ", Asy " & Format(tAsy(d), "0.000") & ", Asz " & Format(tAsz(d), "0.000") & vbCrLf
    Next d
End Sub

' sorted grid lines through every break point, no cell wider than h
Private Function GridLines(pts() As Double, ByVal cnt As Long, ByVal h As Double) As Double()
    Dim i As Long, j As Long, t As Double, n As Long, o() As Double, c As Long, k As Long
    For i = 1 To cnt - 1
        For j = i + 1 To cnt
            If pts(j) < pts(i) Then t = pts(i): pts(i) = pts(j): pts(j) = t
        Next j
    Next i
    ReDim o(1 To 20000)
    c = 1: o(1) = pts(1)
    For i = 2 To cnt
        If pts(i) - o(c) > 0.000001 Then
            t = o(c)
            n = -Int(-(pts(i) - t) / h + 0.000000001)
            For k = 1 To n
                c = c + 1: o(c) = t + (pts(i) - t) * k / n
            Next k
        End If
    Next i
    ReDim Preserve o(1 To c)
    GridLines = o
End Function

Private Sub SolveGrid(ByVal h As Double, ByRef jOut As Double, ByRef asyOut As Double, ByRef aszOut As Double)
    Dim nr As Double, yp(1 To 7) As Double, wp(1 To 7) As Double, g() As Double, nPos As Long
    Dim k1 As Double, k2 As Double, k3 As Double, i As Long, j As Long, q As Long, w As Double, half As Double
    nr = eS / eG: half = deckW / 2
    k1 = kb(1): k2 = kb(2): k3 = kb(3)
    yp(1) = 0: yp(2) = kb(12): yp(3) = kb(12) + kb(11): yp(6) = Hg - kb(7): yp(5) = yp(6) - kb(8): yp(4) = yp(5) - kb(9): yp(7) = Hg
    wp(1) = k3 / 2: wp(2) = k3 / 2: wp(3) = k2 / 2: wp(4) = k2 / 2: wp(5) = k2 / 2 + kb(4): wp(6) = k1 / 2: wp(7) = k1 / 2
    ReDim g(0 To nG - 1)
    For i = 0 To nG - 1: g(i) = (i - (nG - 1) / 2#) * sG: Next i

    Dim px() As Double, cnt As Long, X() As Double, Y() As Double
    ReDim px(1 To 2 + 14 * nG)
    px(1) = 0: px(2) = half: cnt = 2
    For i = 0 To nG - 1
        For q = 1 To 7
            If g(i) + wp(q) >= 0 And g(i) + wp(q) <= half Then cnt = cnt + 1: px(cnt) = g(i) + wp(q)
            If g(i) - wp(q) >= 0 And g(i) - wp(q) <= half Then cnt = cnt + 1: px(cnt) = g(i) - wp(q)
        Next q
    Next i
    X = GridLines(px, cnt, h)
    ReDim px(1 To 8)
    For q = 1 To 7: px(q) = yp(q): Next q
    px(8) = Hg + tc
    Y = GridLines(px, 8, h)

    Dim nx As Long, ny As Long, nn() As Double, id() As Long, m As Long, xc As Double, yc As Double, dmin As Double
    nx = UBound(X) - 1: ny = UBound(Y) - 1
    ReDim nn(1 To nx, 1 To ny): ReDim id(0 To nx + 1, 0 To ny + 1)
    For j = 1 To ny
        yc = (Y(j) + Y(j + 1)) / 2
        If yc > Hg Then
            For i = 1 To nx: nn(i, j) = nr: Next i
        Else
            For q = 1 To 6
                If yc <= yp(q + 1) Then Exit For
            Next q
            If yp(q + 1) - yp(q) > 0 Then w = wp(q) + (wp(q + 1) - wp(q)) * (yc - yp(q)) / (yp(q + 1) - yp(q)) Else w = wp(q)
            For i = 1 To nx
                xc = (X(i) + X(i + 1)) / 2
                dmin = 1E+30
                For q = 0 To nG - 1
                    If Abs(xc - g(q)) < dmin Then dmin = Abs(xc - g(q))
                Next q
                If dmin <= w Then nn(i, j) = 1
            Next i
        End If
    Next j
    For j = 1 To ny
        For i = 1 To nx
            If nn(i, j) > 0 Then m = m + 1: id(i, j) = m
        Next i
    Next j

    Dim nb() As Long, gT() As Double, gS() As Double, dT() As Double, dS() As Double, dA() As Double
    Dim ar() As Double, cx() As Double, cy() As Double, cn() As Double
    ReDim nb(1 To 4, 1 To m): ReDim gT(1 To 4, 1 To m): ReDim gS(1 To 4, 1 To m)
    ReDim dT(1 To m): ReDim dS(1 To m): ReDim dA(1 To m): ReDim ar(1 To m): ReDim cx(1 To m): ReDim cy(1 To m): ReDim cn(1 To m)
    Dim p As Long, a As Long, b As Long, f As Long, L As Double, dp As Double, dq As Double, n1 As Double, n2 As Double, ct As Double, cs As Double
    Dim di As Variant, dj As Variant
    di = Array(1, -1, 0, 0): dj = Array(0, 0, 1, -1)
    For j = 1 To ny
        For i = 1 To nx
            p = id(i, j)
            If p > 0 Then
                n1 = nn(i, j)
                ar(p) = (X(i + 1) - X(i)) * (Y(j + 1) - Y(j))
                cx(p) = (X(i) + X(i + 1)) / 2: cy(p) = (Y(j) + Y(j + 1)) / 2: cn(p) = n1
                For f = 0 To 3
                    a = i + di(f): b = j + dj(f)
                    If di(f) <> 0 Then
                        L = Y(j + 1) - Y(j): dp = (X(i + 1) - X(i)) / 2
                    Else
                        L = X(i + 1) - X(i): dp = (Y(j + 1) - Y(j)) / 2
                    End If
                    If id(a, b) > 0 Then
                        n2 = nn(a, b)
                        If di(f) <> 0 Then dq = (X(a + 1) - X(a)) / 2 Else dq = (Y(b + 1) - Y(b)) / 2
                        ct = L / (dp * n1 + dq * n2)
                        cs = L / (dp / n1 + dq / n2)
                        nb(f + 1, p) = id(a, b): gT(f + 1, p) = ct: gS(f + 1, p) = cs
                        dT(p) = dT(p) + ct: dS(p) = dS(p) + cs: dA(p) = dA(p) + cs
                    ElseIf a = 0 Then
                        dA(p) = dA(p) + L * n1 / dp          ' centre line: Asy is antisymmetric (chi = 0)
                    Else
                        dT(p) = dT(p) + L / (n1 * dp)        ' free boundary: phi = 0
                    End If
                Next f
            End If
        Next i
    Next j

    Dim sA As Double, sZ As Double, cz As Double, iy As Double, iz As Double, rhs() As Double, sol() As Double, e As Double
    ReDim rhs(1 To m): ReDim sol(1 To m)
    For p = 1 To m
        sA = sA + cn(p) * ar(p): sZ = sZ + cn(p) * ar(p) * cy(p)
    Next p
    cz = sZ / sA
    For p = 1 To m
        iy = iy + 2 * cn(p) * ar(p) * (cy(p) - cz) ^ 2
        iz = iz + 2 * cn(p) * ar(p) * cx(p) ^ 2
    Next p

    For p = 1 To m: rhs(p) = 2 * ar(p): Next p
    Pcg nb, gT, dT, rhs, sol, m
    e = 0
    For p = 1 To m: e = e + sol(p) * ar(p): Next p
    jOut = 4 * e

    For p = 1 To m: rhs(p) = cn(p) * (cy(p) - cz) / iy * ar(p): sol(p) = 0: Next p
    Pcg nb, gS, dS, rhs, sol, m
    e = 0
    For p = 1 To m: e = e + sol(p) * rhs(p): Next p
    aszOut = 1 / (2 * e)

    For p = 1 To m: rhs(p) = cn(p) * cx(p) / iz * ar(p): sol(p) = 0: Next p
    Pcg nb, gS, dA, rhs, sol, m
    e = 0
    For p = 1 To m: e = e + sol(p) * rhs(p): Next p
    asyOut = 1 / (2 * e)
End Sub

' conjugate gradients, Jacobi preconditioner; matrix = diag d, off-diagonals -g to neighbours nb
Private Sub Pcg(nb() As Long, g() As Double, d() As Double, b() As Double, x() As Double, ByVal m As Long)
    Dim r() As Double, z() As Double, p() As Double, ap() As Double, i As Long, k As Long, it As Long
    Dim rz As Double, rzNew As Double, pap As Double, al As Double, be As Double, b2 As Double, r2 As Double, s As Double
    ReDim r(1 To m): ReDim z(1 To m): ReDim p(1 To m): ReDim ap(1 To m)
    For i = 1 To m
        r(i) = b(i): z(i) = r(i) / d(i): p(i) = z(i)
        rz = rz + r(i) * z(i): b2 = b2 + b(i) * b(i)
    Next i
    For it = 1 To 30000
        pap = 0
        For i = 1 To m
            s = d(i) * p(i)
            For k = 1 To 4
                If nb(k, i) > 0 Then s = s - g(k, i) * p(nb(k, i))
            Next k
            ap(i) = s: pap = pap + p(i) * s
        Next i
        If pap <= 0 Then Exit For
        al = rz / pap
        r2 = 0: rzNew = 0
        For i = 1 To m
            x(i) = x(i) + al * p(i)
            r(i) = r(i) - al * ap(i)
            z(i) = r(i) / d(i)
            r2 = r2 + r(i) * r(i): rzNew = rzNew + r(i) * z(i)
        Next i
        If r2 < 0.0000000000000001 * b2 Then Exit For
        be = rzNew / rz: rz = rzNew
        For i = 1 To m: p(i) = z(i) + be * p(i): Next i
        If it Mod 200 = 0 Then DoEvents
    Next it
    If it > 30000 Then Err.Raise vbObjectError + 40, , "Deck section solver did not converge."
End Sub

Private Function SectHead2(ByVal pt As String, ByVal vOpt As Long, ByVal vOff As Double) As String
    SectHead2 = """OFFSET_PT"":" & QS(pt) & ",""OFFSET_CENTER"":0,""USER_OFFSET_REF"":0,""HORZ_OFFSET_OPT"":0,""USERDEF_OFFSET_YI"":0,""VERT_OFFSET_OPT"":" & vOpt & ",""USERDEF_OFFSET_ZI"":" & JN(vOff) & ",""USE_SHEAR_DEFORM"":true,""USE_WARPING_EFFECT"":false"
End Function

Private Function DbSect(ByVal no As Long, ByVal nm As String, ByVal head As String, ByVal shp As String, ByVal sz As String) As String
    DbSect = QS(CStr(no)) & ":{""SECTTYPE"":""DBUSER"",""SECT_NAME"":" & QS(nm) & ",""SECT_BEFORE"":{" & head & ",""SHAPE"":" & QS(shp) & ",""DATATYPE"":2,""SECT_I"":{""vSIZE"":[" & sz & "]}}}"
End Function

' RTI: the MIDAS EN04(RC) database = Eurocode Ecm. Static and seismic: user concrete with the AASHTO Ec of the
' workbook (MPa -> kN/m2); Poisson, thermal coefficient and unit weight as the database, only E changes
Private Function MatJson(ByVal no As Long, ByVal cls As String, ByVal eMpa As Double, ByVal den As Double) As String
    Dim prm As String
    If rtiMode Then
        prm = "{""P_TYPE"":1,""STANDARD"":""EN04(RC)"",""CODE"":"""",""DB"":" & QS(EnDb(cls)) & "}"
    Else
        prm = "{""P_TYPE"":2,""ELAST"":" & JN(eMpa * 1000#) & ",""POISN"":0.2,""THERMAL"":0.00001,""DEN"":" & JN(den) & ",""MASS"":0}"
    End If
    MatJson = QS(CStr(no)) & ":{""TYPE"":""CONC"",""NAME"":" & QS(cls) & ",""HE_SPEC"":0,""HE_COND"":0,""bMASS_DENS"":false,""DAMP_RAT"":0.05,""PARAM"":[" & prm & "]}"
End Function

Private Sub BuildPayloads()
    Dim s As String, i As Long, sz As String
    Set payloads = New Collection
    Add "db/UNIT", "{""Assign"":{""1"":{""FORCE"":""KN"",""DIST"":""M"",""HEAT"":""J"",""TEMPER"":""C""}}}"
    Add "db/STYP", "{""Assign"":{""1"":{""STYP"":0,""MASS"":1,""GRAV"":" & JN(GRAV_STYP) & ",""TEMP"":0,""bALIGNBEAM"":false,""bALIGNSLAB"":false,""bMASSOFFSET"":false,""bSELFWEIGHT"":true,""SMASS"":1}}}"
    Add "db/PJCF", "{""Assign"":{""1"":{""PROJECT"":" & QS(Pj(projName)) & ",""USER"":" & QS(Pj(Application.UserName)) & ",""CLIENT"":" & QS(Pj(clientName)) & _
        ",""TITLE"":" & QS(Pj(bridgeName)) & ",""COMMENT"":" & QS(Pj(nSp & " spans; " & SCRIPT_ID & " " & SCRIPT_VERSION & IIf(seisMode, " SEISMIC " & eqLevel & IIf(crOn, " MK", ""), IIf(rtiMode, " RTI" & IIf(rtiCB, " combined" & IIf(cbShort, IIf(cbPhase = 1, " ranking step", " short run"), IIf(cbPhase = 1, " temperature step", IIf(cbPhase = 3, " small model", ""))), ""), "")) & FndTag())) & "}}}"
    Dim sMat As String
    If rtiMode Then sMat = "," & RailMat()
    If fndOn Or kaOn Then sMat = sMat & "," & MatJson(MAT_PILE, clsO & " (W=0)", eO, 0)
    Add "db/MATL", "{""Assign"":{" & MatJson(1, clsG, eG, denG) & "," & MatJson(2, clsS, eS, denS) & "," & MatJson(3, clsO, eO, denS) & sMat & "}}"
    s = ""
    For i = 1 To nDk
        s = s & DbSect(SlabSec(i), "DOSEME" & IIf(i = 1, "", "_" & i), SectHead2("CT", 0, 0), "SB", JN(tc) & "," & JN(tW(i)) & ",0,0,0,0,0,0,0,0") & ","
    Next i
    ' cap nodes sit at the cap centroid (owner 2026-11-09), so the section is centred on them
    If capRect Then
        s = s & DbSect(SEC_CAP, "BASLIK", SectHead2("CC", 0, 0), "SB", JN(capS(1)) & "," & JN(capS(4)) & ",0,0,0,0,0,0,0,0")
    Else
        s = s & DbSect(SEC_CAP, "BASLIK", SectHead2("CC", 0, 0), "UDT", JN(capS(1)) & "," & JN(capS(2)) & "," & JN(capS(3)) & "," & JN(capS(4)) & "," & JN(capS(5)) & ",0,0,0,0,0")
    End If
    For i = 1 To nPS
        If psTyp(i) = "SR" Then
            sz = JN(psEn(i)) & ",0,0,0,0,0,0,0,0,0"
        ElseIf psTyp(i) = "B" Then
            sz = JN(psBoy(i)) & "," & JN(psEn(i)) & "," & JN(psT(i)) & "," & JN(psT(i)) & "," & JN(psEn(i) - psT(i)) & "," & JN(psT(i)) & ",0,0,0,0"
        Else
            sz = JN(psBoy(i)) & "," & JN(psEn(i)) & ",0,0,0,0,0,0,0,0"
        End If
        s = s & "," & DbSect(SEC_PIER0 + i - 1, "KOLON_" & i, SectHead2("CC", 0, 0), psTyp(i), sz)
    Next i
    If fndOn Or kaOn Then s = s & FndPileSect()
    If rtiMode Then s = s & "," & RailSect()
    Add "db/SECT", "{""Assign"":{" & s & "}}"
    If fndOn Or kaOn Then Add "db/THIK", FndThik()
    Add "db/CO_S", SectColorJson()
    s = ""
    If fndOn Or kaOn Then
        FndNodePayloads
    Else
        For i = 1 To nCnt
            s = s & IIf(i = 1, "", ",") & QS(CStr(i)) & ":{""X"":" & JN(nX(i)) & ",""Y"":" & JN(nY(i)) & ",""Z"":" & JN(nZ(i)) & "}"
        Next i
        Add "db/NODE", "{""Assign"":{" & s & "}}"
    End If
    s = ""
    If fndOn Or kaOn Then
        FndElemPayloads
    Else
        For i = 1 To eCnt
            s = s & IIf(i = 1, "", ",") & QS(CStr(i)) & ":{""TYPE"":""BEAM"",""MATL"":" & eMat(i) & ",""SECT"":" & eSec(i) & _
                ",""NODE"":[" & eN1(i) & "," & eN2(i) & ",0,0,0,0,0,0],""ANGLE"":" & JN(IIf(pierAng.Exists(CStr(i)), pierAng(CStr(i)), 0)) & ",""STYPE"":0}"
        Next i
        Add "db/ELEM", "{""Assign"":{" & s & "}}"
    End If
    Dim sAll As String
    If rtiMode Then
        AddRailGeometry
        sAll = "," & GrupAll()
    End If
    If fndOn Or kaOn Then sAll = sAll & FndGrup()
    Add "db/GRUP", "{""Assign"":{""1"":{""NAME"":""SG_TABLIYE"",""P_TYPE"":0,""E_LIST"":[" & grpDeck & "]}," & _
        """2"":{""NAME"":""SG_BASLIK"",""P_TYPE"":0,""E_LIST"":[" & grpCap & "]},""3"":{""NAME"":""SG_KOLON"",""P_TYPE"":0,""E_LIST"":[" & grpPier & "]}" & sAll & "}}"
    If rtiMode Then
        Add "db/BNGR", "{""Assign"":{" & BngrRti() & "}}"
    Else
        Add "db/BNGR", "{""Assign"":{""1"":{""NAME"":""BG_MESNET"",""AUTOTYPE"":0}" & IIf(fndOn Or kaOn, ",""2"":{""NAME"":""" & FD_BG & """,""AUTOTYPE"":0}", "") & "}}"
    End If
    If fndOn Or kaOn Then
        FndSkewPayloads
    ElseIf nodeAng.Count > 0 Then
        Add "db/SKEW", "{""Assign"":{" & SkewJson() & "}}"
    End If
    ' no fixed node left when both gates put every support on springs
    If consJson <> "" Then Add "db/CONS", "{""Assign"":{" & consJson & "}}"
    Add "db/RIGD", "{""Assign"":{" & RigdAll() & ftRigd & "}}"
    If fndOn Or kaOn Then FndSprPayloads
    If rtiMode Then AddRailLinks
    Add "db/ELNK", "{""Assign"":{" & elnkJson & "}}"
    AddLoadPayloads
End Sub

Private Sub WritePayloads(ByVal dirPath As String)
    Dim i As Long, p As Variant
    MakeDir dirPath
    For i = 1 To payloads.Count
        p = payloads(i)
        WriteText dirPath & "\" & Format(i, "00") & "_" & Replace(p(0), "db/", "") & ".json", CStr(p(1))
    Next i
    WriteText dirPath & "\00_SECT_deck.mct", DeckMct()
    If rtiMode And Not rtiNL Then
        Dim apiRest As New Collection, why As String, mct As String
        mct = RtiMct(apiRest, why)
        If mct <> "" Then WriteText dirPath & "\00_RTI_whole.mct", mct Else WriteText dirPath & "\00_RTI_whole_FALLBACK.txt", why
    End If
    WriteText dirPath & "\summary.txt", Summary()
    If rtiCB And cbPhase = 3 Then WriteUtf8 dirPath & IIf(cbShort, "\short_record.txt", "\small_record.txt"), cbRec
End Sub

Private Function SendAll(Optional ByVal saveModel As Boolean = True) As String
    Dim rep As String, i As Long, p As Variant, resp As String, t0 As Single, cleanRep As String, mctPath As String, a As Double
    Dim apiIdx As Collection, mct As String, why As String, mctNote As String, tImp As Single, n As Long
    t0 = Timer
    cleanExtra = ""
    If Not GetKey() Then SendAll = "FAIL: no MAPI key.": Exit Function
    McCloseHttp
    If Not Api("GET", "db/NODE", "", resp) Then SendAll = "FAIL: Civil NX does not answer (db/NODE): " & Left$(resp, 300): Exit Function
    If Not ModelOk(rep) Then SendAll = rep: Exit Function
    If Not ModelTypeOk(rep) Then SendAll = rep: Exit Function
    rep = ""
    ' linear RTI: the whole model as one MCT (owner 2026-12-18); unknown form -> every table by API
    Set apiIdx = New Collection
    If rtiMode And Not rtiNL Then
        Prog "writing the whole-model MCT"
        mct = RtiMct(apiIdx, why)
        If mct = "" And rtiCB Then SendAll = "FAIL: the combined run needs the MCT path (" & why & "). Nothing was written.": Exit Function
        If mct = "" Then mctNote = "MCT path not used (" & why & "): every table by API." & vbCrLf: Set apiIdx = New Collection
    End If
    If mct = "" Then
        For i = 1 To payloads.Count: apiIdx.Add i: Next i
    End If
    ' an empty model needs no clean pass (owner 2026-11-05)
    If ModelIsEmpty() Then
        ProgReset 1 + apiIdx.Count + 4
        cleanRep = "Clean pass skipped: the open model is empty."
    Else
        cleanExtra = CleanProbe()
        ProgReset 2 * (UBound(CleanTables()) + 1) + 1 + apiIdx.Count + 4
        cleanRep = CleanModel()
    End If
    If Left$(cleanRep, 7) = "STOPPED" Then SendAll = cleanRep & vbCrLf & "Nothing was written.": Exit Function
    ' doc/IMPORTMXT replaces the whole model content, so it runs before every JSON table
    If mct <> "" Then
        mctPath = Environ$("TEMP") & "\midas_kopru_rti.mct"
        WriteText mctPath, mct
        Prog "whole model (one MCT import, " & Format$(Len(mct) / 1048576#, "0.0") & " MB)"
        tImp = Timer
        If Not ApiLong("doc/IMPORTMXT", "{""Argument"":" & QS(mctPath) & "}", resp) Then
            SendAll = cleanRep & vbCrLf & "FAIL: MCT import of the whole model (" & mctPath & "): " & Left$(resp, 300) & vbCrLf & "Model is incomplete; nothing saved."
            Exit Function
        End If
        mctNote = "Whole model by one MCT import (" & Format$(Timer - tImp, "0") & " s), " & apiIdx.Count & " tables by API after it." & vbCrLf
    Else
    mctPath = Environ$("TEMP") & "\midas_kopru_sect.mct"
    WriteText mctPath, DeckMct()
    Prog "deck section (MCT import)"
    If Not Api("POST", "doc/IMPORTMXT", "{""Argument"":" & QS(mctPath) & "}", resp) Then
        SendAll = cleanRep & vbCrLf & "FAIL: MCT import of the deck section (" & mctPath & "): " & Left$(resp, 300) & vbCrLf & "Nothing else was written."
        Exit Function
    End If
    End If
    If Not Api("GET", "db/SECT", "", resp) Then resp = ""
    If InStr(resp, "USTYAPI") = 0 Then SendAll = cleanRep & vbCrLf & "FAIL: deck section USTYAPI is not in the model after the MCT import. Nothing else was written.": Exit Function
    For n = 1 To apiIdx.Count
        i = apiIdx(n): p = payloads(i)
        Prog "table " & i & "/" & payloads.Count & "  " & p(0) & "  " & Format$(Len(CStr(p(1))) / 1024#, "0") & " kB"
        If Not Api("PUT", CStr(p(0)), CStr(p(1)), resp) Then
            SendAll = cleanRep & vbCrLf & "FAIL at step " & i & " (" & p(0) & "):" & vbCrLf & Left$(resp, 600) & vbCrLf & vbCrLf & "Model is incomplete; nothing saved."
            Exit Function
        End If
    Next n
    rep = "Read-back:" & vbCrLf
    Prog "read-back nodes"
    If Api("GET", "db/NODE", "", resp) Then rep = rep & "  nodes " & CountOf(resp, """X"":") & " / " & nCnt + xNo & IIf(CountOf(resp, """X"":") = nCnt + xNo, "", "  FAIL") & vbCrLf
    Prog "read-back elements"
    If Api("GET", "db/ELEM", "", resp) Then rep = rep & "  elements " & CountOf(resp, """TYPE"":") & " / " & eCnt + reCnt + nPl & IIf(CountOf(resp, """TYPE"":") = eCnt + reCnt + nPl, "", "  FAIL") & vbCrLf
    Prog "read-back sections"
    If Api("GET", "db/STLD", "", resp) Then rep = rep & "  load cases " & CountOf(resp, """NAME"":") & " / " & CaseList().Count & IIf(CountOf(resp, """NAME"":") = CaseList().Count, "", "  FAIL") & vbCrLf
    If Api("GET", "db/LCOM-GEN", "", resp) Then rep = rep & "  combinations " & CountOf(resp, """iTYPE"":") & " / " & combNo & IIf(CountOf(resp, """iTYPE"":") = combNo, "", "  FAIL") & vbCrLf
    If Api("GET", "db/SECT", "", resp) Then
        UseType 1
        a = SectArea(resp, CStr(DeckSec(1)))
        rep = rep & "  deck section area read " & Format(a, "0.0000") & " m2 (girders " & Format(nG * polyArea, "0.0000") & ", transformed " & Format(deckArea, "0.0000") & ")" & IIf(a > 0, "", "  FAIL: no stiffness in the composite section") & vbCrLf
    End If
    If seisMode Then rep = rep & SecfCheck()
    If fndOn Or kaOn Then rep = rep & FndReadBack()
    If rtiCB Then
        ' the import writes the stages last, in order: END as stage number cbNStg = every stage is there
        resp = ""
        If Not Api("GET", "db/STAG/" & cbNStg, "", resp) Then resp = ""
        rep = rep & "  stages: last one is number " & cbNStg & IIf(InStr(Replace(resp, " ", ""), """NAME"":""END""") > 0, " (END)", "  FAIL: not found") & vbCrLf
    End If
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
    SendAll = cleanRep & vbCrLf & mctNote & "All " & payloads.Count & " tables sent (" & Format(Timer - t0, "0") & " s)." & vbCrLf & rep & vbCrLf & SCRIPT_ID & " " & SCRIPT_VERSION & ", " & bridgeName
End Function

' ---------------------------------------------------------------------------
'  RTI whole-model MCT (owner 2026-12-18): the RTI payloads become one MCT that
'  doc/IMPORTMXT reads in one call (52 spans: 204 s against 4685 s table by
'  table). Tables the MCT does not carry (PJCF, STCT, DYNF, colours, any other)
'  go by API after the import, in payload order. A record form the writer does
'  not know -> "" and the reason in why: the build then sends every table by API.
' ---------------------------------------------------------------------------

Private Sub MctLine(ByVal s As String)
    If mctCnt > UBound(mctBuf) Then ReDim Preserve mctBuf(0 To 2 * UBound(mctBuf) + 1)
    mctBuf(mctCnt) = s: mctCnt = mctCnt + 1
End Sub

' a long line broken at spaces with " \" continuations (as Civil NX exports groups)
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

Private Function MctYN(ByVal b As Variant) As String
    If CBool(b) Then MctYN = "YES" Else MctYN = "NO"
End Function

Private Function MctN(ByVal v As Variant) As String
    If VarType(v) = vbBoolean Then MctN = MctYN(v) Else MctN = JN(CDbl(v))
End Function

Private Function MctRec(ByVal t As String, ByVal k As Variant) As Object
    Dim td As Object
    Set td = mctTabs(t)
    Set MctRec = td(k)
End Function

Private Function MctHas(ByVal r As Object, ByVal f As String) As Boolean
    If r.Exists(f) Then MctHas = Not IsEmpty(r(f))
End Function

' node / element numbers as MCT ranges: 1to790, 791to1318by17, single numbers
Private Function MctRng(ByVal arr As Variant) As String
    Dim a() As Long, b() As Long, n As Long, m As Long, i As Long, j As Long, t As Long, st As Long, o As String
    If IsEmpty(arr) Then Exit Function
    n = UBound(arr) - LBound(arr) + 1
    ReDim a(1 To n)
    For i = 1 To n: a(i) = CLng(arr(LBound(arr) + i - 1)): Next i
    For i = 2 To n                                  ' insertion sort: the lists come sorted
        t = a(i): j = i - 1
        Do While j >= 1
            If a(j) <= t Then Exit Do
            a(j + 1) = a(j): j = j - 1
        Loop
        a(j + 1) = t
    Next i
    ReDim b(1 To n)
    For i = 1 To n
        If m = 0 Then
            m = 1: b(1) = a(i)
        ElseIf a(i) <> b(m) Then
            m = m + 1: b(m) = a(i)
        End If
    Next i
    i = 1
    Do While i <= m
        j = i
        If i + 2 <= m Then
            st = b(i + 1) - b(i)
            Do While j + 1 <= m
                If b(j + 1) - b(j) <> st Then Exit Do
                j = j + 1
            Loop
        End If
        If j - i >= 2 Then
            o = o & " " & b(i) & "to" & b(j) & IIf(st = 1, "", "by" & st)
            i = j + 1
        Else
            o = o & " " & b(i)
            i = i + 1
        End If
    Loop
    MctRng = Mid$(o, 2)
End Function

' database E (kN/m2) as Civil NX exports it for EN04(RC) with USEELAST = NO
Private Function MctDbE(ByVal db As String) As String
    Select Case db
        Case "C45/55": MctDbE = "3.6283e+07"
        Case "C30/37": MctDbE = "3.2836e+07"
        Case Else: MctDbE = "0"
    End Select
End Function

Private Sub MctRows(ByVal tag As String, ByVal items As Collection, ByVal per As Long)
    Dim i As Long, s As String
    For i = 1 To items.Count
        If (i - 1) Mod per = 0 Then
            If s <> "" Then MctLine s
            s = IIf(i = 1, "  " & tag & "=", "        ") & items(i)
        Else
            s = s & ", " & items(i)
        End If
    Next i
    If s <> "" Then MctLine s
End Sub

Private Function MctList(ByVal r As Object, ByVal f As String, ByVal k1 As String, ByVal k2 As String, ByVal def2 As String) As Collection
    Dim c As New Collection, a As Variant, i As Long, x As Object
    a = r(f)
    For i = LBound(a) To UBound(a)
        Set x = a(i)
        c.Add CStr(x(k1))
        If k2 <> "" Then
            If x.Exists(k2) Then c.Add CStr(x(k2)) Else c.Add def2
        End If
    Next i
    Set MctList = c
End Function

Private Function RtiMct(ByVal apiLeft As Collection, ByRef why As String) As String
    Dim i As Long, j As Long, p As Variant, t As String, d As Object, asg As Object, td As Object, k As Variant, r As Object
    Dim b As Object, a As Variant, x As Object, s As String, v As Variant, lcs As Object, lc As Variant, c As Collection, ln As Variant, stgIx As Collection, iv As Variant
    why = ""
    Set mctTabs = CreateObject("Scripting.Dictionary"): Set stgIx = New Collection
    For i = 1 To payloads.Count
        p = payloads(i): t = Mid$(CStr(p(0)), 4)
        If t = "STAG" Then
            ' stages are parsed block by block when they are written: 2000 stages at once took over 5 GB
            stgIx.Add i
            If Not mctTabs.Exists(t) Then mctTabs.Add t, CreateObject("Scripting.Dictionary")
        ElseIf InStr(MCT_TABLES, "|" & t & "|") > 0 Then
            Set d = ParseJson(CStr(p(1)))
            If d Is Nothing Then why = "payload " & i & " (" & t & ") does not parse": Exit Function
            If Not d.Exists("Assign") Then why = "payload " & i & " (" & t & ") has no Assign": Exit Function
            If Not mctTabs.Exists(t) Then mctTabs.Add t, CreateObject("Scripting.Dictionary")
            Set td = mctTabs(t): Set asg = d("Assign")
            For Each k In asg.Keys
                Set td(k) = asg(k)
            Next k
        Else
            apiLeft.Add i
        End If
    Next i
    For Each v In Array("UNIT", "STYP", "MATL", "SECT", "NODE", "ELEM", "GRUP", "BNGR", "LDGR", "STLD", "STAG")
        If Not mctTabs.Exists(v) Then why = "no " & v & " table": Exit Function
    Next v
    ReDim mctBuf(0 To 65535): mctCnt = 0

    Set r = MctRec("UNIT", "1")
    MctLine "*UNIT    ; Unit System": MctLine "   " & r("FORCE") & ", " & r("DIST") & ", " & r("HEAT") & ", " & r("TEMPER")
    Set r = MctRec("STYP", "1")
    ' column order of the Civil NX exports: iSTYP, iMASS, iSMAS, bMASSOFFSET, bSELFWEIGHT, GRAV, TEMPER, ...
    MctLine "*STRUCTYPE    ; Structure Type"
    MctLine "   " & MctN(r("STYP")) & ", " & MctN(r("MASS")) & ", " & MctN(r("SMASS")) & ", " & MctYN(r("bMASSOFFSET")) & ", " & MctYN(r("bSELFWEIGHT")) & ", " & _
            MctN(r("GRAV")) & ", " & MctN(r("TEMP")) & ", " & MctYN(r("bALIGNBEAM")) & ", " & MctYN(r("bALIGNSLAB")) & ", NO, 0"
    MctLine "*NODE    ; Nodes"
    Set td = mctTabs("NODE")
    For Each k In td.Keys
        Set r = td(k): MctLine "   " & k & ", " & MctN(r("X")) & ", " & MctN(r("Y")) & ", " & MctN(r("Z"))
    Next k
    MctLine "*ELEMENT    ; Elements"
    Set td = mctTabs("ELEM")
    For Each k In td.Keys
        Set r = td(k)
        If r("TYPE") <> "BEAM" Then why = "element " & k & " type " & r("TYPE"): Exit Function
        a = r("NODE")
        MctLine "   " & k & ", BEAM, " & MctN(r("MATL")) & ", " & MctN(r("SECT")) & ", " & MctN(a(1)) & ", " & MctN(a(2)) & ", " & MctN(r("ANGLE")) & ", " & IIf(r.Exists("STYPE"), MctN(r("STYPE")), "0")
    Next k
    MctLine "*GROUP    ; Group"
    Set td = mctTabs("GRUP")
    For Each k In td.Keys
        Set r = td(k)
        s = "   " & r("NAME") & ", "
        If MctHas(r, "N_LIST") Then s = s & MctRng(r("N_LIST"))
        s = s & ", "
        If MctHas(r, "E_LIST") Then s = s & MctRng(r("E_LIST"))
        MctLong s & ", " & IIf(r.Exists("P_TYPE"), MctN(r("P_TYPE")), "0")
    Next k
    MctLine "*BNDR-GROUP    ; Boundary Group"
    Set td = mctTabs("BNGR")
    For Each k In td.Keys
        Set r = td(k): MctLine "   " & r("NAME") & ", " & IIf(r.Exists("AUTOTYPE"), MctN(r("AUTOTYPE")), "0")
    Next k
    MctLine "*LOAD-GROUP    ; Load Group"
    Set td = mctTabs("LDGR")
    For Each k In td.Keys
        Set r = td(k): MctLine "   " & r("NAME")
    Next k
    MctLine "*MATERIAL    ; Material"
    Set td = mctTabs("MATL")
    For Each k In td.Keys
        Set r = td(k): a = r("PARAM"): Set x = a(LBound(a))
        s = "   " & k & ", " & r("TYPE") & ", " & r("NAME") & ", " & MctN(r("HE_SPEC")) & ", " & MctN(r("HE_COND")) & ", , C, " & MctYN(r("bMASS_DENS")) & ", " & MctN(r("DAMP_RAT"))
        Select Case CLng(x("P_TYPE"))
            Case 1: MctLine s & ", 1, " & x("STANDARD") & ", " & x("CODE") & ", " & x("DB") & ", NO, " & MctDbE(CStr(x("DB")))
            Case 2: MctLine s & ", 2, " & MctN(x("ELAST")) & ", " & MctN(x("POISN")) & ", " & MctN(x("THERMAL")) & ", " & MctN(x("DEN")) & ", " & MctN(x("MASS"))
            Case Else: why = "material " & k & " P_TYPE " & x("P_TYPE"): Exit Function
        End Select
    Next k
    ' deck PSC section: the module's own MCT text, its *UNIT and *ENDDATA left out
    j = 0
    For Each ln In Split(Replace(DeckMct(), vbCrLf, vbLf), vbLf)
        If Left$(ln, 1) = "*" Then j = IIf(UCase$(Left$(ln, 5)) = "*UNIT" Or UCase$(Left$(ln, 8)) = "*ENDDATA", 0, 1)
        If j = 1 Then MctLine CStr(ln)
    Next ln
    MctLine "*SECTION    ; Section"
    Set td = mctTabs("SECT")
    For Each k In td.Keys
        Set r = td(k)
        If r("SECTTYPE") <> "DBUSER" Then why = "section " & k & " type " & r("SECTTYPE"): Exit Function
        Set b = r("SECT_BEFORE"): Set x = b("SECT_I"): a = x("vSIZE")
        s = "   " & k & ", DBUSER, " & r("SECT_NAME") & ", " & b("OFFSET_PT") & ", " & MctN(b("OFFSET_CENTER")) & ", " & MctN(b("USER_OFFSET_REF")) & ", " & _
            MctN(b("HORZ_OFFSET_OPT")) & ", " & MctN(b("USERDEF_OFFSET_YI")) & ", " & MctN(b("VERT_OFFSET_OPT")) & ", " & MctN(b("USERDEF_OFFSET_ZI")) & ", " & _
            MctYN(b("USE_SHEAR_DEFORM")) & ", " & MctYN(b("USE_WARPING_EFFECT")) & ", " & b("SHAPE") & ", " & MctN(b("DATATYPE"))
        For j = LBound(a) To UBound(a): s = s & ", " & MctN(a(j)): Next j
        MctLine s
    Next k
    MctLine "*STLDCASE    ; Static Load Cases"
    Set td = mctTabs("STLD")
    For Each k In td.Keys
        Set r = td(k): MctLine "   " & r("NAME") & ", " & r("TYPE") & ", " & IIf(r.Exists("DESC"), r("DESC"), "")
    Next k
    If mctTabs.Exists("MLFC") Then
        MctLine "*FORCES-DEFORMATION FUNCTION    ; Forces-Deformation Function"
        Set td = mctTabs("MLFC")
        For Each k In td.Keys
            Set r = td(k)
            MctLine "   FUNC=" & r("NAME") & ", " & r("TYPE") & ", " & MctYN(r("SYMM")) & ", " & IIf(r.Exists("FUNC_ID"), MctN(r("FUNC_ID")), "0")
            a = r("ITEMS"): s = ""
            For j = LBound(a) To UBound(a)
                Set x = a(j)
                s = s & IIf(s = "", "      ", ", ") & MctN(x("X")) & ", " & MctN(x("Y"))
                If (j - LBound(a)) Mod 2 = 1 Then MctLine s: s = ""
            Next j
            If s <> "" Then MctLine s
        Next k
    End If
    If mctTabs.Exists("SKEW") Then
        MctLine "*LOCALAXIS    ; Node Local Axis"
        Set td = mctTabs("SKEW")
        For Each k In td.Keys
            Set r = td(k)
            If CLng(r("iMETHOD")) <> 1 Then why = "local axis " & k & " method " & r("iMETHOD"): Exit Function
            MctLine "   " & k & ", 1, " & MctN(r("ANGLE_X")) & ", " & MctN(r("ANGLE_Y")) & ", " & MctN(r("ANGLE_Z"))
        Next k
    End If
    If mctTabs.Exists("CONS") Then
        MctLine "*CONSTRAINT    ; Supports"
        Set td = mctTabs("CONS")
        For Each k In td.Keys
            Set r = td(k): a = r("ITEMS")
            For j = LBound(a) To UBound(a)
                Set x = a(j): MctLine "   " & k & ", " & x("CONSTRAINT") & ", " & x("GROUP_NAME")
            Next j
        Next k
    End If
    If mctTabs.Exists("ELNK") Then
        MctLine "*ELASTICLINK    ; Elastic Link"
        Set td = mctTabs("ELNK")
        For Each k In td.Keys
            Set r = td(k): a = r("NODE")
            s = "   " & k & ", " & MctN(a(1)) & ", " & MctN(a(2)) & ", "
            Select Case r("LINK")
                Case "GEN"
                    s = s & "GEN, " & MctN(r("ANGLE"))
                    a = r("R_S"): For j = LBound(a) To UBound(a): s = s & ", " & MctYN(a(j)): Next j
                    a = r("SDR"): For j = LBound(a) To UBound(a): s = s & ", " & MctN(a(j)): Next j
                    a = r("DR")
                    MctLine s & ", " & MctYN(r("bSHEAR")) & ", " & MctN(a(1)) & ", " & MctN(a(2)) & ", " & IIf(r.Exists("BNGR_NAME"), r("BNGR_NAME"), "")
                Case "MULTILINEAR"
                    Set x = MctRec("MLFC", CStr(CLng(r("MLFC"))))
                    MctLine s & "MULTI LINEAR, " & MctN(r("ANGLE")) & ", " & MctN(r("DIR")) & ", " & x("NAME") & ", NO, " & MctN(r("DRENDI")) & ", " & IIf(r.Exists("BNGR_NAME"), r("BNGR_NAME"), "")
                Case Else
                    why = "elastic link " & k & " type " & r("LINK"): Exit Function
            End Select
        Next k
    End If
    If mctTabs.Exists("RIGD") Then
        MctLine "*RIGIDLINK    ; Rigid Link"
        Set td = mctTabs("RIGD")
        For Each k In td.Keys
            Set r = td(k): a = r("ITEMS")
            For j = LBound(a) To UBound(a)
                Set x = a(j): MctLong "   " & k & ", " & MctN(x("DOF")) & ", " & MctRng(x("S_NODE")) & ", " & x("GROUP_NAME")
            Next j
        Next k
    End If
    For Each v In Array("BMLD", "CNLD", "ETMP")
        If mctTabs.Exists(v) Then
            Set lcs = CreateObject("Scripting.Dictionary")
            Set td = mctTabs(v)
            For Each k In td.Keys
                Set r = td(k): a = r("ITEMS")
                For j = LBound(a) To UBound(a)
                    Set x = a(j)
                    If Not lcs.Exists(x("LCNAME")) Then lcs.Add x("LCNAME"), New Collection
                    Set c = lcs(x("LCNAME"))
                    If v = "CNLD" Then
                        c.Add "   " & k & ", " & MctN(x("FX")) & ", " & MctN(x("FY")) & ", 0, 0, 0, 0, " & x("GROUP_NAME") & ", "
                    ElseIf v = "ETMP" Then
                        c.Add "   " & k & ", " & MctN(x("TEMP")) & ", " & x("GROUP_NAME")
                    Else
                        If x("CMD") <> "BEAM" Or CBool(x("USE_ECCEN")) Or CBool(x("USE_ADDITIONAL")) Then why = "beam load " & k & " form": Exit Function
                        s = "   " & k & ", BEAM, " & x("TYPE") & ", " & x("DIRECTION") & ", " & MctYN(x("USE_PROJECTION")) & ", NO, LY, , , "
                        Dim dd As Variant, pp As Variant, q As Long
                        dd = x("D"): pp = x("P")
                        For q = 0 To 3: s = s & ", " & MctN(dd(LBound(dd) + q)) & ", " & MctN(pp(LBound(pp) + q)): Next q
                        c.Add s & ", " & x("GROUP_NAME") & ", NO, 0, 0, NO, "
                    End If
                Next j
            Next k
            For Each lc In lcs.Keys
                MctLine "*USE-STLD, " & lc
                MctLine IIf(v = "CNLD", "*CONLOAD    ; Nodal Loads", IIf(v = "ETMP", "*ELTEMPER    ; Element Temperatures", "*BEAMLOAD    ; Element Beam Loads"))
                Set c = lcs(lc)
                For j = 1 To c.Count: MctLine c(j): Next j
            Next lc
        End If
    Next v
    If mctTabs.Exists("MVCD") Then Set r = MctRec("MVCD", "1"): MctLine "*MVLDCODE    ; Moving Load Code": MctLine "   CODE=" & r("CODE")
    If mctTabs.Exists("LLAN") Then
        MctLine "*LINELANE    ; Traffic Line Lanes"
        Set td = mctTabs("LLAN")
        For Each k In td.Keys
            Set r = td(k): Set b = r("COMMON")
            MctLine "   NAME=" & b("LL_NAME") & ", " & b("LOAD_DIST") & ", " & b("GROUP_NAME") & ", " & MctN(b("SKEW_START")) & ", " & MctN(b("SKEW_END")) & ", " & _
                    b("MOVING") & ", 0, " & MctN(b("WIDTH")) & ", " & MctN(b("WHEEL_SPACE")) & ", " & MctYN(b("OPT_AUTO_LANE")) & ", " & MctN(b("ALLOW_WIDTH"))
            a = r("LANE_ITEMS"): s = ""
            For j = LBound(a) To UBound(a)
                Set x = a(j)
                s = s & IIf(s = "", "      ", ",     ") & MctN(x("ELEM")) & ", " & MctN(x("ECC")) & ", " & MctN(x("FACT")) & ", " & MctYN(x("SPAN_START")) & ", " & MctN(x("ECCEN_VERT_LOAD")) & ", " & MctN(x("CENT_F"))
                If (j - LBound(a)) Mod 2 = 1 Then MctLine s: s = ""
            Next j
            If s <> "" Then MctLine s
        Next k
    End If
    If mctTabs.Exists("MVHL") Then
        MctLine "*VEHICLE    ; Vehicles"
        Set td = mctTabs("MVHL")
        For Each k In td.Keys
            Set r = td(k): Set b = r("VEH_EUROCODE")
            If CLng(r("MVLD_CODE")) <> 11 Or CLng(b("SUB_TYPE")) <> 23 Then why = "vehicle " & k & " form": Exit Function
            MctLine "   NAME=" & r("VEHICLE_LOAD_NAME") & ", 1, 5, " & r("VEHICLE_TYPE_NAME") & ", " & MctN(b("W1")) & ", " & MctN(b("DD1")) & ", " & MctN(b("D1")) & ", " & _
                    MctN(b("W2")) & ", " & MctN(b("DD2")) & ", " & MctN(b("D2")) & ", " & MctN(b("V_LOAD_FACTOR")) & ", " & MctYN(b("LONGI_DIST")) & ", 0, " & MctYN(b("ECCEN_VERT_LOAD")) & ", 0"
        Next k
    End If
    If mctTabs.Exists("MVLDeu") Then
        MctLine "*MVLDCASE(EURO)   ; Moving Load Cases"
        Set td = mctTabs("MVLDeu")
        For Each k In td.Keys
            Set r = td(k)
            MctLine "   NAME=" & r("LCNAME") & ", " & MctYN(r("OPT_AUTO_OPTIMIZE")) & ", " & MctN(r("TYPE_LOADMODEL")) & ", " & r("DESC") & ", " & MctN(r("OPT_COMB")) & ", " & _
                    MctN(r("SCALE_FACTOR1")) & ", " & MctN(r("SCALE_FACTOR2")) & ", " & MctN(r("SCALE_FACTOR3")) & ", " & MctYN(r("OPT_PSI_FACTOR")) & ", " & _
                    MctN(r("MULTI_FACTOR1")) & ", " & MctN(r("MULTI_FACTOR2")) & ", " & MctN(r("MULTI_FACTOR3")) & ", 0"
            a = r("SUB_LOAD_LIST")
            For j = LBound(a) To UBound(a)
                Set x = a(j): dd = x("SLN_LIST")
                s = "        " & x("NAME") & ", " & MctN(x("SCALE_FACTOR")) & ", " & MctN(x("MIN_LOAD_LANE_TYPE")) & ", " & MctN(x("MAX_LOAD_LANE_TYPE"))
                For q = LBound(dd) To UBound(dd): s = s & ", " & dd(q): Next q
                MctLine s
            Next j
        Next k
    End If
    If mctTabs.Exists("DYFG") Then
        Set r = MctRec("DYFG", "1")
        MctLine "*MV-DYFG    ; Moving Load Railway Dynamic Factor"
        MctLine "   " & MctN(r("INPUT_TYPE")) & ", " & MctN(r("LENGTH")) & ", " & MctN(r("MAINTAIN_TYPE")) & ", " & MctYN(r("OPT_REDUCE_EFF")) & ", " & MctN(r("HEIGHT_COVER")) & ", " & MctN(r("DYN_FACTOR"))
    End If
    MctLine "*STAGE    ; Define Construction Stage"
    For Each iv In stgIx
        p = payloads(iv): Set td = Nothing
        Set d = ParseJson(CStr(p(1)))
        If d Is Nothing Then why = "payload " & iv & " (STAG) does not parse": Exit Function
        If Not d.Exists("Assign") Then why = "payload " & iv & " (STAG) has no Assign": Exit Function
        Set td = d("Assign")
        For Each k In td.Keys
            Set r = td(k)
            MctLine "  NAME=" & r("NAME") & ", 0, YES, NO, NO, 5"
            If MctHas(r, "ACT_ELEM") Then MctRows "AELEM", MctList(r, "ACT_ELEM", "GRUP_NAME", "AGE", "0"), 10
            If MctHas(r, "ACT_BNGR") Then MctRows "ABNDR", MctList(r, "ACT_BNGR", "BNGR_NAME", "POS", "ORIGINAL"), 10
            If MctHas(r, "DACT_BNGR") Then
                Set c = New Collection: a = r("DACT_BNGR")
                For j = LBound(a) To UBound(a)
                    If IsObject(a(j)) Then Set x = a(j): c.Add CStr(x("BNGR_NAME")) Else c.Add CStr(a(j))
                Next j
                MctRows "DBNDR", c, 5
            End If
            If MctHas(r, "ACT_LOAD") Then MctRows "ALOAD", MctList(r, "ACT_LOAD", "LOAD_NAME", "DAY", "FIRST"), 10
            If MctHas(r, "DACT_LOAD") Then MctRows "DLOAD", MctList(r, "DACT_LOAD", "LOAD_NAME", "DAY", "FIRST"), 10
        Next k
    Next iv
    MctLine "*ENDDATA"
    ReDim Preserve mctBuf(0 To mctCnt - 1)
    RtiMct = Join(mctBuf, vbCrLf) & vbCrLf
    Erase mctBuf: Set mctTabs = Nothing
End Function

Private Function ModelIsEmpty() As Boolean
    Dim t As Variant, resp As String
    For Each t In Array("NODE", "ELEM", "SECT", "MATL", "STLD")
        If Not Api("GET", "db/" & t, "", resp) Then Exit Function
        If TableHasRecords(resp, CStr(t)) Then Exit Function
    Next t
    ModelIsEmpty = True
End Function

' do not wipe a superstructure model by mistake
Private Function ModelOk(ByRef msg As String) As Boolean
    Dim p As String, txt As String
    ModelOk = True
    If Not Api("GET", "db/PJCF", "", p) Then Exit Function
    If InStr(p, "midas-ustyapi-build") = 0 Then Exit Function
    txt = "The model open in Civil NX is a superstructure (MIDAS_USTYAPI) model."
    If askUser Then
        If UiMsg(txt & vbCrLf & vbCrLf & "WIPE it anyway?", vbYesNo + vbExclamation + vbDefaultButton2, MSG_TITLE) = vbYes Then Exit Function
    End If
    msg = "STOPPED: " & txt & " Nothing was changed. Open the right .mcb, or use an empty file."
    ModelOk = False
End Function

Private Function AxisBearingText() As String
    Dim i As Long, mn As Double, mx As Double
    If nSp < 2 Then AxisBearingText = "-": Exit Function
    mn = ePier(1): mx = ePier(1)
    For i = 2 To nSp - 1
        If ePier(i) < mn Then mn = ePier(i)
        If ePier(i) > mx Then mx = ePier(i)
    Next i
    AxisBearingText = Format(mn, "0.000") & IIf(mx - mn > 0.0005, " - " & Format(mx, "0.000"), "") & " m (calculated)"
End Function

' Summary part for the P-Delta control (seismic model only; IIf evaluates both branches).
Private Function PdelText() As String
    If Not seisMode Then Exit Function
    PdelText = ", P-Delta (DC, DW x " & JN(facRows("TKDY")(0)) & ", " & MASS_CASE & " x " & JN(facRows("TKDY")(1)) & IIf(EvOn(), ", EV x " & JN(evFac(C_TKDY)), "") & ", " & PDEL_ITER & " iterations)"
End Function

Private Function Summary() As String
    Dim s As String, i As Long, f As Long, tot As Double
    For i = 1 To nSp
        tot = tot + spL(i)
        If fixLeft(i) Then f = f + 1
    Next i
    s = SCRIPT_ID & " " & SCRIPT_VERSION & vbCrLf & bridgeName & ": " & nSp & " spans, length " & Format(tot, "0.00") & " m, " & nSp - 1 & " piers" & vbCrLf & _
        dkLog & "Slab " & Format(tc, "0.000") & " m, sarkiklik " & sark & " m; concrete " & clsG & " / " & clsS & " / " & clsO & IIf(rtiMode, " (MIDAS EN04 database, Ecm)", " (AASHTO Ec " & Format(eG, "0") & " / " & Format(eS, "0") & " / " & Format(eO, "0") & " MPa)") & vbCrLf & _
        "Bearings: kv " & Format(kEB, "0") & ", free ky " & Format(kyB, "0.0") & ", kh " & Format(kFix, "0") & ", link " & linkLen & " m; " & f & " spans fixed left, " & nSp - f & " right" & vbCrLf & _
        "Cap " & IIf(capRect, "rectangle " & capS(1) & " x " & capS(4), "inverted T H " & capS(1)) & ", length " & capL & " m, centroid " & Format(capYc, "0.000") & " m below its top, pier top at the cap bottom; " & nPS & " pier section(s)" & PierColText() & vbCrLf & _
        "Axis to bearing " & AxisBearingText() & IIf(capRect, "", ", seat on the " & IIf(seatOnLedge(1), "ledges", "web")) & vbCrLf & _
        "Model: " & nCnt & " nodes, " & eCnt & " elements, " & nLink & " bearings, element " & meshDx & " m" & vbCrLf & _
        IIf(nAxXY > 0, "Plan: " & nAxXY & " axis points from G_AKS_XY (DXF), largest offset from the A1-A2 chord " & Format(maxOff, "0.00") & " m", "Plan: straight") & vbCrLf & SkewText() & "; node local axes on " & nodeAng.Count & " cap / pier / bearing / support nodes" & vbCrLf & _
        IIf(seisMode, "SEISMIC MODEL: " & CaseList().Count & " cases, " & combNo & " combinations; train " & Format(qvk, "0") & " kN/m static on one track at most, reduced stiffness in EVERY case", "Loads: " & CaseList().Count & " cases, " & combNo & " combinations, " & nFW & " braking windows; rail level " & Format(railH, "0.00") & " m; alpha " & alphaLM & ", Wg " & wG & ", Wv " & wV & ", TU " & tuPos & "/" & tuNeg) & vbCrLf & _
        IIf(seisMode, "EQ " & eqLevel & IIf(eqLevel = "DD1", " (torsion x " & JN(EQ_TORS_DD1) & " caps / piers, deck Asy Asz x " & JN(EQ_SHEAR_DD1) & ")", "") & ", Ritz " & RITZ_X & "/" & RITZ_Y & "/" & RITZ_Z & PdelText(), IIf(hasCF, "Centrifugal: " & nCfSpans & " spans on a curve, up to " & Format(cfMax, "0.0") & " kN/m", "Centrifugal: none") & "; static model: no eigenvalue, spectra or seismic stiffness")
    If warnText <> "" Then s = "WARNINGS:" & vbCrLf & warnText & vbCrLf & s
    If rtiMode Then s = s & vbCrLf & "RTI: " & nTrk & " rail line(s), " & rN(1) & " rail nodes per line, " & nWin & " train windows + " & IIf(rtiCB, CbText(), "") & IIf(rtiNL, nLL & " nonlinear live load stages + ", "") & "TU+, TU-, END; " & bgUsed.Count & " spring groups, " & lgUsed.Count & " load groups; embankment " & RTI_EMB & " m" & vbCrLf & "Track law: " & _
        IIf(slabTrk, "slab track on the deck (UIC 774-3 1.2.2: " & JN(TRK_SLAB_U0 * 1000) & " mm, " & JN(TRK_SLAB_Q_UNL) & " / " & JN(TRK_SLAB_Q_LOAD) & " kN/m), ballast on the embankment (", "ballast (") & _
        JN(TRK_U0 * 1000) & " mm, " & JN(TRK_Q_UNL) & " / " & JN(TRK_Q_LOAD) & " kN/m)"
    s = s & CrText() & FndSummary() & KaSummary()
    Summary = s
End Function

' ============================================================================
'  STEP B: LOADS, SPECTRA, COMBINATIONS (owner 2026-11-06)
' ============================================================================
Private Sub ReadLoadData(wb As Workbook)
    Dim y As Worksheet, k As Long
    Set y = wb.Worksheets("2_YUKLER")
    wG = Num(BelowHeader(y, "Wg").Value, "2_YUKLER Wg (wind on structure)")
    wV = Num(BelowHeader(y, "Wv").Value, "2_YUKLER Wv (wind on train)")
    alphaLM = Num(BelowHeader(y, ChrW(945)).Value, "2_YUKLER alpha")
    qsk = Num(LabelValue(y, 7, "Qsk", 16), "2_YUKLER Qsk x alpha (nosing)")
    tuPos = Num(NmRange(wb, "G_SICAKLIK_MAKS").Cells(1).Value, "G_SICAKLIK_MAKS")
    tuNeg = Num(NmRange(wb, "G_SICAKLIK_MIN").Cells(1).Value, "G_SICAKLIK_MIN")
    vDes = Num(NmRange(wb, "G_TASARIM_HIZI").Cells(1).Value, "G_TASARIM_HIZI")
    qvk = Num(NmRange(wb, "G_HAT_DUSEY_YUKU").Cells(1).Value, "G_HAT_DUSEY_YUKU")
    ' rail level above the slab top: no input cell (owner 2026-11-06), ballast + protection concrete + sleeper and rail
    railH = Num(NmRange(wb, "G_BALAST_YUKSEKLIGI").Cells(1).Value, "G_BALAST_YUKSEKLIGI") + _
            Num(NmRange(wb, "G_KORUMA_BETONU_YUKSEKLIGI").Cells(1).Value, "G_KORUMA_BETONU_YUKSEKLIGI") + RAIL_OVER_BALLAST
    If NumOr0(NmRange(wb, "G_KOPRU_ONEM_SINIFI").Cells(1).Value) <> 1 Then warnText = warnText & "- KOS is not 1: EQ cases use " & eqLevel & " as picked." & vbCrLf
    ReadCombTables wb.Worksheets("1_GIRIS")
    If seisMode Then ReadSpectra wb.Worksheets("SPECTRUM")
    ' track type gates the RTI track law (owner 2026-11-06 / 2026-12-18): slab track on the deck, ballast on the embankment
    slabTrk = False
    If rtiMode Then slabTrk = (InStr(UCase$(CStr(NmRange(wb, "G_HAT_TIPI").Cells(1).Value)), "SLAB") > 0)
    phiByElem = False
    For k = 2 To nDk
        If tPhi(k) <> tPhi(1) Then phiByElem = True
    Next k
End Sub

' every curve of the SPECTRUM sheet: name above 'T', period column, Sae(T) column
Private Sub ReadSpectra(ws As Worksheet)
    Dim c As Range, hr As Long, col As Long, r As Long, s As String, prev As Double, t As Double, nP As Long
    Set c = ws.UsedRange.Find(What:="Sae(T)", LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=True)
    If c Is Nothing Then Err.Raise vbObjectError + 50, , "SPECTRUM: header Sae(T) not found."
    hr = c.Row
    Set specNames = New Collection: Set specJson = New Collection
    For col = 1 To ws.UsedRange.Columns.Count + ws.UsedRange.Column
        If Trim$(CStr(ws.Cells(hr, col).Value)) = "T" And Trim$(CStr(ws.Cells(hr, col + 1).Value)) = "Sae(T)" Then
            s = "": prev = -1: nP = 0
            r = hr + 1
            Do While Not IsEmpty(ws.Cells(r, col).Value)
                t = Num(ws.Cells(r, col).Value, "SPECTRUM period")
                If t > prev Then
                    s = s & IIf(s = "", "", ",") & "{""PERIOD"":" & JN(t) & ",""VALUE"":" & JN(Num(ws.Cells(r, col + 1).Value, "SPECTRUM value")) & "}"
                    prev = t: nP = nP + 1
                End If
                r = r + 1
            Loop
            If nP < 5 Then Err.Raise vbObjectError + 51, , "SPECTRUM: curve at column " & col & " has " & nP & " points."
            specNames.Add Trim$(CStr(ws.Cells(hr - 1, col).Value))
            specJson.Add s
        End If
    Next col
    For r = 1 To specNames.Count
        If specNames(r) = eqLevel Then Exit Sub
    Next r
    Err.Raise vbObjectError + 52, , "SPECTRUM: curve " & eqLevel & " not found."
End Sub

Private Sub ReadCombTables(ws As Worksheet)
    Dim hc As Range, hr As Long, c As Long, t As String, cDC As Long, cLL As Long, cWA As Long, cWS As Long, cWL As Long, cTU As Long, cEQ As Long
    Dim r As Long, lab As String, g As Range, v As String
    Set hc = FindLabel(ws, 3, "Y" & ChrW(252) & "k Komb")
    hr = hc.Row
    For c = 4 To 40
        t = Trim$(CStr(ws.Cells(hr, c).Value))
        If Left$(t, 2) = "DC" And cDC = 0 Then cDC = c
        If Left$(t, 2) = "LL" And cLL = 0 Then cLL = c
        If Left$(t, 2) = "WA" And cWA = 0 Then cWA = c
        If t = "WS" Then cWS = c
        If t = "WL" Then cWL = c
        If t = "TU" Then cTU = c
        If t = "EQ" Then cEQ = c
    Next c
    If cDC * cLL * cWA * cWS * cWL * cTU * cEQ = 0 Then Err.Raise vbObjectError + 8, , "Tablo 14 header columns (DC, LL, WA, WS, WL, TU, EQ) not all found."
    Set facRows = CreateObject("Scripting.Dictionary")
    facRows.CompareMode = vbBinaryCompare
    For r = hr + 1 To hr + 20
        lab = Replace(Trim$(CStr(ws.Cells(r, 3).Value)), " ", "")
        If lab <> "" Then facRows(lab) = Array(Fac(ws.Cells(r, cDC).Value), Fac(ws.Cells(r, cLL).Value), Fac(ws.Cells(r, cWA).Value), _
                                             Fac(ws.Cells(r, cWS).Value), Fac(ws.Cells(r, cWL).Value), Fac(ws.Cells(r, cTU).Value))
        If lab = "TKDY" Then
            v = Trim$(CStr(ws.Cells(r, cEQ).Value))
            If InStr(v, "/") = 0 Then Err.Raise vbObjectError + 53, , "Tablo 14 TKDY row: EQ must read like 1.00 / 0.30."
            eqMain = Val(Replace(Left$(v, InStr(v, "/") - 1), ",", "."))
            eqOther = Val(Replace(Mid$(v, InStr(v, "/") + 1), ",", "."))
        End If
    Next r
    If Not facRows.Exists("TKDY") Then Err.Raise vbObjectError + 10, , "Tablo 14 row 'TKDY' not found."
    Set g = FindLabel(ws, 7, "DC", hr)
    dcMax = Num(ws.Cells(g.Row, 14).Value, "Tablo 15 DC max"): dcMin = Num(ws.Cells(g.Row, 17).Value, "Tablo 15 DC min")
    dcMax4 = Num(ws.Cells(g.Row + 1, 14).Value, "Tablo 15 DC max STR-4")
    Set g = FindLabel(ws, 7, "DW", hr)
    dwMax = Num(ws.Cells(g.Row, 14).Value, "Tablo 15 DW max"): dwMin = Num(ws.Cells(g.Row, 17).Value, "Tablo 15 DW min")
End Sub

Private Function Fac(ByVal v As Variant) As Double
    Dim t As String
    If IsNumeric(v) And Not IsEmpty(v) Then Fac = CDbl(v): Exit Function
    t = LCase$(Trim$(CStr(v)))
    If t = "" Or Left$(t, 2) = "--" Or t = "-" Then Fac = -1: Exit Function
    If t = "gp" Or t = ChrW(947) & "p" Then Fac = -2: Exit Function
    If InStr(t, "/") > 0 Then t = Trim$(Left$(t, InStr(t, "/") - 1))
    Fac = Val(Replace(t, ",", "."))
End Function

Private Function BelowHeader(ws As Worksheet, ByVal header As String) As Range
    ' first cell equal to header whose cell below holds a number
    Dim c As Range, first As String
    Set c = ws.UsedRange.Find(What:=header, LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=True)
    If Not c Is Nothing Then
        first = c.Address
        Do
            If Not IsError(c.Offset(1, 0).Value) Then
                If IsNumeric(c.Offset(1, 0).Value) And Not IsEmpty(c.Offset(1, 0).Value) Then Set BelowHeader = c.Offset(1, 0): Exit Function
            End If
            Set c = ws.UsedRange.FindNext(c)
            If c Is Nothing Then Exit Do
        Loop While c.Address <> first
    End If
    Err.Raise vbObjectError + 54, , ws.Name & ": no number below the header '" & header & "'."
End Function

' axis name left of span i (the name of its IVME case)
Private Function AxisName(ByVal i As Long) As String
    AxisName = IIf(i = 1, "A1", "P" & (i - 1))
End Function

' centrifugal force per track and metre: same formula as 2_YUKLER Tablo 17 (L180, U180), r = span radius, Lf = span
Private Function CentForce(ByVal r As Double, ByVal Lf As Double) As Double
    Dim v As Double, f As Double, a As Double, b As Double, v2 As Double
    v = IIf(vDes > 300, 300, vDes)
    If vDes <= 120 Or Lf <= 2.88 Then
        f = 1
    Else
        f = 1 - (v - 120) * (814 / v + 1.75) * (1 - Sqr(2.88 / Lf)) / 1000
        If f < 0.35 Then f = 0.35
    End If
    v2 = IIf(vDes < 120, vDes, 120)
    a = vDes ^ 2 / (127 * r) * f
    b = v2 ^ 2 / (127 * r)
    CentForce = IIf(a > b, a, b) * alphaLM * qvk
End Function

Private Sub BuildLoads()
    If rtiMode Then
        hasCF = False: nCfSpans = 0: cfMax = 0: nFW = 0: combNo = 0
        BuildRail
        Exit Sub
    End If
    xNo = 0: reCnt = 0
    Dim i As Long, e As Long, d As Long, n As Double, w As Double, qcf As Double, k As Long, m As Long
    Dim pos As Double, ctr As Double, nW As Long, a As Long, b As Long, lenM As Double
    Set loadItems = CreateObject("Scripting.Dictionary")
    Set loadIds = CreateObject("Scripting.Dictionary")
    hasCF = False: nCfSpans = 0: cfMax = 0
    For i = 1 To nSp
        d = spType(i): n = tNG(d): w = tW(d)
        qcf = 0
        If spR(i) <> 0 And Not seisMode Then
            qcf = CentForce(Abs(spR(i)), tLc(d)) * NTracks(d) * Sgn(spR(i))   ' R > 0 = right turn, outward = +LY
            hasCF = True: nCfSpans = nCfSpans + 1
            If Abs(qcf) > cfMax Then cfMax = Abs(qcf)
        End If
        For e = dkA(i) To dkB(i)
            AddLoad e, "DW_1", "GZ", -1, "LY", 0, -tQ(d, Q_BAL) * n
            AddLoad e, "DW_1", "GZ", 1, "LY", w / 2 - tKL(d) / 2, -tQ(d, Q_KERB) * n / 2
            AddLoad e, "DW_1", "GZ", 1, "LY", -(w / 2 - tKR(d) / 2), -tQ(d, Q_KERB) * n / 2
            AddLoad e, "DW_1", "GZ", 1, "LY", w / 2, -(tQ(d, Q_RAIL) + tQ(d, Q_PANEL)) * n / 2
            AddLoad e, "DW_1", "GZ", 1, "LY", -w / 2, -(tQ(d, Q_RAIL) + tQ(d, Q_PANEL)) * n / 2
            AddLoad e, "DW_2", "GZ", -1, "LY", 0, -(tQ(d, Q_PROT) + tQ(d, Q_TRK)) * n
            If seisMode Then
                AddLoad e, MASS_CASE, "GZ", -1, "LY", 0, -qvk * IIf(NTracks(d) > MASS_TRACKS, MASS_TRACKS, NTracks(d))
            Else
                AddLoad e, "WS-Y", "LY", -1, "LY", 0, wG
                AddLoad e, "WL", "LY", 1, "LZ", railH + WL_HEIGHT, wV
            End If
            If qcf <> 0 Then AddLoad e, "CF", "LY", 1, "LZ", railH + CF_HEIGHT, qcf
        Next e
        If seisMode Then GoTo NextSpan
        ' traction: the bearing-to-bearing elements, at most TRAC_L centred on the span
        m = mnB(i) - mnA(i) + 1
        ctr = m * dxS(i) / 2: nW = 0
        For k = 1 To m
            pos = (k - 0.5) * dxS(i)
            If Abs(pos - ctr) + dxS(i) / 2 <= TRAC_L / 2 + 0.05 Then
                AddLoad mnA(i) + k - 1, "IVME " & AxisName(i), "LX", 1, "LZ", railH, TRAC_Q * alphaLM
                nW = nW + 1
            End If
        Next k
        If nW = 0 Then Err.Raise vbObjectError + 55, , "Span " & i & ": element longer than the " & TRAC_L & " m traction length."
        ' nosing: spread over the middle element(s) of the span
        If m Mod 2 = 0 Then
            a = mnA(i) + m / 2 - 1: b = a + 1
        Else
            a = mnA(i) + (m - 1) / 2: b = a
        End If
        lenM = (b - a + 1) * dxS(i)
        For e = a To b
            AddLoad e, "MOVE", "LY", 1, "LZ", railH, qsk / lenM
        Next e
NextSpan:
    Next i
    If seisMode Then nFW = 0: Exit Sub
    BrakeWindows
    For k = 1 To nFW
        For i = fwA(k) To fwB(k)
            For e = dkA(i) To dkB(i)
                AddLoad e, "FREN " & k, "LX", 1, "LZ", railH, BRAKE_Q * alphaLM
            Next e
        Next i
    Next k
End Sub

' braking windows, number from the bridge length: whole spans up to BRAKE_L, each window overlaps the one before
' by two spans, so every pier has both its spans and a neighbouring span loaded in one window: the most critical
' placement for each pier with few cases (owner 2026-11-06). One span of overlap left the window-edge piers 2-4 %
' low in the 33-span run, because the free bearings also drag on the next pier.
Private Sub BrakeWindows()
    Dim a As Long, b As Long, s As Double
    nFW = 0
    ReDim fwA(1 To nSp): ReDim fwB(1 To nSp)
    a = 1
    Do
        s = spL(a): b = a
        Do While b < nSp
            If s + spL(b + 1) > BRAKE_L Then Exit Do
            b = b + 1: s = s + spL(b)
        Loop
        If b = a And b < nSp Then
            warnText = warnText & "- Spans " & a & " and " & a + 1 & " together exceed " & BRAKE_L & " m: braking windows hold one span, the pier between them is not fully covered." & vbCrLf
            b = a + 1
        End If
        nFW = nFW + 1: fwA(nFW) = a: fwB(nFW) = b
        If b >= nSp Then Exit Do
        a = IIf(b - 1 > a, b - 1, b)
    Loop
End Sub

Private Function NTracks(ByVal d As Long) As Long
    NTracks = IIf(tH2(d) > 0, 2, 1)
End Function

Private Sub AddLoad(ByVal el As Long, ByVal lc As String, ByVal dirn As String, ByVal eccType As Long, ByVal eccDir As String, ByVal ecc As Double, ByVal q As Double)
    Dim id As Long, s As String
    id = loadIds(el) + 1: loadIds(el) = id
    s = "{""ID"":" & id & ",""LCNAME"":" & QS(lc) & ",""GROUP_NAME"":"""",""CMD"":""BEAM"",""TYPE"":""UNILOAD"",""DIRECTION"":" & QS(dirn) & _
        ",""USE_PROJECTION"":false,""USE_ECCEN"":" & IIf(eccType >= 0, "true", "false")
    If eccType >= 0 Then s = s & ",""ECCEN_TYPE"":" & eccType & ",""ECCEN_DIR"":" & QS(eccDir) & ",""I_END"":" & JN(ecc) & ",""J_END"":" & JN(ecc) & ",""USE_J_END"":false"
    s = s & ",""D"":[0,1,0,0],""P"":[" & JN(q) & "," & JN(q) & ",0,0],""USE_ADDITIONAL"":false,""ADDITIONAL_I_END"":0,""ADDITIONAL_J_END"":0,""USE_ADDITIONAL_J_END"":false}"
    If loadItems.Exists(el) Then loadItems(el) = loadItems(el) & "," & s Else loadItems(el) = s
End Sub

Private Function CaseList() As Collection
    Dim c As New Collection, i As Long, a As Variant, v As Variant
    If rtiMode Then
        c.Add "FREN|D|Braking on track 1"
        c.Add "IVME|D|Traction"
        c.Add "TU+|T|Temperature Effect (+)"
        c.Add "TU-|T|Temperature Effect (-)"
        If rtiNL Then c.Add "LLS|D|LM71 static: nonlinear live load stages"
        If rtiCB Then
            c.Add "LLS|D|LM71 static: combined stages"
            c.Add "XLS|D|Start forces of the loaded track springs after the temperature"
        End If
        Set CaseList = c
        Exit Function
    End If
    If seisMode Then
        c.Add "DC|D|Self Weight"
        c.Add "DW_1|DC|Ballast, kerb, railing, panel, cross beams"
        c.Add "DW_2|DW|Protection concrete, rails"
        c.Add MASS_CASE & "|L|Uniform train load: seismic mass and TKDY combinations"
        If EhOn() Then
            c.Add "EHA|EH|Static earth pressure on the abutment walls"
            c.Add "EH-EQX|E|Dynamic earth pressure along the bridge (stem, back wall)"
            If kaEqY = 1 Then
                c.Add "EH-EQY+|E|Dynamic earth pressure toward +Y (one wing wall)"
                c.Add "EH-EQY-|E|Dynamic earth pressure toward -Y (the other wing wall)"
            End If
        End If
        If EvOn() Then c.Add "EV|EV|" & IIf(kaOn, "Fill on the pile footings and abutments", "Fill on the pile footings (Temel Kazik grubu)")
        Set CaseList = c
        Exit Function
    End If
    a = Array("DC|D|Self Weight", "DW_1|DC|Ballast, kerb, railing, panel, cross beams", "DW_2|DW|Protection concrete, rails", "FR|FR|Friction Force", _
        "WS-X|W|Horizontal Wind Load (Long.)", "WS-Y|W|Horizontal Wind Load (Trans.)", "WS-Z|W|Vertical Wind Load", "WL|WL|Wind Load on Live Load", _
        "TU+|T|Temperature Effect (+)", "TU-|T|Temperature Effect (-)", "PL|L|Pedestrian Live Load", "MOVE|L|Nosing")
    For Each v In a: c.Add v: Next v
    For i = 1 To nFW
        c.Add "FREN " & i & "|BRK|Train Braking - spans " & fwA(i) & " to " & fwB(i)
    Next i
    If hasCF Then c.Add "CF|CF|Centrifugal Force"
    For i = 1 To nSp
        c.Add "IVME " & AxisName(i) & "|BRK|Train Acceleration - " & AxisName(i)
    Next i
    If EvOn() Then c.Add "EV|EV|Fill on the pile footings (Temel Kazik grubu)"
    Set CaseList = c
End Function

Private Function StldJson() As String
    Dim c As Collection, i As Long, p As Variant, s As String
    Set c = CaseList()
    For i = 1 To c.Count
        p = Split(c(i), "|")
        s = s & IIf(i = 1, "", ",") & QS(CStr(i)) & ":{""NO"":" & i & ",""NAME"":" & QS(CStr(p(0))) & ",""TYPE"":" & QS(CStr(p(1))) & ",""DESC"":" & QS(CStr(p(2))) & "}"
    Next i
    StldJson = s
End Function

Private Function SortedLongKeys(d As Object) As Variant
    Dim a() As Long, i As Long, j As Long, t As Long, k As Variant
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

Private Sub AddLoadPayloads()
    Dim s As String, i As Long, e As Long, k As Variant, cnt As Long, d As Long
    If rtiMode Then
        AddRtiPayloads
        Exit Sub
    End If
    Add "db/STLD", "{""Assign"":{" & StldJson() & "}}"
    Add "db/BODF", "{""Assign"":{""1"":{""LCNAME"":""DC"",""GROUP_NAME"":"""",""FV"":[0,0,-1]}}}"
    s = "": cnt = 0
    For Each k In SortedLongKeys(loadItems)
        s = s & IIf(s = "", "", ",") & QS(CStr(k)) & ":{""ITEMS"":[" & loadItems(CLng(k)) & "]}"
        cnt = cnt + 1
        If cnt = BMLD_CHUNK Then Add "db/BMLD", "{""Assign"":{" & s & "}}": s = "": cnt = 0
    Next k
    If s <> "" Then Add "db/BMLD", "{""Assign"":{" & s & "}}"
    ' cross beams: their weight at the deck node of each bearing line
    s = ""
    For i = 1 To nBrg
        d = spType(brgSpan(i))
        s = s & IIf(s = "", "", ",") & QS(CStr(brgNode(i))) & ":{""ITEMS"":[{""ID"":1,""LCNAME"":""DW_1"",""GROUP_NAME"":"""",""FZ"":" & JN(-tQ(d, Q_ENL) * tNG(d)) & "}]}"
    Next i
    Add "db/CNLD", "{""Assign"":{" & s & "}}"
    If kaOn Then KaCnldPayloads
    If EvOn() Then FndPresPayloads
    If seisMode Then
        AddSeismicPayloads
        Exit Sub
    End If
    ' temperature: deck only (owner 2026-11-06)
    s = ""
    For i = 1 To nSp
        For e = dkA(i) To dkB(i)
            s = s & IIf(s = "", "", ",") & QS(CStr(e)) & ":{""ITEMS"":[{""ID"":1,""LCNAME"":""TU+"",""GROUP_NAME"":"""",""TEMP"":" & JN(tuPos) & "},{""ID"":2,""LCNAME"":""TU-"",""GROUP_NAME"":"""",""TEMP"":" & JN(tuNeg) & "}]}"
        Next e
    Next i
    Add "db/ETMP", "{""Assign"":{" & s & "}}"
    AddMoving
    AddCombs
End Sub

' LM71 lanes, vehicle, moving-load case and dynamic factor
Private Sub AddMoving()
    Dim s As String, i As Long, e As Long
    Add "db/MVCD", "{""Assign"":{""1"":{""CODE"":""EUROCODE""}}}"
    s = LaneJson("LANE1", 1)
    If AnyTwoTracks() Then s = s & "," & LaneJson("LANE2", 2)
    Add "db/LLAN", "{""Assign"":{" & s & "}}"
    Add "db/MVHL", "{""Assign"":{""1"":{""MVLD_CODE"":11,""VEHICLE_LOAD_NAME"":""Load Model 71"",""VEHICLE_LOAD_NUM"":1,""VEHICLE_TYPE_NAME"":""Load Model 71"",""VEH_EUROCODE"":{""SUB_TYPE"":23,""W1"":80,""DD1"":0,""D1"":0.8,""W2"":80,""DD2"":0,""D2"":0.8,""V_LOAD_FACTOR"":" & JN(alphaLM) & ",""LONGI_DIST"":false,""ECCEN_VERT_LOAD"":false}}}}"
    Add "db/MVLDeu", "{""Assign"":{""1"":{""LCNAME"":""LM71"",""OPT_AUTO_OPTIMIZE"":false,""TYPE_LOADMODEL"":5,""DESC"":"""",""OPT_COMB"":1,""SCALE_FACTOR1"":0.8,""SCALE_FACTOR2"":0.7,""SCALE_FACTOR3"":0.6," & _
        """OPT_PSI_FACTOR"":true,""MULTI_FACTOR1"":1,""MULTI_FACTOR2"":1,""MULTI_FACTOR3"":0.75,""SUB_LOAD_LIST"":[{""TYPE"":2,""NAME"":""Load Model 71"",""SCALE_FACTOR"":1," & _
        """MIN_LOAD_LANE_TYPE"":0,""MAX_LOAD_LANE_TYPE"":" & IIf(AnyTwoTracks(), 2, 1) & ",""SLN_LIST"":[""LANE1""" & IIf(AnyTwoTracks(), ",""LANE2""", "") & "]}]}}}"
    If phiByElem Then
        s = ""
        For i = 1 To nSp
            For e = dkA(i) To dkB(i)
                s = s & IIf(s = "", "", ",") & QS(CStr(e)) & ":{""INPUT_TYPE"":1,""DYN_FACTOR"":" & JN(tPhi(spType(i))) & "}"
            Next e
        Next i
        Add "db/DYNF", "{""Assign"":{" & s & "}}"
    Else
        Add "db/DYFG", "{""Assign"":{""1"":{""INPUT_TYPE"":0,""LENGTH"":" & JN(tLc(1)) & ",""MAINTAIN_TYPE"":1,""OPT_REDUCE_EFF"":false,""HEIGHT_COVER"":0,""DYN_FACTOR"":" & JN(tPhi(1)) & "}}}"
    End If
End Sub

' seismic model: stiffness factors with no boundary group, so they reach the eigenvalue analysis too
Private Sub AddSeismicPayloads()
    Dim s As String, i As Long
    ' TKDY effective stiffness: bending x EQ_STIFF (deck, cap, piers), EQ_STIFF_SLAB (connection slab)
    ' DD1 (owner 2026-11-16): torsion x EQ_TORS_DD1 on cap and piers, shear areas x EQ_SHEAR_DD1 on the deck
    Dim torSub As Double, shDk As Double
    torSub = IIf(eqLevel = "DD1", EQ_TORS_DD1, 1): shDk = IIf(eqLevel = "DD1", EQ_SHEAR_DD1, 1)
    For i = 1 To nDk
        s = s & SecfSeis(DeckSec(i), EQ_STIFF, 3, 1, shDk) & "," & SecfSeis(SlabSec(i), EQ_STIFF_SLAB, 1) & ","
    Next i
    s = s & SecfSeis(SEC_CAP, EQ_STIFF, 1, torSub)
    For i = 1 To nPS
        If Not crOn Then s = s & "," & SecfSeis(SEC_PIER0 + i - 1, EQ_STIFF, 1, torSub)   ' else db/ESSF per element
    Next i
    ' foundation gate (owner G2): piles Iyy = Izz x T_RIJITLIK_KAZIK at every earthquake level, footing plates uncracked
    If fndOn Or kaOn Then
        For i = 1 To nPileSec
            s = s & "," & SecfSeis(SEC_PILE0 + i, pkF(i), 1)
        Next i
    End If
    Add "db/SECF", "{""Assign"":{" & s & "}}"
    s = CrEssf(torSub, i)
    If crOn Then Add "db/ESSF", "{""Assign"":{" & s & "}}"
    If kaOn Then KaPssfPayloads
    Add "db/LTOM", "{""Assign"":{""1"":{""DIR"":""XYZ"",""bNODAL"":true,""bBEAM"":true,""bFLOOR"":true,""bPRES"":true,""GRAV"":" & JN(GRAV_STYP) & _
        ",""vLC"":[{""LCNAME"":""DW_1"",""FACTOR"":1},{""LCNAME"":""DW_2"",""FACTOR"":1},{""LCNAME"":" & QS(MASS_CASE) & ",""FACTOR"":" & JN(facRows("TKDY")(1)) & "}]}}}"
    If kaOn Then KaNmasPayloads
    ' P-Delta: geometric stiffness from the gravity part of the TKDY combinations (owner 2026-11-13)
    Add "db/PDEL", "{""Assign"":{""1"":{""ITER"":" & PDEL_ITER & ",""TOL"":" & JN(PDEL_TOL) & ",""PDEL_CASES"":[" & _
        "{""LCNAME"":""DC"",""FACTOR"":" & JN(facRows("TKDY")(0)) & "},{""LCNAME"":""DW_1"",""FACTOR"":" & JN(facRows("TKDY")(0)) & "}," & _
        "{""LCNAME"":""DW_2"",""FACTOR"":" & JN(facRows("TKDY")(0)) & "},{""LCNAME"":" & QS(MASS_CASE) & ",""FACTOR"":" & JN(facRows("TKDY")(1)) & "}" & EvPdel() & "]}}}"
    Add "db/EIGV", "{""Assign"":{""1"":{""TYPE"":""RITZ"",""bINCNL"":false,""iGNUM"":0,""vRITZ"":[{""KIND"":""GROUND"",""GROUND"":""ACCX"",""iNOG"":" & RITZ_X & "},{""KIND"":""GROUND"",""GROUND"":""ACCY"",""iNOG"":" & RITZ_Y & "},{""KIND"":""GROUND"",""GROUND"":""ACCZ"",""iNOG"":" & RITZ_Z & "}]}}}"
    s = ""
    For i = 1 To specNames.Count
        s = s & IIf(i = 1, "", ",") & QS(CStr(i)) & ":{""NAME"":" & QS(CStr(specNames(i))) & ",""iTYPE"":1,""iMETHOD"":0,""SCALE"":1,""GRAV"":" & JN(GRAV_STYP) & ",""DRATIO"":0.05,""DESC"":"""",""aFUNC"":[" & specJson(i) & "]}"
    Next i
    Add "db/SPFC", "{""Assign"":{" & s & "}}"
    Add "db/SPLC", "{""Assign"":{" & RsCase(1, "EQ-X-(+)", 0) & "," & RsCase(2, "EQ-Y-(+)", 90) & "," & RsCase(3, "EQ-X-(-)", 180) & "," & RsCase(4, "EQ-Y-(-)", 270) & "}}"
    AddSeisCombs
End Sub

Private Function AnyTwoTracks() As Boolean
    Dim d As Long
    For d = 1 To nDk
        If tH2(d) > 0 Then AnyTwoTracks = True: Exit Function
    Next d
End Function

Private Function SecfSeis(ByVal sec As Long, ByVal f As Double, ByVal part As Long, Optional ByVal fT As Double = 1, Optional ByVal fS As Double = 1) As String
    SecfSeis = QS(CStr(sec)) & ":{""ITEMS"":[{""ID"":1,""GROUP_NAME"":"""",""AREA_SF"":1,""ASY_SF"":" & JN(fS) & ",""ASZ_SF"":" & JN(fS) & ",""IXX_SF"":" & JN(fT) & ",""IYY_SF"":" & JN(f) & ",""IZZ_SF"":" & JN(f) & _
        ",""WGT_SF"":1,""W_SF"":1,""IPART"":" & part & ",""bDiffIJ"":false}]}"
End Function

Private Function RsCase(ByVal no As Long, ByVal nm As String, ByVal ang As Long) As String
    RsCase = QS(CStr(no)) & ":{""NAME"":" & QS(nm) & ",""DIR"":""XY"",""ANGLE"":" & ang & ",""SCALE"":1,""PMFT"":1,""bDAMP"":false,""INTERP"":""LOG"",""DESC"":"""",""COMTYPE"":""CQC"",""bADDSIGN"":true,""iSIGNTYPE"":0,""bMODE"":false,""aFUNCNAME"":[" & QS(eqLevel) & "]}"
End Function

' lane t on every deck element of the spans that have that track; ECC = minus the offset to the left
Private Function LaneJson(ByVal nm As String, ByVal t As Long) As String
    Dim i As Long, e As Long, s As String, d As Long, v As Double
    For i = 1 To nSp
        d = spType(i)
        If t = 1 Or tH2(d) > 0 Then
            If t = 1 Then
                v = tW(d) / 2 - tKL(d) - tH1(d) / 2
            Else
                v = tW(d) / 2 - tKL(d) - tH1(d) - tH2(d) / 2
            End If
            For e = dkA(i) To dkB(i)
                s = s & IIf(s = "", "", ",") & "{""ELEM"":" & e & ",""ECC"":" & JN(-v) & ",""FACT"":0,""SPAN_START"":false,""ECCEN_VERT_LOAD"":0,""CENT_F"":0.5}"
            Next e
        End If
    Next i
    LaneJson = QS(CStr(t)) & ":{""COMMON"":{""LL_NAME"":" & QS(nm) & ",""LOAD_DIST"":""LANE"",""GROUP_NAME"":"""",""SKEW_START"":0,""SKEW_END"":0,""MOVING"":""BOTH""," & _
        """WHEEL_SPACE"":1.5,""WIDTH"":2,""OPT_AUTO_LANE"":false,""ALLOW_WIDTH"":3},""LANE_ITEMS"":[" & s & "]}"
End Function

' ---- combinations: Tablo 14 / 15 of 1_GIRIS ----
Private Function It(ByVal an As String, ByVal lc As String, ByVal f As Double) As String
    If f < 0 Then Exit Function
    It = ";" & an & "|" & lc & "|" & JN(f)
End Function

Private Function Comb(ByVal nm As String, ByVal iType As Long, ByVal items As String) As String
    Dim p As Variant, i As Long, s As String, q2 As Variant
    If Left$(items, 1) = ";" Then items = Mid$(items, 2)
    p = Split(items, ";")
    For i = 0 To UBound(p)
        q2 = Split(p(i), "|")
        s = s & IIf(i = 0, "", ",") & "{""ANAL"":" & QS(CStr(q2(0))) & ",""LCNAME"":" & QS(CStr(q2(1))) & ",""FACTOR"":" & q2(2) & "}"
    Next i
    combNo = combNo + 1
    Comb = QS(CStr(combNo)) & ":{""NO"":" & combNo & ",""NAME"":" & QS(nm) & ",""ACTIVE"":""ACTIVE"",""bCB"":" & IIf(InStr(";" & items, ";CB|") > 0, "true", "false") & ",""iTYPE"":" & iType & ",""DESC"":"""",""vCOMB"":[" & s & "]}"
End Function

' mode 0 = service (table values), 1 = max, 2 = min
Private Function TableItems(ByVal lab As String, ByVal mode As Long, ByVal strNo As Long) As String
    Dim f As Variant, fDC As Double, fDW As Double, s As String
    If Not facRows.Exists(lab) Then Err.Raise vbObjectError + 10, , "Tablo 14 row '" & lab & "' not found."
    f = facRows(lab)
    fDC = f(0): fDW = f(0)
    If fDC = -2 Then
        If mode = 2 Then
            fDC = dcMin: fDW = dwMin
        Else
            fDC = IIf(strNo = 4, dcMax4, dcMax): fDW = dwMax
        End If
    End If
    s = It("ST", "DC", fDC) & It("ST", "DW_1", fDC) & It("ST", "DW_2", fDW) & It("ST", "FR", f(2)) & _
        It("ST", "WS-X", f(3)) & It("ST", "WS-Y", f(3)) & It("ST", "WS-Z", f(3)) & It("ST", "WL", f(4)) & It("CB", "TU", f(5)) & _
        It("ST", "PL", f(1)) & It("ST", "MOVE", f(1)) & It("MV", "LM71", f(1)) & It("CB", "IVME/FREN", f(1))
    If hasCF Then s = s & It("ST", "CF", f(1))
    TableItems = s
End Function

Private Function EqItems(ByVal dead As Double, ByVal ll As Double, ByVal mainC As String, ByVal otherC As String) As String
    EqItems = It("ST", "DC", dead) & It("ST", "DW_1", dead) & It("ST", "DW_2", dead) & It("ST", MASS_CASE, ll) & It("RS", mainC, eqMain) & It("RS", otherC, eqOther)
End Function

' TKDY: Tablo 14 dead and LL factors; H-TKDY: minimum dead load (Tablo 15 DC min), no live load, as ALTYAPI
Private Sub AddSeisCombs()
    Dim t As String, k As Long, f As Variant, pr As Variant, q As Variant, envD As String, envY As String
    combNo = 0
    ' the two directions of EQ-Y as one envelope (owner 2026-12-17, E9); it goes before the combinations that use it
    If EhOn() And kaEqY = 1 Then Add "db/LCOM-GEN", "{""Assign"":{" & Comb("EH-EQY", 1, It("ST", "EH-EQY+", 1) & It("ST", "EH-EQY-", 1)) & "}}"
    f = facRows("TKDY")
    pr = Array("X-1|EQ-X-(+)|EQ-Y-(+)", "Y-1|EQ-Y-(+)|EQ-X-(+)", "X-2|EQ-X-(+)|EQ-Y-(-)", "Y-2|EQ-Y-(-)|EQ-X-(+)", _
               "X-3|EQ-X-(-)|EQ-Y-(+)", "Y-3|EQ-Y-(+)|EQ-X-(-)", "X-4|EQ-X-(-)|EQ-Y-(-)", "Y-4|EQ-Y-(-)|EQ-X-(-)")
    For k = 0 To 7
        q = Split(pr(k), "|")
        t = t & IIf(k = 0, "", ",") & Comb("TKDY-EQ-" & q(0), 0, EqItems(f(0), f(1), CStr(q(1)), CStr(q(2))) & EvIt(C_TKDY))
        envD = envD & It("CB", "TKDY-EQ-" & q(0), 1)
        If Left$(q(0), 1) = "Y" Then envY = envY & It("CB", "TKDY-EQ-" & q(0), 1)
    Next k
    For k = 0 To 7
        q = Split(pr(k), "|")
        t = t & "," & Comb("H-TKDY-EQ-" & q(0), 0, EqItems(dcMin, -1, CStr(q(1)), CStr(q(2))) & EvIt(C_HTKDY) & EhIt(CStr(q(0))))
        envD = envD & It("CB", "H-TKDY-EQ-" & q(0), 1)
        If Left$(q(0), 1) = "Y" Then envY = envY & It("CB", "H-TKDY-EQ-" & q(0), 1)
    Next k
    Add "db/LCOM-GEN", "{""Assign"":{" & t & "}}"
    Add "db/LCOM-GEN", "{""Assign"":{" & Comb("ENV_DEP", 1, envD) & "}}"
    ' Y-main combinations only: the pile loads of the transverse inertial interaction (MIDAS_KAZIK, owner E1)
    If kaOn Then Add "db/LCOM-GEN", "{""Assign"":{" & Comb("ENV_DEP_Y", 1, envY) & "}}"
End Sub

Private Sub AddCombs()
    Dim t As String, a As String, i As Long, k As Long, f As Variant, pr As Variant, q As Variant
    Dim mins As Variant, maxs As Variant, envS As String, envR As String
    combNo = 0
    For i = 1 To nSp
        a = a & It("ST", "IVME " & AxisName(i), 1)
    Next i
    ' combinations used by other combinations go first
    t = Comb("IVME", 1, a)
    t = t & "," & Comb("TU", 1, It("ST", "TU+", 1) & It("ST", "TU-", 1))
    a = ""
    For i = 1 To nFW
        a = a & It("ST", "FREN " & i, 1)
    Next i
    t = t & "," & Comb("FREN", 1, a)
    Add "db/LCOM-GEN", "{""Assign"":{" & t & "}}"
    ' one track: a train brakes or accelerates = envelope; two tracks: braking on one + traction on the other = add
    ' (owner 2026-12-28, EN 1991-2 6.5.3(9)P)
    Add "db/LCOM-GEN", "{""Assign"":{" & Comb("IVME/FREN", IIf(AnyTwoTracks(), 0, 1), It("CB", "FREN", 1) & It("CB", "IVME", 1)) & "}}"
    t = ""
    For k = 1 To 4
        t = t & IIf(t = "", "", ",") & Comb("Servis " & k, 0, TableItems("Servis-" & k, 0, k) & EvIt(C_SER))
        envS = envS & It("CB", "Servis " & k, 1)
    Next k
    mins = Array("STR-1-Min.", "STR-2-Min.", "STR-3-Min", "STR-4-Min.", "STR-5-Min")
    maxs = Array("STR-1-Maks.", "STR-2-Maks.", "STR-3-Maks.", "STR-4-Maks.", "STR-5-Maks")
    For k = 1 To 5
        t = t & "," & Comb(CStr(mins(k - 1)), 0, TableItems("STR-" & k, 2, k) & EvIt(C_STRMIN))
        t = t & "," & Comb(CStr(maxs(k - 1)), 0, TableItems("STR-" & k, 1, k) & EvIt(IIf(k = 4, C_STR4MAX, C_STRMAX)))
        envR = envR & It("CB", CStr(mins(k - 1)), 1) & It("CB", CStr(maxs(k - 1)), 1)
    Next k
    Add "db/LCOM-GEN", "{""Assign"":{" & t & "}}"
    t = Comb("ENV_SER", 1, envS)
    t = t & "," & Comb("ENV_STR", 1, envR)
    Add "db/LCOM-GEN", "{""Assign"":{" & t & "}}"
    Add "db/LCOM-GEN", "{""Assign"":{" & Comb("ENV_ALL", 1, It("CB", "ENV_SER", 1) & It("CB", "ENV_STR", 1)) & "}}"
End Sub

' ============================================================================
'  RTI BRANCH: rail layer and stages (owner decisions 2026-11-05 / 06)
'  One rail line per track (2 rails), rail nodes above track nodes tied rigidly to the deck
'  nodes, embankment RTI_EMB each side on fixed ground nodes. Each rail node has a rigid-free
'  link (longitudinal free) and two multilinear track springs in boundary groups: unloaded
'  U<t>_<k> and loaded L<t>_<k>, k = segment between window ends.
'  Track law by G_HAT_TIPI (owner 2026-12-18): ballast 2 mm 12 / 60 everywhere; Slab-Track = 0.5 mm 40 / 60 on the
'  deck, ballast on the embankment, deck-end node with both halves (MLFC keys S<mm>B<mm>).
'  Stages: braking window (BRAKE_L, track 1) with head and tail on every axis, both directions;
'  traction (TRAC_L, rear of the window, last track); loads on the bridge part only, loaded
'  spring under each train; then TU+, TU-, and END = loaded springs on the bridge for LM71.
'  Live load gate (owner 2026-11-06): moving load LM71 on END by default (track springs act
'  linearly there). Nonlinear adds static LM71 stages before END: whole-span trains, both
'  tracks, x alpha x Phi, loaded springs under the train, from zero, so they sum like FREN + IVME.
' ============================================================================
Private Function TrackOff(ByVal d As Long, ByVal t As Long) As Double
    If t = 1 Then
        TrackOff = tW(d) / 2 - tKL(d) - tH1(d) / 2
    Else
        If tH2(d) <= 0 Then Err.Raise vbObjectError + 60, , "RTI: every span needs both tracks when one span has two."
        TrackOff = tW(d) / 2 - tKL(d) - tH1(d) - tH2(d) / 2
    End If
End Function

Private Function NewX(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Long
    xNo = xNo + 1
    xX(xNo) = x: xY(xNo) = y: xZ(xNo) = z
    NewX = NUM_LIMIT + xNo - 1
End Function

Private Sub RailPt(ByVal t As Long, ByVal x As Double, ByVal y As Double, ByVal deckNode As Long, ByVal sp As Long)
    Dim n As Long, g As Long, r As Long
    rN(t) = rN(t) + 1: n = rN(t)
    g = NewX(x, y, 0)
    r = NewX(x, y, railH)
    rGr(t, n) = g: rNode(t, n) = r: rAng(t, n) = -phiS(sp): rOn(t, n) = (deckNode > 0)
    If deckNode > 0 Then
        Rigid deckNode, CStr(g)
    Else
        consJson = consJson & IIf(consJson = "", "", ",") & QS(CStr(g)) & ":{""ITEMS"":[{""ID"":1,""GROUP_NAME"":""BG_RAY"",""CONSTRAINT"":""1111110""}]}"
        NodeAxis g, phiS(sp)
    End If
    If n = 1 Then
        rSt(t, n) = 0
    Else
        rSt(t, n) = rSt(t, n - 1) + Sqr((x - xX(rGr(t, n - 1) - NUM_LIMIT + 1)) ^ 2 + (y - xY(rGr(t, n - 1) - NUM_LIMIT + 1)) ^ 2)
        reCnt = reCnt + 1
        rE1(reCnt) = rNode(t, n - 1): rE2(reCnt) = r: rET(reCnt) = t: rEI(reCnt) = n - 1
    End If
End Sub

Private Sub BuildRail()
    Dim t As Long, i As Long, e As Long, d As Long, k As Long, m As Long, mx As Long, v As Double, n1 As Long, bx As Double, by As Double
    nTrk = IIf(AnyTwoTracks(), 2, 1)
    m = CLng(RTI_EMB / meshDx)
    mx = eCnt + 2 * m + 20
    ReDim rNode(1 To 2, 1 To mx): ReDim rGr(1 To 2, 1 To mx): ReDim rSt(1 To 2, 1 To mx): ReDim rTr(1 To 2, 1 To mx)
    ReDim rAng(1 To 2, 1 To mx): ReDim rOn(1 To 2, 1 To mx): ReDim rTrS(1 To 2, 1 To mx)
    ReDim xX(1 To 4 * mx): ReDim xY(1 To 4 * mx): ReDim xZ(1 To 4 * mx)
    ReDim rE1(1 To 2 * mx): ReDim rE2(1 To 2 * mx): ReDim rET(1 To 2 * mx): ReDim rEI(1 To 2 * mx)
    ReDim rFirst(1 To 2, 1 To nSp): ReDim rLast(1 To 2, 1 To nSp)
    xNo = 0: reCnt = 0: rN(1) = 0: rN(2) = 0
    For t = 1 To nTrk
        v = TrackOff(spType(1), t)
        n1 = eN1(dkA(1))
        bx = nX(n1) - v * cyS(1): by = nY(n1) + v * cxS(1)
        For k = m To 1 Step -1
            RailPt t, bx - k * meshDx * cxS(1), by - k * meshDx * cyS(1), 0, 1
        Next k
        For i = 1 To nSp
            d = spType(i): v = TrackOff(d, t)
            rFirst(t, i) = rN(t) + 1
            For e = dkA(i) To dkB(i)
                RailPt t, nX(eN1(e)) - v * cyS(i), nY(eN1(e)) + v * cxS(i), eN1(e), i
            Next e
            RailPt t, nX(eN2(dkB(i))) - v * cyS(i), nY(eN2(dkB(i))) + v * cxS(i), eN2(dkB(i)), i
            rLast(t, i) = rN(t)
        Next i
        v = TrackOff(spType(nSp), t)
        n1 = eN2(dkB(nSp))
        bx = nX(n1) - v * cyS(nSp): by = nY(n1) + v * cxS(nSp)
        For k = 1 To m
            RailPt t, bx + k * meshDx * cxS(nSp), by + k * meshDx * cyS(nSp), 0, nSp
        Next k
        For i = 1 To rN(t)
            rTr(t, i) = ((IIf(i < rN(t), rSt(t, IIf(i < rN(t), i + 1, i)) - rSt(t, i), 0)) + IIf(i > 1, rSt(t, i) - rSt(t, IIf(i > 1, i - 1, i)), 0)) / 2
        Next i
        If slabTrk Then
            ' slab law on the deck, ballast on the embankment; the deck-end node takes its deck half only
            For i = rFirst(t, 1) To rLast(t, nSp)
                rTrS(t, i) = rTr(t, i)
            Next i
            i = rFirst(t, 1)
            If i > 1 Then rTrS(t, i) = rTr(t, i) - (rSt(t, i) - rSt(t, i - 1)) / 2
            i = rLast(t, nSp)
            If i < rN(t) Then rTrS(t, i) = rTr(t, i) - (rSt(t, i + 1) - rSt(t, i)) / 2
        End If
    Next t
    BuildWindows
    BuildRailLoads
    If rtiCB Then BuildTrainLoads
    nLL = 0
    If rtiNL Then BuildLiveStages
End Sub

' trains on whole spans: one span, two spans, to each end of the bridge. Axles at the middle of the
' first span of the train, and of the last. On the old model this list reaches 98 % of the moving
' load peaks in tension and compression; away from the peaks it stays lower (trains end at axes).
' (Measured with the axles as a line load over 6.4 m; four real axles since 2026-12-21.)
Private Sub BuildLiveStages()
    Dim i As Long, e As Long, seen As Object, q As Double, nt As Long, phi As Double, s As Double, c As Double, l As Double, tot As Double, x As Double, k As Long
    Set seen = CreateObject("Scripting.Dictionary")
    ReDim lpA(1 To 8 * nSp): ReDim lpB(1 To 8 * nSp): ReDim lpX(1 To 8 * nSp)
    For i = 1 To nSp
        LiveTrain i, i, seen
        LiveTrain i, IIf(i < nSp, i + 1, i), seen
        LiveTrain i, nSp, seen
        LiveTrain 1, i, seen, i
    Next i
    For i = 1 To nSp
        nt = IIf(tH2(spType(i)) > 0, 2, 1)
        phi = tPhi(spType(i))
        tot = 0
        For e = dkA(i) To dkB(i)
            tot = tot + ElemLen(e)
        Next e
        If tot <= LM71_AXL Then Err.Raise vbObjectError + 41, , "Span " & i & " is shorter than the LM71 axle group (" & LM71_AXL & " m)."
        ' LS_ = uniform load without the 6.4 m of the axles, LU_ = the uniform load on these 6.4 m (trains
        ' without axles on this span), LX_ = the four axles
        c = tot / 2: s = 0
        q = LM71_Q * nt * alphaLM * phi
        For e = dkA(i) To dkB(i)
            l = ElemLen(e)
            DeckPart e, "LS_" & i, -q, s, l, 0, c - LM71_AXL / 2
            DeckPart e, "LU_" & i, -q, s, l, c - LM71_AXL / 2, c + LM71_AXL / 2
            DeckPart e, "LS_" & i, -q, s, l, c + LM71_AXL / 2, tot
            s = s + l
        Next e
        q = LM71_AX / 4 * nt * alphaLM * phi
        For k = 0 To 3
            x = c + (k - 1.5) * LM71_AXS: s = 0
            For e = dkA(i) To dkB(i)
                l = ElemLen(e)
                If x < s + l Or e = dkB(i) Then DeckItem e, "LX_" & i, "CONLOAD", (x - s) / l, 0, -q, 0: Exit For
                s = s + l
            Next e
        Next k
    Next i
End Sub

' train on spans a to b with its axles on span a and on span b (x = one span only)
Private Sub LiveTrain(ByVal a As Long, ByVal b As Long, seen As Object, Optional ByVal x As Long = 0)
    If x = 0 Then x = a
    LiveAdd a, b, x, seen
    If b > a Then LiveAdd a, b, b, seen
End Sub

Private Sub LiveAdd(ByVal a As Long, ByVal b As Long, ByVal x As Long, seen As Object)
    Dim k As String
    k = a & "_" & b & "_" & x
    If seen.Exists(k) Then Exit Sub
    seen(k) = 1
    nLL = nLL + 1
    lpA(nLL) = a: lpB(nLL) = b: lpX(nLL) = x
End Sub

Private Function ElemLen(ByVal e As Long) As Double
    ElemLen = Sqr((nX(eN2(e)) - nX(eN1(e))) ^ 2 + (nY(eN2(e)) - nY(eN1(e))) ^ 2)
End Function

' uniform vertical load on the part of a deck element (from s, length l) that lies between stations a and b
Private Sub DeckPart(ByVal el As Long, ByVal grp As String, ByVal q As Double, ByVal s As Double, ByVal l As Double, ByVal a As Double, ByVal b As Double)
    a = (a - s) / l: b = (b - s) / l
    If a < 0 Then a = 0
    If b > 1 Then b = 1
    If (b - a) * l > 0.0001 Then DeckItem el, grp, "UNILOAD", a, b, q, q
End Sub

' vertical load on a deck element, case LLS: UNILOAD from da to db, CONLOAD at da (ratios of the length)
Private Sub DeckItem(ByVal el As Long, ByVal grp As String, ByVal typ As String, ByVal da As Double, ByVal db As Double, ByVal pa As Double, ByVal pb As Double)
    Dim id As Long, s As String
    lgUsed(grp) = 1
    id = 1
    If railItems.Exists(el) Then id = 2 + (Len(railItems(el)) - Len(Replace(railItems(el), """ID"":", ""))) \ 5 - 1
    s = "{""ID"":" & id & ",""LCNAME"":""LLS"",""GROUP_NAME"":" & QS(grp) & ",""CMD"":""BEAM"",""TYPE"":" & QS(typ) & ",""DIRECTION"":""GZ"",""USE_PROJECTION"":false,""USE_ECCEN"":false," & _
        """D"":[" & JN(da) & "," & JN(db) & ",0,0],""P"":[" & JN(pa) & "," & JN(pb) & ",0,0],""USE_ADDITIONAL"":false,""ADDITIONAL_I_END"":0,""ADDITIONAL_J_END"":0,""USE_ADDITIONAL_J_END"":false}"
    If railItems.Exists(el) Then railItems(el) = railItems(el) & "," & s Else railItems(el) = s
End Sub

Private Function AxisSt(ByVal t As Long, ByVal a As Long) As Double
    If a = 0 Then
        AxisSt = rSt(t, rFirst(t, 1))
    Else
        AxisSt = rSt(t, rLast(t, a))
    End If
End Function

Private Function AxisLabel(ByVal a As Long) As String
    If a = 0 Then
        AxisLabel = "A1"
    ElseIf a = nSp Then
        AxisLabel = "A2"
    Else
        AxisLabel = "P" & a
    End If
End Function

' position a: even = axis a / 2, odd = middle of the span between two axes
Private Function PosSt(ByVal t As Long, ByVal a As Long) As Double
    If a Mod 2 = 0 Then
        PosSt = AxisSt(t, a \ 2)
    Else
        PosSt = (AxisSt(t, a \ 2) + AxisSt(t, a \ 2 + 1)) / 2
    End If
End Function

Private Function PosLabel(ByVal a As Long) As String
    If a Mod 2 = 0 Then
        PosLabel = AxisLabel(a \ 2)
    Else
        PosLabel = "S" & (a \ 2 + 1)
    End If
End Function

' a, b braking train on track 1; c, d traction zone on the last track; e, f the whole train on that track
' br / tr: the window carries braking / traction (one track: one of them, two tracks: both)
Private Sub AddWin(ByVal nm As String, ByVal a As Double, ByVal b As Double, ByVal c As Double, ByVal d As Double, ByVal e As Double, ByVal f As Double, ByVal sgn1 As Long, Optional ByVal br As Boolean = True, Optional ByVal tr As Boolean = True)
    ' a window that does not reach the bridge carries no load
    If b <= rSt(1, rFirst(1, 1)) + 1 Or a >= rSt(1, rLast(1, nSp)) - 1 Then Exit Sub
    If Not br And (d <= rSt(nTrk, rFirst(nTrk, 1)) + 0.001 Or c >= rSt(nTrk, rLast(nTrk, nSp)) - 0.001) Then Exit Sub
    nWin = nWin + 1
    wNm(nWin) = nm: wA(nWin) = a: wB(nWin) = b: wC(nWin) = c: wD(nWin) = d: wE(nWin) = e: wF(nWin) = f: wBr(nWin) = br: wTr(nWin) = tr: wS(nWin) = sgn1
End Sub

' two tracks: one window, braking train on track 1 and traction on track 2. One track (owner 2026-11-09):
' the same train position twice, once braking only and once traction only (name + "_T"), never both
Private Sub WinPair(ByVal nm As String, ByVal a As Double, ByVal b As Double, ByVal c As Double, ByVal d As Double, ByVal e As Double, ByVal f As Double, ByVal sgn1 As Long)
    If nTrk > 1 Then
        AddWin nm, a, b, c, d, e, f, sgn1
    Else
        AddWin nm, a, b, c, d, e, f, sgn1, True, False
        AddWin nm & "_T", a, b, c, d, e, f, sgn1, False, True
    End If
End Sub

Private Sub BuildWindows()
    Dim a As Long, s1 As Double, s2 As Double, tl As Double, tt As Long
    tt = nTrk
    nWin = 0
    ReDim wNm(1 To 16 * (nSp + 1)): ReDim wA(1 To 16 * (nSp + 1)): ReDim wB(1 To 16 * (nSp + 1)): ReDim wC(1 To 16 * (nSp + 1)): ReDim wD(1 To 16 * (nSp + 1)): ReDim wE(1 To 16 * (nSp + 1)): ReDim wF(1 To 16 * (nSp + 1)): ReDim wBr(1 To 16 * (nSp + 1)): ReDim wTr(1 To 16 * (nSp + 1)): ReDim wS(1 To 16 * (nSp + 1))
    tl = TRAC_L
    ' window ends on every axis and every mid-span: the mid-span positions close the gap to the
    ' every-element run of the old model (rail compression and deck movement, owner 2026-11-06)
    For a = 0 To 2 * nSp
        s1 = PosSt(1, a): s2 = PosSt(tt, a)
        ' train moving +: head at the position, then tail at the position; traction at the rear
        WinPair "F_BAS_" & PosLabel(a), s1 - BRAKE_L, s1, s2 - BRAKE_L, s2 - BRAKE_L + tl, s2 - BRAKE_L, s2, 1
        WinPair "F_SON_" & PosLabel(a), s1, s1 + BRAKE_L, s2, s2 + tl, s2, s2 + BRAKE_L, 1
    Next a
    For a = 2 * nSp To 0 Step -1
        s1 = PosSt(1, a): s2 = PosSt(tt, a)
        ' train moving -
        WinPair "B_BAS_" & PosLabel(a), s1, s1 + BRAKE_L, s2 + BRAKE_L - tl, s2 + BRAKE_L, s2, s2 + BRAKE_L, -1
        WinPair "B_SON_" & PosLabel(a), s1 - BRAKE_L, s1, s2 - tl, s2, s2 - BRAKE_L, s2, -1
    Next a
End Sub

Private Function SortedD(d As Object) As Double()
    Dim a() As Double, i As Long, j As Long, v As Double, k As Variant
    ReDim a(1 To d.Count)
    For Each k In d.Keys
        i = i + 1: a(i) = CDbl(d(k))
    Next k
    For i = 2 To UBound(a)
        v = a(i): j = i - 1
        Do While j >= 1
            If a(j) <= v Then Exit Do
            a(j + 1) = a(j): j = j - 1
        Loop
        a(j + 1) = v
    Next i
    SortedD = a
End Function

Private Sub AddCut(d As Object, ByVal s As Double)
    d(Format(Round(s * 1000), "0")) = s
End Sub

' segment number of a station on track t
Private Function SegOf(ByVal t As Long, ByVal s As Double) As Long
    Dim k As Long, c() As Double
    If t = 1 Then c = cut1 Else c = cut2
    For k = 1 To UBound(c)
        If s < c(k) Then SegOf = k: Exit Function
    Next k
    SegOf = UBound(c) + 1
End Function

' middle station of segment k of track t
Private Function SegMid(ByVal t As Long, ByVal k As Long) As Double
    Dim c() As Double
    If t = 1 Then c = cut1 Else c = cut2
    If k = 1 Then
        SegMid = c(1) - 1000
    ElseIf k > UBound(c) Then
        SegMid = c(UBound(c)) + 1000
    Else
        SegMid = (c(k - 1) + c(k)) / 2
    End If
End Function

Private Sub BuildRailLoads()
    Dim d1 As Object, d2 As Object, i As Long, t As Long, tt As Long, e As Long, k As Long, n As Long, q As Double, nm As String, s As String
    Dim s0 As Double, s1 As Double, le As Double, pa As Double, pb As Double, c() As Double, j As Long, ra As Double, rb As Double
    Const EPS As Double = 0.001
    Set d1 = CreateObject("Scripting.Dictionary"): Set d2 = CreateObject("Scripting.Dictionary")
    tt = nTrk
    For i = 1 To nWin
        AddCut d1, wA(i) - EPS: AddCut d1, wB(i) + EPS
        If tt = 1 Then
            AddCut d1, wC(i) - EPS: AddCut d1, wD(i) + EPS
        Else
            AddCut d2, wC(i) - EPS: AddCut d2, wD(i) + EPS
            AddCut d2, wE(i) - EPS: AddCut d2, wF(i) + EPS
        End If
    Next i
    AddCut d1, rSt(1, rFirst(1, 1)) - EPS: AddCut d1, rSt(1, rLast(1, nSp)) + EPS
    If nTrk = 2 Then AddCut d2, rSt(2, rFirst(2, 1)) - EPS: AddCut d2, rSt(2, rLast(2, nSp)) + EPS
    cut1 = SortedD(d1)
    If nTrk = 2 Then cut2 = SortedD(d2)
    Set bgUsed = CreateObject("Scripting.Dictionary")
    Set lgUsed = CreateObject("Scripting.Dictionary")
    Set railItems = CreateObject("Scripting.Dictionary")
    Set fnIds = CreateObject("Scripting.Dictionary")
    Set fnS = CreateObject("Scripting.Dictionary")
    Set fnB = CreateObject("Scripting.Dictionary")
    For t = 1 To nTrk
        For i = 1 To rN(t)
            k = SegOf(t, rSt(t, i))
            bgUsed("U" & t & "_" & k) = 1: bgUsed("L" & t & "_" & k) = 1
            FnId rTr(t, i), rTrS(t, i)
        Next i
    Next t
    ' each bridge rail element is cut at the window ends inside it and every piece is loaded in the group
    ' of its own segment (partial UNILOAD, D = distance ratios), so a window carries exactly its length
    For e = 1 To reCnt
        t = rET(e): i = rEI(e)
        If rOn(t, i) And rOn(t, i + 1) Then
            s0 = rSt(t, i): s1 = rSt(t, i + 1): le = s1 - s0
            If t = 1 Then c = cut1 Else c = cut2
            pa = s0
            Do While pa < s1 - 0.000001
                pb = s1
                For j = 1 To UBound(c)
                    If c(j) > pa + 0.000001 And c(j) < pb Then pb = c(j): Exit For
                Next j
                k = SegOf(t, (pa + pb) / 2)
                ra = (pa - s0) / le: rb = (pb - s0) / le
                If t = 1 Then
                    RailLoad e, "FREN", "FB_" & k, BRAKE_Q * alphaLM, ra, rb
                    RailLoad e, "FREN", "RB_" & k, -BRAKE_Q * alphaLM, ra, rb
                End If
                If t = tt Then
                    RailLoad e, "IVME", "FT_" & k, TRAC_Q * alphaLM, ra, rb
                    RailLoad e, "IVME", "RT_" & k, -TRAC_Q * alphaLM, ra, rb
                End If
                pa = pb
            Loop
        End If
    Next e
End Sub

' force-deformation function of a tributary length: id of the unloaded law; loaded = id + 1
' trib = whole tributary (m), tribS = its slab-track part (0 on ballast); key in mm, ballast keys as before
Private Function FnId(ByVal trib As Double, ByVal tribS As Double) As Long
    Dim k As String, mS As Long, mB As Long
    mS = Round(tribS * 1000)
    If mS = 0 Then
        k = Format(Round(trib * 1000), "0")
        mB = CLng(k)
    Else
        mB = Round((trib - tribS) * 1000)
        k = "S" & mS & IIf(mB > 0, "B" & mB, "")
    End If
    If Not fnIds.Exists(k) Then
        fnIds(k) = 2 * fnIds.Count + 1
        fnS(k) = mS / 1000#: fnB(k) = mB / 1000#
    End If
    FnId = fnIds(k)
End Function

Private Sub RailLoad(ByVal e As Long, ByVal lc As String, ByVal grp As String, ByVal q As Double, ByVal ra As Double, ByVal rb As Double)
    Dim el As Long, id As Long, s As String
    el = NUM_LIMIT + e - 1
    lgUsed(grp) = 1
    id = 1
    If railItems.Exists(el) Then id = 2 + (Len(railItems(el)) - Len(Replace(railItems(el), """ID"":", ""))) \ 5 - 1
    s = "{""ID"":" & id & ",""LCNAME"":" & QS(lc) & ",""GROUP_NAME"":" & QS(grp) & ",""CMD"":""BEAM"",""TYPE"":""UNILOAD"",""DIRECTION"":""LX"",""USE_PROJECTION"":false,""USE_ECCEN"":false," & _
        """D"":[" & JN(ra) & "," & JN(rb) & ",0,0],""P"":[" & JN(q) & "," & JN(q) & ",0,0],""USE_ADDITIONAL"":false,""ADDITIONAL_I_END"":0,""ADDITIONAL_J_END"":0,""USE_ADDITIONAL_J_END"":false}"
    If railItems.Exists(el) Then railItems(el) = railItems(el) & "," & s Else railItems(el) = s
End Sub

Private Sub AddRailGeometry()
    Dim s As String, i As Long, c As Long
    For i = 1 To xNo
        s = s & IIf(s = "", "", ",") & QS(CStr(NUM_LIMIT + i - 1)) & ":{""X"":" & JN(xX(i)) & ",""Y"":" & JN(xY(i)) & ",""Z"":" & JN(xZ(i)) & "}"
        c = c + 1
        If c = 1000 Then Add "db/NODE", "{""Assign"":{" & s & "}}": s = "": c = 0
    Next i
    If s <> "" Then Add "db/NODE", "{""Assign"":{" & s & "}}"
    s = "": c = 0
    For i = 1 To reCnt
        s = s & IIf(s = "", "", ",") & QS(CStr(NUM_LIMIT + i - 1)) & ":{""TYPE"":""BEAM"",""MATL"":" & MAT_RAIL & ",""SECT"":" & SEC_RAIL & ",""NODE"":[" & rE1(i) & "," & rE2(i) & ",0,0,0,0,0,0],""ANGLE"":0,""STYPE"":0}"
        c = c + 1
        If c = 1000 Then Add "db/ELEM", "{""Assign"":{" & s & "}}": s = "": c = 0
    Next i
    If s <> "" Then Add "db/ELEM", "{""Assign"":{" & s & "}}"
End Sub

Private Function BngrRti() As String
    Dim s As String, n As Long, k As Variant
    s = """1"":{""NAME"":""BG_MESNET"",""AUTOTYPE"":0},""2"":{""NAME"":""BG_RAY"",""AUTOTYPE"":0}"
    n = 2
    For Each k In bgUsed.Keys
        n = n + 1
        s = s & "," & QS(CStr(n)) & ":{""NAME"":" & QS(CStr(k)) & ",""AUTOTYPE"":0}"
    Next k
    If rtiCB And cbPhase >= 2 Then
        For Each k In bgUsed.Keys
            If Left$(k, 1) = "U" Then
                n = n + 2
                s = s & "," & QS(CStr(n - 1)) & ":{""NAME"":" & QS("XP" & Mid$(k, 2)) & ",""AUTOTYPE"":0}," & QS(CStr(n)) & ":{""NAME"":" & QS("XM" & Mid$(k, 2)) & ",""AUTOTYPE"":0}"
            End If
        Next k
    End If
    BngrRti = s
End Function

Private Sub AddRailLinks()
    Dim s As String, t As Long, i As Long, k As Long, c As Long, no As Long, f As Long, kk As Variant, tS As Double, tB As Double
    ' force-deformation functions: unloaded and loaded law per tributary length (slab part + ballast part)
    For Each kk In fnIds.Keys
        tS = fnS(kk): tB = fnB(kk)
        f = fnIds(kk)
        s = s & IIf(s = "", "", ",") & MlfcJson(f, "U_" & kk, tS * TRK_SLAB_Q_UNL, tB * TRK_Q_UNL) & "," & MlfcJson(f + 1, "L_" & kk, tS * TRK_SLAB_Q_LOAD, tB * TRK_Q_LOAD)
    Next kk
    Add "db/MLFC", "{""Assign"":{" & s & "}}"
    If rtiCB And cbPhase >= 2 Then AddSlipFunctions
    ' links run down from the rail node to the track node, like the bearing links: ANGLE -phi then
    ' turns the spring along the track (an upward link put it 2 phi off, measured 2026-11-09)
    s = "": no = nLink
    For t = 1 To nTrk
        For i = 1 To rN(t)
            k = SegOf(t, rSt(t, i))
            f = FnId(rTr(t, i), rTrS(t, i))
            no = no + 1
            s = s & IIf(s = "", "", ",") & QS(CStr(no)) & ":{""NODE"":[" & rNode(t, i) & "," & rGr(t, i) & "],""ANGLE"":" & JN(rAng(t, i)) & ",""LINK"":""GEN"",""R_S"":[true,true,false,true,false,true],""SDR"":[0,0,0,0,0,0],""bSHEAR"":false,""DR"":[0.5,0.5],""BNGR_NAME"":""BG_RAY""}"
            no = no + 1
            s = s & "," & QS(CStr(no)) & ":{""NODE"":[" & rNode(t, i) & "," & rGr(t, i) & "],""ANGLE"":" & JN(rAng(t, i)) & ",""LINK"":""MULTILINEAR"",""DIR"":2,""MLFC"":" & f & ",""DRENDI"":0.5,""BNGR_NAME"":" & QS("U" & t & "_" & k) & "}"
            no = no + 1
            s = s & "," & QS(CStr(no)) & ":{""NODE"":[" & rNode(t, i) & "," & rGr(t, i) & "],""ANGLE"":" & JN(rAng(t, i)) & ",""LINK"":""MULTILINEAR"",""DIR"":2,""MLFC"":" & (f + 1) & ",""DRENDI"":0.5,""BNGR_NAME"":" & QS("L" & t & "_" & k) & "}"
            If rtiCB And cbPhase >= 2 Then
                f = 2 * fnIds.Count + 2 * CbIx(t, i) - 1
                For kk = 0 To 1
                    no = no + 1
                    s = s & "," & QS(CStr(no)) & ":{""NODE"":[" & rNode(t, i) & "," & rGr(t, i) & "],""ANGLE"":" & JN(rAng(t, i)) & ",""LINK"":""MULTILINEAR"",""DIR"":2,""MLFC"":" & (f + kk) & _
                        ",""DRENDI"":0.5,""BNGR_NAME"":" & QS(IIf(kk = 0, "XP", "XM") & t & "_" & k) & "}"
                Next kk
                c = c + 2
            End If
            c = c + 3
            If c >= 900 Then Add "db/ELNK", "{""Assign"":{" & s & "}}": s = "": c = 0
        Next i
    Next t
    If s <> "" Then Add "db/ELNK", "{""Assign"":{" & s & "}}"
End Sub

' fS = slab-track plateau force (u0 TRK_SLAB_U0), fB = ballast plateau force (u0 TRK_U0); both: their sum, trilinear
Private Function MlfcJson(ByVal id As Long, ByVal nm As String, ByVal fS As Double, ByVal fB As Double) As String
    Dim it As String
    If fS = 0 Then
        it = "{""X"":" & JN(TRK_U0) & ",""Y"":" & JN(fB) & "},{""X"":1,""Y"":" & JN(fB) & "}"
    ElseIf fB = 0 Then
        it = "{""X"":" & JN(TRK_SLAB_U0) & ",""Y"":" & JN(fS) & "},{""X"":1,""Y"":" & JN(fS) & "}"
    Else
        it = "{""X"":" & JN(TRK_SLAB_U0) & ",""Y"":" & JN(fS + fB * TRK_SLAB_U0 / TRK_U0) & "},{""X"":" & JN(TRK_U0) & ",""Y"":" & JN(fS + fB) & "},{""X"":1,""Y"":" & JN(fS + fB) & "}"
    End If
    MlfcJson = QS(CStr(id)) & ":{""NAME"":" & QS(nm) & ",""TYPE"":""FORCE"",""SYMM"":true,""FUNC_ID"":0,""ITEMS"":[{""X"":0,""Y"":0}," & it & "]}"
End Function

Private Sub AddRtiPayloads()
    Dim s As String, i As Long, e As Long, k As Variant, cnt As Long, n As Long
    Add "db/STLD", "{""Assign"":{" & StldJson() & "}}"
    s = """1"":{""NAME"":""LG_TUP""},""2"":{""NAME"":""LG_TUN""}"
    n = 2
    For Each k In lgUsed.Keys
        n = n + 1
        s = s & "," & QS(CStr(n)) & ":{""NAME"":" & QS(CStr(k)) & "}"
    Next k
    If rtiCB And cbPhase >= 2 Then
        For Each k In bgUsed.Keys
            If Left$(k, 1) = "U" Then
                n = n + 2
                s = s & "," & QS(CStr(n - 1)) & ":{""NAME"":" & QS("QP" & Mid$(k, 2)) & "}," & QS(CStr(n)) & ":{""NAME"":" & QS("QM" & Mid$(k, 2)) & "}"
            End If
        Next k
    End If
    Add "db/LDGR", "{""Assign"":{" & s & "}}"
    s = "": cnt = 0
    For Each k In SortedLongKeys(railItems)
        s = s & IIf(s = "", "", ",") & QS(CStr(k)) & ":{""ITEMS"":[" & railItems(CLng(k)) & "]}"
        cnt = cnt + 1
        If cnt = BMLD_CHUNK Then Add "db/BMLD", "{""Assign"":{" & s & "}}": s = "": cnt = 0
    Next k
    If s <> "" Then Add "db/BMLD", "{""Assign"":{" & s & "}}"
    ' deck temperature only, no rail temperature (UIC 774-3 1.4.2, continuous welded rail)
    s = ""
    For i = 1 To nSp
        For e = dkA(i) To dkB(i)
            s = s & IIf(s = "", "", ",") & QS(CStr(e)) & ":{""ITEMS"":[{""ID"":1,""LCNAME"":""TU+"",""GROUP_NAME"":""LG_TUP"",""TEMP"":" & JN(tuPos) & "},{""ID"":2,""LCNAME"":""TU-"",""GROUP_NAME"":""LG_TUN"",""TEMP"":" & JN(tuNeg) & "}]}"
        Next e
    Next i
    Add "db/ETMP", "{""Assign"":{" & s & "}}"
    If rtiCB Then
        If cbPhase >= 2 Then
            AddSlipLoads
            AddMoving
        End If
        AddStagesCb
        AddStct
        Exit Sub
    End If
    AddMoving
    AddStages
End Sub

' stage list: active boundary and load groups of every stage, sent as changes from the stage before
Private Sub AddStages()
    Dim prevB As Object, prevL As Object, curB As Object, curL As Object, s As String, i As Long, n As Long, t As Long, tt As Long, k As Long, m As Double
    Dim nSeg As Long, win1 As Boolean, win2 As Boolean, nm As String, kind As Long, u As Variant, tot As Long, act As String, j As Long, llNm As String
    Const EPS As Double = 0.002
    Set prevB = CreateObject("Scripting.Dictionary"): Set prevL = CreateObject("Scripting.Dictionary")
    tt = nTrk
    tot = nWin + nLL + 3
    For i = 1 To tot
        Set curB = CreateObject("Scripting.Dictionary"): Set curL = CreateObject("Scripting.Dictionary")
        kind = 0
        If i = nWin + 1 Then kind = 1      ' TU+
        If i = nWin + 2 Then kind = 2      ' TU-
        If i > nWin + 2 And i < tot Then kind = 4   ' nonlinear live load
        If i = tot Then kind = 3           ' END
        j = i - nWin - 2
        For t = 1 To nTrk
            ' not IIf: it evaluates both sides, and cut2 is empty on a single-track bridge
            If t = 1 Then nSeg = UBound(cut1) + 1 Else nSeg = UBound(cut2) + 1
            For k = 1 To nSeg
                m = SegMid(t, k)
                If bgUsed.Exists("U" & t & "_" & k) Then
                    win1 = False
                    If kind = 0 Then
                        If t = 1 Then win1 = (m >= wA(i) - EPS And m <= wB(i) + EPS)
                        If t = tt And tt > 1 Then win1 = (m >= wE(i) - EPS And m <= wF(i) + EPS)
                    ElseIf kind = 3 Then
                        win1 = (m >= rSt(t, rFirst(t, 1)) - EPS And m <= rSt(t, rLast(t, nSp)) + EPS)
                    ElseIf kind = 4 Then
                        win1 = (m >= AxisSt(t, lpA(j) - 1) - EPS And m <= AxisSt(t, lpB(j)) + EPS)
                    End If
                    curB(IIf(win1, "L", "U") & t & "_" & k) = 1
                End If
                ' loads apart from the springs: a short segment can hold an element midpoint but no rail node
                If kind = 0 Then
                    If t = 1 And wBr(i) And m >= wA(i) - EPS And m <= wB(i) + EPS Then
                        nm = IIf(wS(i) > 0, "FB_", "RB_") & k
                        If lgUsed.Exists(nm) Then curL(nm) = 1
                    End If
                    If t = tt And wTr(i) And m >= wC(i) - EPS And m <= wD(i) + EPS Then
                        nm = IIf(wS(i) > 0, "FT_", "RT_") & k
                        If lgUsed.Exists(nm) Then curL(nm) = 1
                    End If
                End If
            Next k
        Next t
        If kind = 1 Then curL("LG_TUP") = 1
        If kind = 2 Then curL("LG_TUN") = 1
        llNm = ""
        If kind = 4 Then
            For k = lpA(j) To lpB(j)
                curL("LS_" & k) = 1
                If k <> lpX(j) Then curL("LU_" & k) = 1
            Next k
            curL("LX_" & lpX(j)) = 1
            llNm = "LL_" & lpA(j) & "_" & lpB(j) & "_" & lpX(j)
        End If
        act = ""
        If i = 1 Then
            act = """ACT_ELEM"":[{""GRUP_NAME"":""SG_TUM"",""AGE"":0}],"
            curB("BG_MESNET") = 1: curB("BG_RAY") = 1
        Else
            curB("BG_MESNET") = 1: curB("BG_RAY") = 1
        End If
        act = act & ActJson(curB, prevB, "ACT_BNGR", "BNGR_NAME", "POS", "ORIGINAL", "DACT_BNGR", False)
        act = act & ActJson(curL, prevL, "ACT_LOAD", "LOAD_NAME", "DAY", "FIRST", "DACT_LOAD", True)
        If Right$(act, 1) = "," Then act = Left$(act, Len(act) - 1)
        nm = Choose(kind + 1, IIf(i <= nWin, wNm(IIf(i <= nWin, i, 1)), ""), "TU+", "TU-", "END", llNm)
        s = s & IIf(s = "", "", ",") & QS(CStr(i)) & ":" & StageJ(nm, act)
        n = n + 1
        If n = 20 Then Add "db/STAG", "{""Assign"":{" & s & "}}": s = "": n = 0
        Set prevB = curB: Set prevL = curL
    Next i
    If s <> "" Then Add "db/STAG", "{""Assign"":{" & s & "}}"
    AddStct
End Sub

Private Sub AddStct()
    Add "db/STCT", "{""Assign"":{""1"":{""bLAST_FINAL"":true,""FINAL_STAGE"":""END"",""iINC_NLA"":0,""iNLA_TYPE"":1,""bINC_PDL"":false,""iITER"":30,""TOL"":0.01,""bINC_TDE"":false," & _
        """vEREC"":[{""LTYPECC"":""FREN+IVME"",""EREC"":""L"",""vLCNAME"":[""IVME"",""FREN""]},{""LTYPECC"":""TU+"",""EREC"":""T"",""vLCNAME"":[""TU+""]},{""LTYPECC"":""TU-"",""EREC"":""T"",""vLCNAME"":[""TU-""]}" & IIf(rtiNL, ",{""LTYPECC"":""LLS"",""EREC"":""L"",""vLCNAME"":[""LLS""]}", "") & IIf(rtiCB, ",{""LTYPECC"":""LLS"",""EREC"":""L"",""vLCNAME"":[""LLS""]},{""LTYPECC"":""XLS"",""EREC"":""L"",""vLCNAME"":[""XLS""]}", "") & "]," & _
        """CPFC"":""INTERNAL"",""bCONV"":false,""bTRUSS"":false,""bBEAM"":false,""bCHANGE_CABLE"":false,""bAPPLY_IMF"":false,""bCAMBER"":false,""bSD"":false,""iBSC"":0}}}"
End Sub

' ============================================================================
'  RTI COMBINED RUN (owner 2026-12-21; docs/decisions/rail.md, docs/plans/rti-combined-test-plan.md)
'  One stage per train position: deck temperature + braking or traction + LM71 (four axles, alpha, no dynamic factor).
'  Temperature first: the unloaded track spring stays active; under the train a second spring (loaded minus unloaded law)
'  starts at the slip d0 the temperature alone gives. Stages are independent, so the second spring is the function
'  g(d) = E(d - d0) + E(d0) through the origin and a pair of nodal loads: -E(d0) on the rail, +E(d0) on the track node
'  (Civil NX does not take a function that misses the origin; measured 2026-12-21: temperature only = TU+ exactly).
'  d0 is read from the TU+ / TU- stages of the same model: SendCombined builds the model with these stages only,
'  analyses it, reads the slips and then writes the full model. The full analysis is started by the user.
'  Stages: <window> = braking alone (dB), <window>_TP / _TM = combined with TU+ / TU-.
'  Groups: XP / XM<t>_<k> second springs, QP / QM<t>_<k> their nodal loads, LQ<t>_<k> 80 kN/m, LA<t>_<cm> axles.
' ============================================================================
Private Function CbText() As String
    Dim i As Long, n As Long
    For i = 1 To nWin
        If wBr(i) Then n = n + 1
    Next i
    If cbShort Then
        If cbPhase = 1 Then CbText = "SHORT RANKED RUN, first model: braking alone at the axes" & IIf(cbMir, ", one direction", ", both directions") & " + " Else CbText = "SHORT RANKED RUN, second model: " & cbSel.Count & " train stages chosen by the ranking + "
        Exit Function
    End If
    If cbPhase = 3 Then CbText = "SMALL MODEL of the combined run: only the " & cbSel.Count & " governing of its " & n + 2 * nWin & " train stages + ": Exit Function
    CbText = "COMBINED RUN, temperature first: " & n & " braking alone + " & 2 * nWin & " combined stages (" & n + 2 * nWin + 3 & " in all; vertical rail link rigid" & _
        ", axles " & JN(CB_AXLE) & " m behind the head; a short TU analysis runs first and saves the model) + "
End Function

' running number of a rail node over the tracks
Private Function CbIx(ByVal t As Long, ByVal i As Long) As Long
    CbIx = i
    If t = 2 Then CbIx = i + rN(1)
End Function

' LM71 of every train on the deck elements: LQ = 80 kN/m per window segment, LA = the four axles of one place,
' with an upward 80 kN/m over their 6.4 m
Private Sub BuildTrainLoads()
    Dim t As Long, i As Long, e As Long, n As Long, j As Long, k As Long, c() As Double, s0 As Double, s1 As Double, pa As Double, pb As Double, q As Double, hi As Boolean
    q = LM71_Q * alphaLM
    For t = 1 To nTrk
        If t = 1 Then c = cut1 Else c = cut2
        For i = 1 To nSp
            For e = dkA(i) To dkB(i)
                n = rFirst(t, i) + e - dkA(i)
                s0 = rSt(t, n): s1 = rSt(t, n + 1): pa = s0
                Do While pa < s1 - 0.000001
                    pb = s1
                    For j = 1 To UBound(c)
                        If c(j) > pa + 0.000001 And c(j) < pb Then pb = c(j): Exit For
                    Next j
                    k = SegOf(t, (pa + pb) / 2)
                    DeckItem e, "LQ" & t & "_" & k, "UNILOAD", (pa - s0) / (s1 - s0), (pb - s0) / (s1 - s0), -q, -q
                    pa = pb
                Loop
            Next e
        Next i
    Next t
    ReDim wL1(1 To nWin): ReDim wL2(1 To nWin)
    For i = 1 To nWin
        ' head of the train: braking in the running direction, the traction zone lies under the head
        If nTrk = 1 Then
            If wBr(i) Then hi = (wS(i) > 0) Else hi = (Abs(wD(i) - wF(i)) < 0.01)
            wL1(i) = AxleGroup(1, IIf(hi, wB(i) - CB_AXLE, wA(i) + CB_AXLE))
        Else
            wL1(i) = AxleGroup(1, IIf(wS(i) > 0, wB(i) - CB_AXLE, wA(i) + CB_AXLE))
            wL2(i) = AxleGroup(2, IIf(Abs(wD(i) - wF(i)) < 0.01, wF(i) - CB_AXLE, wE(i) + CB_AXLE))
        End If
    Next i
End Sub

' load group of the axles with their middle at station s; "" when no part of them is on the deck
Private Function AxleGroup(ByVal t As Long, ByVal s As Double) As String
    Dim g As String, i As Long, e As Long, n As Long, k As Long, x As Double, s0 As Double, s1 As Double, a As Double, b As Double
    Dim last As Double, lastE As Long, q As Double, p As Double
    If s + LM71_AXL / 2 <= rSt(t, rFirst(t, 1)) Or s - LM71_AXL / 2 >= rSt(t, rLast(t, nSp)) Then Exit Function
    g = "LA" & t & "_" & Format$(Round(s * 100), "0")
    AxleGroup = g
    If lgUsed.Exists(g) Then Exit Function
    lgUsed(g) = 1
    q = LM71_Q * alphaLM: p = LM71_AX / 4 * alphaLM
    last = rSt(t, rFirst(t, 1))
    For i = 1 To nSp
        For e = dkA(i) To dkB(i)
            n = rFirst(t, i) + e - dkA(i)
            s0 = rSt(t, n): s1 = rSt(t, n + 1)
            For k = 0 To 3
                x = s + (k - 1.5) * LM71_AXS
                ' an axle over the deck gap stands on the end of the deck before it
                If x >= last And x < s0 And lastE > 0 Then DeckItem lastE, g, "CONLOAD", 1, 0, -p, 0
                If x >= s0 And x < s1 Then DeckItem e, g, "CONLOAD", (x - s0) / (s1 - s0), 0, -p, 0
            Next k
            a = s - LM71_AXL / 2: b = s + LM71_AXL / 2
            If a < s0 Then a = s0
            If b > s1 Then b = s1
            If b - a > 0.0001 Then DeckItem e, g, "UNILOAD", (a - s0) / (s1 - s0), (b - s0) / (s1 - s0), q, q
            last = s1: lastE = e
        Next e
    Next i
End Function

' extra force of the loaded track law over the unloaded one at slip x (kN), rail node i of track t
Private Function ExtraF(ByVal t As Long, ByVal i As Long, ByVal x As Double) As Double
    Dim a As Double, f As Double
    a = Abs(x)
    f = rTrS(t, i) * (TRK_SLAB_Q_LOAD - TRK_SLAB_Q_UNL) * IIf(a < TRK_SLAB_U0, a / TRK_SLAB_U0, 1)
    f = f + (rTr(t, i) - rTrS(t, i)) * (TRK_Q_LOAD - TRK_Q_UNL) * IIf(a < TRK_U0, a / TRK_U0, 1)
    If x < 0 Then f = -f
    ExtraF = f
End Function

Private Sub AddSlipFunctions()
    Dim t As Long, i As Long, v As Long, j As Long, m As Long, id As Long, c As Long, d0 As Double, f0 As Double, p(1 To 8) As Double, s As String, it As String, hit As Boolean, u As Double, y As Double
    LoadSlips
    For t = 1 To nTrk
        For i = 1 To rN(t)
            p(1) = -1: m = 1
            If rTr(t, i) - rTrS(t, i) > 0.0000001 Then m = m + 1: p(m) = -TRK_U0
            If rTrS(t, i) > 0.0000001 Then m = m + 1: p(m) = -TRK_SLAB_U0
            For j = 1 To m: p(2 * m + 1 - j) = -p(j): Next j
            For v = 0 To 1
                If v = 0 Then d0 = slP(t, i) Else d0 = slM(t, i)
                If Abs(d0) >= 0.9 Then Err.Raise vbObjectError + 62, , "RTI combined run: slip " & d0 & " m at rail node " & rNode(t, i) & " is not possible."
                f0 = ExtraF(t, i, d0): it = "": hit = False
                For j = 1 To 2 * m
                    u = d0 + p(j): y = ExtraF(t, i, p(j)) + f0
                    If Abs(u) < SLIP_TOL Then
                        u = 0: y = 0: hit = True
                    ElseIf u > 0 And Not hit Then
                        it = it & IIf(it = "", "", ",") & "{""X"":0,""Y"":0}": hit = True
                    End If
                    it = it & IIf(it = "", "", ",") & "{""X"":" & JN(u) & ",""Y"":" & JN(y) & "}"
                Next j
                id = 2 * fnIds.Count + 2 * CbIx(t, i) - 1 + v
                s = s & IIf(s = "", "", ",") & QS(CStr(id)) & ":{""NAME"":" & QS(IIf(v = 0, "XP_", "XM_") & rNode(t, i)) & ",""TYPE"":""FORCE"",""SYMM"":false,""FUNC_ID"":0,""ITEMS"":[" & it & "]}"
                c = c + 1
            Next v
            If c >= 400 Then Add "db/MLFC", "{""Assign"":{" & s & "}}": s = "": c = 0
        Next i
    Next t
    If s <> "" Then Add "db/MLFC", "{""Assign"":{" & s & "}}"
End Sub

' nodal load pair of every second spring, along the track
Private Sub AddSlipLoads()
    Dim t As Long, i As Long, k As Long, v As Long, w As Long, c As Long, f As Double, tx As Double, ty As Double, s As String, it As String
    For t = 1 To nTrk
        For i = 1 To rN(t)
            k = SegOf(t, rSt(t, i))
            RailDir t, i, tx, ty
            For w = 0 To 1
                it = ""
                For v = 0 To 1
                    f = ExtraF(t, i, IIf(v = 0, slP(t, i), slM(t, i))) * IIf(w = 0, -1, 1)
                    it = it & IIf(v = 0, "", ",") & "{""ID"":" & v + 1 & ",""LCNAME"":""XLS"",""GROUP_NAME"":" & QS(IIf(v = 0, "QP", "QM") & t & "_" & k) & _
                        ",""FX"":" & JN(f * tx) & ",""FY"":" & JN(f * ty) & ",""FZ"":0,""MX"":0,""MY"":0,""MZ"":0}"
                Next v
                s = s & IIf(s = "", "", ",") & QS(CStr(IIf(w = 0, rNode(t, i), rGr(t, i)))) & ":{""ITEMS"":[" & it & "]}"
                c = c + 1
            Next w
            If c >= 400 Then Add "db/CNLD", "{""Assign"":{" & s & "}}": s = "": c = 0
        Next i
    Next t
    If s <> "" Then Add "db/CNLD", "{""Assign"":{" & s & "}}"
End Sub

' unit vector of the track at a rail node, + = increasing station
Private Sub RailDir(ByVal t As Long, ByVal i As Long, ByRef tx As Double, ByRef ty As Double)
    Dim a As Long, b As Long, l As Double
    a = i: b = i
    If i > 1 Then a = i - 1
    If i < rN(t) Then b = i + 1
    a = rGr(t, a) - NUM_LIMIT + 1: b = rGr(t, b) - NUM_LIMIT + 1
    tx = xX(b) - xX(a): ty = xY(b) - xY(a): l = Sqr(tx * tx + ty * ty)
    tx = tx / l: ty = ty / l
End Sub

' slips of the dry run: file lines node;TU+;TU- (m); no file = zero slips. A live build has read them already
Private Sub LoadSlips()
    Dim f As Integer, ln As String, p As Variant, d As Object, t As Long, i As Long
    If slOk Then Exit Sub
    If Not cbDry Then Err.Raise vbObjectError + 63, , "RTI combined run: the temperature slips were not read."
    ReDim slP(1 To 2, 1 To UBound(rSt, 2)): ReDim slM(1 To 2, 1 To UBound(rSt, 2))
    If cbSlipFile = "" Then warnText = warnText & "  Combined run, dry: no slip file, zero slips used." & vbCrLf: Exit Sub
    Set d = CreateObject("Scripting.Dictionary")
    f = FreeFile
    Open cbSlipFile For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        p = Split(ln, ";")
        If UBound(p) = 2 Then d(CStr(CLng(Val(p(0))))) = p
    Loop
    Close #f
    For t = 1 To nTrk
        For i = 1 To rN(t)
            If Not d.Exists(CStr(rNode(t, i))) Then Err.Raise vbObjectError + 63, , "Slip file: rail node " & rNode(t, i) & " is missing."
            p = d(CStr(rNode(t, i)))
            slP(t, i) = Val(p(1)): slM(t, i) = Val(p(2))
        Next i
    Next t
End Sub

' folder for the two models of the combined run (owner 2026-12-21); "" = cancelled
Private Function CbAskFolder() As String
    Dim v As Variant, p As String
    p = "Combined run: folder for the two new models (temperature model and full model)"
    v = "?"
    On Error Resume Next      ' asked on the page of the project input app when it runs the macro; an older PANEL has no UiFile
    v = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PANEL.UiFile", p, "", ThisWorkbook.Path, "", True)
    If Err.Number <> 0 Or VarType(v) <> vbString Then v = "?"
    On Error GoTo 0
    If v = "?" Then
        v = ""
        With Application.FileDialog(4)      ' folder picker
            .Title = p
            .InitialFileName = ThisWorkbook.Path & "\"
            If .Show = -1 Then v = .SelectedItems(1)
        End With
    End If
    CbAskFolder = v
End Function

' file names of the two models; a number is added when one of them is there already, so no file is overwritten
Private Sub CbFiles(ByVal folder As String)
    Dim fso As Object, n As Long, t As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    If folder = "" Then Err.Raise vbObjectError + 64, , "RTI combined run: no folder for the two models."
    If Not fso.FolderExists(folder) Then Err.Raise vbObjectError + 64, , "RTI combined run: no such folder: " & folder
    If Right$(folder, 1) <> "\" Then folder = folder & "\"
    n = 1
    Do
        t = IIf(n = 1, "", "_" & n)
        cbF1 = folder & "RTI_BIRLESIK" & t & "_SICAKLIK.mcb": cbF2 = folder & "RTI_BIRLESIK" & t & ".mcb"
        If cbShort Then cbF1 = folder & "RTI_KISA" & t & "_SIRALAMA.mcb": cbF2 = folder & "RTI_KISA" & t & ".mcb"
        If Not fso.FileExists(cbF1) And Not fso.FileExists(cbF2) Then Exit Do
        n = n + 1
    Loop
End Sub

' POST that may take longer than the 5 min the MIDAS relay waits: it then answers 502 / 504 while Civil NX goes on working
' (measured 2026-12-21, import of 2019 stages). Wait until Civil NX answers a small read again; the caller checks the result
Private Function ApiLong(ByVal ep As String, ByVal body As String, ByRef resp As String) As Boolean
    Const MAX_H As Double = 3#
    Dim t0 As Date, r As String, st As Long, bad As Long
    t0 = Now
    If McApi("POST", ep, body, resp, 1, 3600000) Then ApiLong = True: Exit Function
    st = McStatus()
    If st <> 502 And st <> 504 Then Exit Function
    Do While (Now - t0) * 24 < MAX_H
        Application.StatusBar = "MIDAS_KOPRU: Civil NX is still working on " & ep & ", " & Format$((Now - t0) * 1440, "0") & " min..."
        DoEvents
        If McApi("GET", "db/UNIT", "", r, 1, 3600000) Then ApiLong = True: Exit Function
        st = McStatus()
        If st = 502 Or st = 504 Then bad = 0 Else bad = bad + 1
        If bad >= 10 Then resp = "Civil NX stopped answering during " & ep & ": " & Left$(r, 200): Exit Function
        Application.Wait Now + TimeSerial(0, 0, 15)
    Loop
    resp = "Civil NX was still working on " & ep & " after " & MAX_H & " hours."
End Function

' new empty model saved as f; the open model is closed. Civil NX must name the new file before anything is written
Private Function CbNewModel(ByVal f As String, ByRef why As String) As Boolean
    Dim resp As String, nm As String
    Prog "new model " & f
    If Not Api("POST", "doc/NEW", "{""Argument"":{}}", resp) Then why = "doc/NEW: " & Left$(resp, 300): Exit Function
    If Not Api("POST", "doc/SAVEAS", "{""Argument"":" & QS(f) & "}", resp) Then why = "doc/SAVEAS " & f & ": " & Left$(resp, 300): Exit Function
    If Not Api("GET", "db/PJCF", "", resp) Then why = "db/PJCF: " & Left$(resp, 300): Exit Function
    nm = Mid$(f, InStrRev(f, "\") + 1): nm = Left$(nm, Len(nm) - 4)
    If StrComp(OpenName(resp), nm, vbTextCompare) <> 0 Then why = "Civil NX does not show the new file " & nm & " as the open model.": Exit Function
    CbNewModel = True
End Function

' file name of the open model from the answer of db/PJCF, with its blanks and letters; "" when the answer has none
Private Function OpenName(ByVal resp As String) As String
    Dim d As Object, k As Variant
    Set d = ParseJson(resp)
    If d Is Nothing Then Exit Function
    If Not d.Exists("PJCF") Then Exit Function
    If Not IsObject(d("PJCF")) Then Exit Function
    For Each k In d("PJCF").Keys
        If IsObject(d("PJCF")(k)) Then
            If d("PJCF")(k).Exists("FILE_NAME") Then OpenName = CStr(d("PJCF")(k)("FILE_NAME")): Exit Function
        End If
    Next k
End Function

' new temperature model -> analysis -> slips -> new full model
Private Function SendCombined() As String
    Dim rep As String, resp As String, t0 As Single, why As String, sMax As Double, sec As Long
    t0 = Timer
    If Not GetKey() Then SendCombined = "FAIL: no MAPI key.": Exit Function
    ProgReset 1
    If Not CbNewModel(cbF1, why) Then SendCombined = "FAIL: " & why & vbCrLf & "Nothing was written.": Exit Function
    rep = SendAll(True)
    If Left$(rep, 7) = "STOPPED" Or InStr(rep, "FAIL") > 0 Then SendCombined = "Step 1 of 2 (temperature model):" & vbCrLf & rep: Exit Function
    ProgReset 4
    Prog "step 1 of 2: analysis of TU+ and TU-"
    If Not ApiLong("doc/ANAL", "{""Argument"":{}}", resp) Then
        SendCombined = "FAIL: the temperature analysis did not run: " & Left$(resp, 300) & vbCrLf & "The open model holds the temperature stages only."
        Exit Function
    End If
    If Not Api("POST", "doc/SAVE", "{""Argument"":{}}", resp) Then SendCombined = "FAIL: the temperature model could not be saved after its analysis: " & Left$(resp, 300): Exit Function
    Prog "step 1 of 2: read the slips"
    If Not ReadSlips(why, sMax) Then
        SendCombined = "FAIL: the temperature slips could not be read: " & why & vbCrLf & "The open model holds the temperature stages only."
        Exit Function
    End If
    cbPhase = 2
    BuildPayloads
    If Not CbNewModel(cbF2, why) Then SendCombined = "FAIL: " & why & vbCrLf & "The temperature model is saved: " & cbF1: Exit Function
    rep = SendAll(True)
    If Left$(rep, 7) = "STOPPED" Or InStr(rep, "FAIL") > 0 Then SendCombined = "Step 2 of 2 (full model " & cbF2 & "):" & vbCrLf & rep & vbCrLf & "The temperature model is saved: " & cbF1: Exit Function
    sec = CLng(Timer - t0): If sec < 0 Then sec = sec + 86400
    SendCombined = "Combined run, step 1: TU+ / TU- analysed, largest slip " & Format$(sMax * 1000, "0.00") & " mm." & vbCrLf & "Step 2: " & rep & vbCrLf & _
        "Temperature model: " & cbF1 & vbCrLf & "Full model (open now): " & cbF2 & vbCrLf & "Both steps " & sec & " s. Now start the analysis in Civil NX (Perform Analysis); it runs for hours on a long bridge." & _
        IIf(nSp - 1 > CB_PIERS, vbCrLf & "More than " & CB_PIERS & " piers: do not load the results after the analysis. Run this macro again with the live load entry for the small model and choose the full model.", "")
End Function

' slip d0 = (track node - rail node) along the track at the end of TU+ and TU-
Private Function ReadSlips(ByRef why As String, ByRef sMax As Double) As Boolean
    Dim t As Long, i As Long, i0 As Long, i1 As Long, j As Long, v As Long, keys As String, body As String, resp As String, key As String
    Dim d As Object, tb As Object, dsp As Object, a As Variant, h As Variant, r As Variant, k As Variant, u As Variant, w As Variant
    Dim cN As Long, cS As Long, cX As Long, cY As Long, tx As Double, ty As Double, sl As Double
    Const CH As Long = 700
    On Error GoTo Bad
    Set dsp = CreateObject("Scripting.Dictionary")
    ReDim slP(1 To 2, 1 To UBound(rSt, 2)): ReDim slM(1 To 2, 1 To UBound(rSt, 2))
    For t = 1 To nTrk
        For i0 = 1 To rN(t) Step CH
            i1 = i0 + CH - 1: If i1 > rN(t) Then i1 = rN(t)
            keys = ""
            For i = i0 To i1: keys = keys & IIf(keys = "", "", ",") & rNode(t, i) & "," & rGr(t, i): Next i
            body = "{""Argument"":{""TABLE_NAME"":""T"",""TABLE_TYPE"":""DISPLACEMENTG"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""},""STYLES"":{""FORMAT"":""Scientific"",""PLACE"":8}," & _
                """NODE_ELEMS"":{""KEYS"":[" & keys & "]},""OPT_CS"":true,""LOAD_CASE_NAMES"":[""Summation(CS)""],""STAGE_STEP"":[""TU+:001(last)"",""TU-:001(last)""]}}"
            If Not McApi("POST", "post/TABLE", body, resp, 3) Then why = Left$(resp, 300): Exit Function
            Set d = ParseJson(resp)
            If d Is Nothing Then why = "answer not readable: " & Left$(resp, 200): Exit Function
            Set tb = Nothing
            For Each k In d.Keys
                If IsObject(d(k)) Then Set tb = d(k): Exit For
            Next k
            If tb Is Nothing Then why = "no table: " & Left$(resp, 200): Exit Function
            If Not tb.Exists("HEAD") Or Not tb.Exists("DATA") Then why = "empty table: " & Left$(resp, 200): Exit Function
            h = tb("HEAD"): cN = -1: cS = -1: cX = -1: cY = -1
            For j = LBound(h) To UBound(h)
                Select Case UCase$(Trim$(h(j)))
                    Case "NODE": cN = j
                    Case "STAGE": cS = j
                    Case "DX": cX = j
                    Case "DY": cY = j
                End Select
            Next j
            If cN < 0 Or cS < 0 Or cX < 0 Or cY < 0 Then why = "columns Node, Stage, DX, DY not found": Exit Function
            a = tb("DATA")
            For j = LBound(a) To UBound(a)
                r = a(j)
                dsp(CStr(CLng(Val(r(cN)))) & "|" & Trim$(r(cS))) = Array(Val(r(cX)), Val(r(cY)))
            Next j
        Next i0
        For i = 1 To rN(t)
            RailDir t, i, tx, ty
            For v = 0 To 1
                key = "|" & IIf(v = 0, "TU+", "TU-")
                If Not dsp.Exists(rNode(t, i) & key) Or Not dsp.Exists(rGr(t, i) & key) Then why = "no displacement of rail node " & rNode(t, i) & " at " & Mid$(key, 2): Exit Function
                u = dsp(rNode(t, i) & key): w = dsp(rGr(t, i) & key)
                sl = (w(0) - u(0)) * tx + (w(1) - u(1)) * ty
                If v = 0 Then slP(t, i) = sl Else slM(t, i) = sl
                If Abs(sl) > sMax Then sMax = Abs(sl)
            Next v
        Next i
    Next t
    If sMax < 0.000001 Then why = "all slips are zero": Exit Function
    If sMax > 0.2 Then why = "slip of " & Format$(sMax * 1000, "0") & " mm": Exit Function
    slOk = True: ReadSlips = True
    Exit Function
Bad:
    why = Err.Description
End Function

' windows in the order of the stage list: one kind of train after the other (F_BAS, F_SON, ..., each with and without _T), and
' within it pier by pier. Neighbour stages then differ little: 0.1 instead of 1.0 million group switches on 52 spans. The MCT
' import of Civil NX slows down with every switch already read (over 35 min before). The stages are independent, so the
' order changes no result
Private Function CbOrder() As Long()
    Dim o() As Long, cat() As String, seen As Object, a As Variant, i As Long, n As Long, k As Variant
    ReDim o(1 To nWin): ReDim cat(1 To nWin)
    Set seen = CreateObject("Scripting.Dictionary")
    For i = 1 To nWin
        a = Split(wNm(i), "_")                       ' F_BAS_P12_T: all but the place
        If UBound(a) >= 2 Then a(2) = ""
        cat(i) = Join(a, "_")
        seen(cat(i)) = 1
    Next i
    For Each k In seen.Keys
        For i = 1 To nWin
            If cat(i) = k Then n = n + 1: o(n) = i
        Next i
    Next k
    CbOrder = o
End Function

' stage list of the combined run; phase 1 = TU+, TU-, END only
' kinds: 0 braking alone, 1 TU+, 2 TU-, 5 combined with TU+, 6 combined with TU-, 3 END
Private Sub AddStagesCb()
    Dim prevB As Object, prevL As Object, curB As Object, curL As Object, s As String, act As String, nm As String, i As Long, v As Long, id As Long, n As Long, nI As Long, vK As Variant, use As Boolean, ord() As Long, w As Long
    Set prevB = CreateObject("Scripting.Dictionary"): Set prevL = CreateObject("Scripting.Dictionary")
    ord = CbOrder()
    For Each vK In Array(0, 1, 2, 5, 6, 3)
        v = vK
        nI = 1
        If v = 0 Or v >= 5 Then nI = IIf(cbPhase = 1 And Not (cbShort And v = 0), 0, nWin)
        For w = 1 To nI
            i = ord(w)
            use = True
            If v = 0 Then use = wBr(i)
            If use And cbShort And cbPhase = 1 Then use = CbFirst(i)
            If use And cbPhase = 3 And (v = 0 Or v >= 5) Then use = cbSel.Exists(CbName(v, i))
            If use Then
                Set curB = CreateObject("Scripting.Dictionary"): Set curL = CreateObject("Scripting.Dictionary")
                CbGroups v, i, curB, curL
                act = ""
                If id = 0 Then act = """ACT_ELEM"":[{""GRUP_NAME"":""SG_TUM"",""AGE"":0}],"
                act = act & ActJson(curB, prevB, "ACT_BNGR", "BNGR_NAME", "POS", "ORIGINAL", "DACT_BNGR", False)
                act = act & ActJson(curL, prevL, "ACT_LOAD", "LOAD_NAME", "DAY", "FIRST", "DACT_LOAD", True)
                If Right$(act, 1) = "," Then act = Left$(act, Len(act) - 1)
                nm = CbName(v, i)
                id = id + 1: n = n + 1
                s = s & IIf(s = "", "", ",") & QS(CStr(id)) & ":" & StageJ(nm, act)
                If n = 20 Then Add "db/STAG", "{""Assign"":{" & s & "}}": s = "": n = 0
                Set prevB = curB: Set prevL = curL
            End If
        Next w
    Next vK
    If s <> "" Then Add "db/STAG", "{""Assign"":{" & s & "}}"
    cbNStg = id
    If cbPhase = 3 Then
        If id <> cbSel.Count + 3 Then Err.Raise vbObjectError + 65, , IIf(cbShort, "RTI short run: ", "RTI small model: ") & id & " stages were made, " & cbSel.Count + 3 & " expected."
    End If
End Sub

' ============================================================================
'  RTI SMALL MODEL (owner 2026-12-21; docs/decisions/rail.md): bridges with more than CB_PIERS piers. Civil NX solves the
'  full combined run but cannot load its results (2019 stages = 56 GB). This step reads them from the solver's own file
'  <model>_Construction Stage.nfxp, finds the governing stages and builds and solves a new model with only these stages.
'  Same bridge, springs and loads. The values follow MIDAS_RTI: along the track, abutment ends included. They go into
'  <small model>_TAM.txt; MIDAS_RTI compares its own values with them and stops when they differ.
'  The file layout is not documented by MIDAS (decoded and proved 2026-12-21, docs/plans/rti-combined-test-plan.md):
'  every marker, table code, count and id list is checked, any surprise stops the macro.
' ============================================================================
Private Function CbAskFull() As String
    Dim v As Variant, p As String
    p = "Small model: choose the solved full model of the combined run (.mcb)"
    v = "?"
    On Error Resume Next      ' as in CbAskFolder
    v = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PANEL.UiFile", p, "*.mcb", ThisWorkbook.Path, "", False)
    If Err.Number <> 0 Or VarType(v) <> vbString Then v = "?"
    On Error GoTo 0
    If v = "?" Then
        v = ""
        With Application.FileDialog(3)      ' file picker
            .Title = p
            .AllowMultiSelect = False
            .Filters.Clear
            .Filters.Add "Civil NX", "*.mcb"
            .InitialFileName = ThisWorkbook.Path & "\"
            If .Show = -1 Then v = .SelectedItems(1)
        End With
    End If
    CbAskFull = v
End Function

' cbNf = result file of the full model, cbF2 = the small model (new name, no file is overwritten)
Private Sub CbSmallFiles(ByVal full As String)
    Const NF_END As String = "_Construction Stage.nfxp"
    Dim fso As Object, b As String, n As Long
    Set fso = CreateObject("Scripting.FileSystemObject")
    full = Replace(full, "/", "\")
    If LCase$(Right$(full, Len(NF_END))) = LCase$(NF_END) Then
        b = Left$(full, Len(full) - Len(NF_END))
    ElseIf LCase$(Right$(full, 4)) = ".mcb" Then
        b = Left$(full, Len(full) - 4)
    Else
        Err.Raise vbObjectError + 65, , "RTI small model: choose the .mcb file of the solved full model."
    End If
    cbNf = b & NF_END
    If Not fso.FileExists(cbNf) Then Err.Raise vbObjectError + 65, , "RTI small model: no result file " & cbNf & ". Solve the full model first; its result files must stay beside it."
    n = 1
    Do
        cbF2 = b & "_KUCUK" & IIf(n = 1, "", "_" & n) & ".mcb"
        If Not fso.FileExists(cbF2) Then Exit Do
        n = n + 1
    Loop
End Sub

' ---- reader of the result file (over 2 GB: Windows file calls; an offset is a Double, passed as Currency) ----
Private Sub NfOpen(ByVal f As String)
    Dim c As Currency
    nfH = NfCreate(StrPtr(f), &H80000000, 3, 0, 3, 0, 0)      ' read only, others may read and write
    If nfH = -1 Then nfH = 0: Err.Raise vbObjectError + 66, , "The result file cannot be opened: " & f
    If NfGetSize(nfH, c) = 0 Then Err.Raise vbObjectError + 66, , "The size of the result file cannot be read."
    nfLen = Int(CDbl(c) * 10000# + 0.5)
End Sub

Private Sub NfClose()
    If nfH <> 0 Then NfCloseH nfH
    nfH = 0
End Sub

Private Sub NfSeek(ByVal pos As Double, ByVal n As Double)
    Dim c As Currency, r As Currency
    If pos < 0 Or pos + n > nfLen Then Err.Raise vbObjectError + 66, , "The result file is cut short (analysis not finished?)."
    c = CCur(pos / 10000#)
    If NfSetPos(nfH, c, r, 0) = 0 Or r <> c Then Err.Raise vbObjectError + 66, , "The result file cannot be read at " & Format$(pos, "0") & "."
End Sub

Private Sub NfBytes(ByVal pos As Double, ByVal n As Long, b() As Byte)
    Dim got As Long
    NfSeek pos, n
    ReDim b(0 To n - 1)
    If NfRead(nfH, b(0), n, got, 0) = 0 Or got <> n Then Err.Raise vbObjectError + 66, , "The result file cannot be read at " & Format$(pos, "0") & "."
End Sub

Private Sub NfLongs(ByVal pos As Double, ByVal n As Long, a() As Long)
    Dim got As Long
    NfSeek pos, 4# * n
    ReDim a(0 To n - 1)
    If NfRead(nfH, a(0), 4 * n, got, 0) = 0 Or got <> 4 * n Then Err.Raise vbObjectError + 66, , "The result file cannot be read at " & Format$(pos, "0") & "."
End Sub

Private Sub NfSingles(ByVal pos As Double, ByVal n As Long, a() As Single)
    Dim got As Long
    NfSeek pos, 4# * n
    ReDim a(0 To n - 1)
    If NfRead(nfH, a(0), 4 * n, got, 0) = 0 Or got <> 4 * n Then Err.Raise vbObjectError + 66, , "The result file cannot be read at " & Format$(pos, "0") & "."
End Sub

' byte string of int32 values, for InStrB
Private Function NfPat(ParamArray v() As Variant) As String
    Dim b() As Byte, i As Long, x As Long
    ReDim b(0 To 4 * UBound(v) + 3)
    For i = 0 To UBound(v)
        x = v(i)
        b(4 * i) = x And 255: b(4 * i + 1) = (x \ 256) And 255: b(4 * i + 2) = (x \ 65536) And 255: b(4 * i + 3) = (x \ 16777216) And 255
    Next i
    NfPat = b
End Function

Private Function NfTxt(ByVal s As String) As String
    Dim i As Long, o As String
    For i = 1 To Len(s): o = o & ChrB$(Asc(Mid$(s, i, 1))): Next i
    NfTxt = o
End Function

' unsigned little-endian number of n bytes
Private Function NfNum(b() As Byte, ByVal at As Long, ByVal n As Long) As Double
    Dim i As Long, v As Double
    For i = n - 1 To 0 Step -1: v = v * 256# + b(at + i): Next i
    NfNum = v
End Function

' stages of the file: name and start; o(n + 1) = end of the last one. The envelope MinMax is not a stage
Private Sub NfIndex(nm() As String, o() As Double, ByRef n As Long)
    Dim b() As Byte, s As String, m As String, p As Long, q As Long, i As Long, a As Double, nxt As Double, k As Long, t As String
    m = NfPat(10017, 0): n = 0
    ReDim nm(1 To 256): ReDim o(1 To 257)
    k = 400: If k > nfLen Then k = CLng(nfLen)
    NfBytes 0, k, b: s = b: p = InStrB(1, s, m, vbBinaryCompare)
    If p = 0 Then Err.Raise vbObjectError + 66, , "The result file has another layout (no stage marker)."
    a = p - 1
    Do
        k = 400: If a + k > nfLen Then k = CLng(nfLen - a)
        If k < 16 Then Err.Raise vbObjectError + 66, , "The result file is cut short (analysis not finished?)."
        NfBytes a, k, b: s = b
        If InStrB(1, s, m, vbBinaryCompare) <> 1 Then Err.Raise vbObjectError + 66, , "The result file has another layout (stage marker)."
        nxt = NfNum(b, 8, 8)
        If nxt <= a Then Exit Do
        p = InStrB(1, s, NfTxt("LD["), vbBinaryCompare): q = 0
        If p > 0 Then q = InStrB(p, s, NfTxt("]"), vbBinaryCompare)
        If q = 0 Then Err.Raise vbObjectError + 66, , "The result file has another layout (stage name)."
        t = ""
        For i = p + 2 To q - 2: t = t & Chr$(b(i)): Next i
        t = Replace(t, "(Step-1)", "")
        If t = "MinMax" Then Exit Do
        n = n + 1
        If n > UBound(nm) Then ReDim Preserve nm(1 To 2 * n): ReDim Preserve o(1 To 2 * n + 1)
        nm(n) = t: o(n) = a
        k = 136: If nxt - 64 + k > nfLen Then k = CLng(nfLen - nxt + 64)
        If k < 16 Then Err.Raise vbObjectError + 66, , "The result file is cut short (analysis not finished?)."
        NfBytes nxt - 64, k, b: s = b: p = InStrB(1, s, m, vbBinaryCompare)
        If p = 0 Then Err.Raise vbObjectError + 66, , "The result file has another layout (next stage)."
        a = nxt - 64 + p - 1
        o(n + 1) = a
    Loop
    If n = 0 Then Err.Raise vbObjectError + 66, , "The result file has no stage."
End Sub

' start of the first (= Summation) table of a code in the stage from o to e; cnt = rows (0 = not known yet), rel = its place
' in the stage before, looked at first
Private Function NfTable(ByVal o As Double, ByVal e As Double, ByVal code As Long, ByVal nc As Long, ByVal nv As Long, ByRef cnt As Long, ByRef rel As Double) As Double
    Const W As Long = 65536
    Dim b() As Byte, s As String, p As Long, a As Double, k As Double, c As Double, m As String
    If cnt > 0 Then
        m = NfPat(10047, cnt, nc, nv, code)
        a = o + rel - W: If a < o Then a = o
        k = 2 * W: If a + k > e Then k = e - a
        If k > 20 Then
            NfBytes a, CLng(k), b: s = b
            p = InStrB(1, s, m, vbBinaryCompare)
            If p > 0 Then rel = a + p - 1 - o: NfTable = a + p - 1: Exit Function
        End If
    Else
        m = NfPat(10047)
    End If
    k = 12000000: If o + k > e Then k = e - o
    NfBytes o, CLng(k), b: s = b
    p = 1
    Do
        p = InStrB(p, s, m, vbBinaryCompare)
        If p = 0 Or p + 19 > k Then Err.Raise vbObjectError + 66, , "The result file has no table " & code & " where it is expected (another version of Civil NX?)."
        c = NfNum(b, p + 3, 4)
        If c > 0 And c < 1000000 And NfNum(b, p + 7, 4) = nc And NfNum(b, p + 11, 4) = nv And NfNum(b, p + 15, 4) = code Then Exit Do
        p = p + 1
    Loop
    cnt = CLng(c): rel = p - 1: NfTable = o + p - 1
End Function

' stage names and kinds of the full combined model, in its order (AddStagesCb)
Private Sub CbStageList(ex() As String, kd() As Long, ByRef n As Long)
    Dim ord() As Long, vK As Variant, w As Long, v As Long
    ord = CbOrder(): n = 0
    ReDim ex(1 To 3 * nWin + 3): ReDim kd(1 To 3 * nWin + 3)
    For Each vK In Array(0, 1, 2, 5, 6, 3)
        v = vK
        If v = 0 Or v >= 5 Then
            For w = 1 To nWin
                If cbShort Then
                    If v = 0 And CbFirst(ord(w)) Then n = n + 1: ex(n) = CbName(v, ord(w)): kd(n) = v
                ElseIf v >= 5 Or wBr(ord(w)) Then
                    n = n + 1: ex(n) = CbName(v, ord(w)): kd(n) = v
                End If
            Next w
        Else
            n = n + 1: ex(n) = CbName(v, 0): kd(n) = v
        End If
    Next vK
End Sub

Private Function CbName(ByVal kind As Long, ByVal i As Long) As String
    Select Case kind
        Case 0: CbName = wNm(i)
        Case 1: CbName = "TU+"
        Case 2: CbName = "TU-"
        Case 3: CbName = "END"
        Case 5: CbName = wNm(i) & "_TP"
        Case 6: CbName = wNm(i) & "_TM"
    End Select
End Function

' governing value of quantity q so far: 1 / 2 largest / smallest rail stress, 3 dB, 4 dV, 5 du, 6 dabs (braking alone),
' 7 / 8 dV, dH of the combined stages (information only)
Private Sub CbTop(ByVal q As Long, ByVal v As Double, ByVal st As String, ByVal place As String)
    If gvS(q) <> "" Then
        If q = 2 Then
            If v >= gvV(q) Then Exit Sub
        ElseIf v <= gvV(q) Then
            Exit Sub
        End If
    End If
    gvV(q) = v: gvS(q) = st: gvP(q) = place
End Sub

' reads every stage of the full run: governing stages (cbSel), slips of TU+ / TU- (slP, slM), record text (cbRec)
Private Sub CbReadFull()
    Dim nm() As String, o() As Double, nSt As Long, ex() As String, kd() As Long, nEx As Long, i As Long, j As Long, k As Long, t As Long, q As Long, e As Long, f As Long, r As Long
    Dim idU() As Long, idS() As Long, id() As Long, u() As Single, x() As Single, cU As Long, cS As Long, rU As Double, rS As Double, a As Double, ixU As Object, ixS As Object
    Dim rowE() As Long, eA As Long, eB As Long, dx() As Double, dy() As Double, l As Double, d As Double, bd As Double, n1 As Long, n2 As Long
    Dim axL() As Long, axR() As Long, axX() As Double, axY() As Double, pR() As Long, pT() As Long, pN() As Long, np As Long
    Dim v As Double, vL As Double, vR As Double, z As Double, hi As Double, lo As Double, iH As Long, iL As Long, bv As Double, bi As Long, txt As String
    Dim ps() As Long, g As Long, bS() As Single
    If askUser And Not cbShort And nSp - 1 <= CB_PIERS Then Err.Raise vbObjectError + 65, , "RTI small model: this bridge has " & nSp - 1 & " piers. Up to " & CB_PIERS & " piers the full model is read directly: open it and run 'RTI sonuclari'."
    On Error GoTo Bad
    For q = 1 To 8: gvV(q) = 0: gvS(q) = "": gvP(q) = "": Next q
    Application.StatusBar = "MIDAS_KOPRU: reading the stage list of the full run..."
    NfOpen cbNf
    NfIndex nm, o, nSt
    CbStageList ex, kd, nEx
    ReDim ps(1 To nEx)
    For i = 1 To nEx: ps(i) = i: Next i
    If cbShort And cbDry Then
        ' dry run on a solved model with more stages (a full run): the needed ones are looked up by name
        Set ixU = CreateObject("Scripting.Dictionary")
        For i = 1 To nSt: ixU(nm(i)) = i: Next i
        For i = 1 To nEx
            If Not ixU.Exists(ex(i)) Then Err.Raise vbObjectError + 65, , "RTI short run: stage " & ex(i) & " is not in " & cbNf & "."
            ps(i) = ixU(ex(i))
        Next i
        nSt = nEx
    Else
    For i = 1 To IIf(nSt < nEx, nSt, nEx)
        If nm(i) <> ex(i) Then Err.Raise vbObjectError + 65, , "The full model does not belong to these inputs: stage " & i & " is " & nm(i) & " in its results, " & ex(i) & " from this workbook."
    Next i
    If nSt <> nEx Then Err.Raise vbObjectError + 65, , "The full model has " & nSt & " solved stages, this workbook gives " & nEx & " (other inputs, or the analysis did not finish)."
    End If
    If cbShort Then ReDim bS(1 To 2 * reCnt, 1 To nEx)

    ' rail directions (sum of the unit vectors of the rail elements at a node), as MIDAS_RTI
    ReDim dx(1 To xNo): ReDim dy(1 To xNo)
    For e = 1 To reCnt
        n1 = rE1(e) - NUM_LIMIT + 1: n2 = rE2(e) - NUM_LIMIT + 1
        l = Sqr((xX(n2) - xX(n1)) ^ 2 + (xY(n2) - xY(n1)) ^ 2)
        For j = 1 To 2
            k = IIf(j = 1, n1, n2)
            dx(k) = dx(k) + (xX(n2) - xX(n1)) / l: dy(k) = dy(k) + (xY(n2) - xY(n1)) / l
        Next j
    Next e
    For k = 1 To xNo
        l = Sqr(dx(k) ^ 2 + dy(k) ^ 2)
        If l > 0 Then dx(k) = dx(k) / l: dy(k) = dy(k) / l
    Next k

    ' first stage: the two tables and their number lists
    a = NfTable(o(1), o(2), 101, 8, 8, cU, rU): NfLongs a - 4# * cU, cU, idU
    a = NfTable(o(1), o(2), 142101, 16, 144, cS, rS): NfLongs a - 4# * cS, cS, idS
    Set ixU = CreateObject("Scripting.Dictionary"): Set ixS = CreateObject("Scripting.Dictionary")
    For i = 0 To cU - 1: ixU(idU(i)) = i: Next i
    For i = 0 To cS - 1: ixS(idS(i)) = i: Next i
    If ixU.Count <> cU Or ixS.Count <> cS Then Err.Raise vbObjectError + 66, , "The result file has another layout (number lists)."
    If cS <> eCnt + reCnt Then Err.Raise vbObjectError + 65, , "The full model has " & cS & " beam elements, this workbook gives " & eCnt + reCnt & "."
    ReDim rowE(1 To reCnt): eA = cS: eB = 0
    For e = 1 To reCnt
        If Not ixS.Exists(NUM_LIMIT + e - 1) Then Err.Raise vbObjectError + 65, , "Rail element " & NUM_LIMIT + e - 1 & " is not in the results of the full model."
        rowE(e) = ixS(NUM_LIMIT + e - 1)
        If rowE(e) < eA Then eA = rowE(e)
        If rowE(e) > eB Then eB = rowE(e)
    Next e
    ' deck ends of every axis; their direction = the nearest rail node of track 1, as MIDAS_RTI
    ReDim axL(0 To nSp): ReDim axR(0 To nSp): ReDim axX(0 To nSp): ReDim axY(0 To nSp)
    For k = 0 To nSp
        axL(k) = -1: axR(k) = -1
        If k >= 1 Then axL(k) = CbRow(ixU, eN2(dkB(k)))
        If k < nSp Then axR(k) = CbRow(ixU, eN1(dkA(k + 1)))
        If k >= 1 Then n1 = eN2(dkB(k)) Else n1 = eN1(dkA(1))
        bd = 1E+30
        For i = 1 To rN(1)
            j = rNode(1, i) - NUM_LIMIT + 1
            d = (xX(j) - nX(n1)) ^ 2 + (xY(j) - nY(n1)) ^ 2
            If d < bd Then bd = d: axX(k) = dx(j): axY(k) = dy(j)
        Next i
    Next k
    ReDim pR(1 To xNo): ReDim pT(1 To xNo): ReDim pN(1 To xNo)
    For t = 1 To nTrk
        For i = 1 To rN(t)
            np = np + 1: pN(np) = rNode(t, i): pR(np) = CbRow(ixU, rNode(t, i)): pT(np) = CbRow(ixU, rGr(t, i))
        Next i
    Next t
    ReDim slP(1 To 2, 1 To UBound(rSt, 2)): ReDim slM(1 To 2, 1 To UBound(rSt, 2))

    For f = 1 To nSt
        If f Mod 25 = 1 Then
            Application.StatusBar = "MIDAS_KOPRU: reading the full run, stage " & f & " / " & nSt & "..."
            If Not cbDry Then UiProgress 100# * (f - 1) / nSt, "read the full run: stage " & f & " / " & nSt
            DoEvents
        End If
        g = ps(f)
        a = NfTable(o(g), o(g + 1), 101, 8, 8, cU, rU)
        NfLongs a - 4# * cU, cU, id
        For i = 0 To cU - 1
            If id(i) <> idU(i) Then Err.Raise vbObjectError + 66, , "Stage " & nm(g) & ": the result file has another node list."
        Next i
        NfSingles a + 16 + 4 * 8, 8 * cU, u
        If kd(f) >= 5 Or (cbShort And kd(f) <= 2) Then
            a = NfTable(o(g), o(g + 1), 142101, 16, 144, cS, rS)
            NfLongs a - 4# * cS, cS, id
            For i = 0 To cS - 1
                If id(i) <> idS(i) Then Err.Raise vbObjectError + 66, , "Stage " & nm(g) & ": the result file has another element list."
            Next i
            NfSingles a + 16 + 4 * 144 + 4# * 144 * eA, 144 * (eB - eA + 1), x
            If cbShort Then
                For e = 1 To reCnt
                    r = 144 * (rowE(e) - eA)
                    bS(2 * e - 1, f) = x(r): bS(2 * e, f) = x(r + 128)
                Next e
            End If
        End If
        If kd(f) >= 5 Then
            hi = -1E+30: lo = 1E+30
            For e = 1 To reCnt
                r = 144 * (rowE(e) - eA)
                For j = 0 To 1
                    v = x(r + 128 * j)                  ' Sax at end I and end J, N/m2
                    If v > hi Then hi = v: iH = 2 * e + j
                    If v < lo Then lo = v: iL = 2 * e + j
                Next j
            Next e
            CbTop 1, hi / 1000000#, nm(g), "eleman " & NUM_LIMIT + iH \ 2 - 1 & IIf(iH Mod 2 = 0, " I", " J")
            CbTop 2, lo / 1000000#, nm(g), "eleman " & NUM_LIMIT + iL \ 2 - 1 & IIf(iL Mod 2 = 0, " I", " J")
        ElseIf kd(f) = 1 Or kd(f) = 2 Then
            r = 0
            For t = 1 To nTrk
                For i = 1 To rN(t)
                    r = r + 1
                    RailDir t, i, vL, vR
                    v = (CDbl(u(8 * pT(r) + 1)) - u(8 * pR(r) + 1)) * vL + (CDbl(u(8 * pT(r) + 2)) - u(8 * pR(r) + 2)) * vR
                    If kd(f) = 1 Then slP(t, i) = v Else slM(t, i) = v
                    If Abs(v) > 0.2 Then Err.Raise vbObjectError + 65, , "Slip of " & Format$(v * 1000, "0") & " mm at rail node " & rNode(t, i) & " in " & nm(g) & "."
                Next i
            Next t
        End If
        If kd(f) = 0 Or kd(f) >= 5 Then
            For k = 0 To nSp
                vL = 0: vR = 0: z = 0
                If axL(k) >= 0 Then r = 8 * axL(k): vL = u(r + 1) * axX(k) + u(r + 2) * axY(k): z = u(r + 3)
                If axR(k) >= 0 Then r = 8 * axR(k): vR = u(r + 1) * axX(k) + u(r + 2) * axY(k): z = z - u(r + 3)
                If kd(f) = 0 Then
                    CbTop 3, Abs(vL - vR) * 1000#, nm(g), "Aks " & AxisLabel(k)
                    CbTop 4, Abs(z) * 1000#, nm(g), "Aks " & AxisLabel(k)
                    CbTop 6, IIf(Abs(vL) > Abs(vR), Abs(vL), Abs(vR)) * 1000#, nm(g), "Aks " & AxisLabel(k)
                Else
                    CbTop 7, Abs(z) * 1000#, nm(g), "Aks " & AxisLabel(k)
                    CbTop 8, Abs(vL - vR) * 1000#, nm(g), "Aks " & AxisLabel(k)
                End If
            Next k
        End If
        If kd(f) = 0 Then
            bv = -1
            For i = 1 To np
                j = pN(i) - NUM_LIMIT + 1
                v = Abs((CDbl(u(8 * pR(i) + 1)) - u(8 * pT(i) + 1)) * dx(j) + (CDbl(u(8 * pR(i) + 2)) - u(8 * pT(i) + 2)) * dy(j))
                If v > bv Then bv = v: bi = pN(i)
            Next i
            CbTop 5, bv * 1000#, nm(g), "ray dugumu " & bi
        End If
    Next f
    NfClose
    slOk = True
    Set cbSel = CreateObject("Scripting.Dictionary")
    If cbShort Then CbRank ex, kd, nEx, bS: Application.StatusBar = False: Exit Sub
    j = 0: k = 0
    For i = 1 To nEx
        If kd(i) = 0 Then j = j + 1
        If kd(i) >= 5 Then k = k + 1
    Next i
    cbRec = "RTI_TAM_COZUM|1" & vbCrLf & "FILE|" & cbNf & vbCrLf & "SIZE|" & Format$(nfLen, "0") & vbCrLf & "STAGES|" & nSt & "|" & j & "|" & k & vbCrLf
    For q = 1 To 8
        If gvS(q) = "" Then Err.Raise vbObjectError + 65, , "The full run gave no value for " & Split(GV_KEYS, ",")(q - 1) & "."
        cbRec = cbRec & Split(GV_KEYS, ",")(q - 1) & "|" & Trim$(Str$(Round(gvV(q), 5))) & "|" & gvS(q) & "|" & gvP(q) & vbCrLf
        ' du and dabs are checked on ballasted track only
        If Not (slabTrk And (q = 5 Or q = 6)) Then cbSel(gvS(q)) = 1
    Next q
    Application.StatusBar = False
    Exit Sub
Bad:
    txt = Err.Description: k = Err.Number
    NfClose
    Application.StatusBar = False
    Err.Raise k, , txt
End Sub

' ============================================================================
'  RTI SHORT RANKED RUN (owner 2026-12-22; docs/plans/rti-combined-test-plan.md 'Plan: short ranked run'). One track.
'  First model: TU+, TU- and braking alone with the train at the axes (rear at A1 to the last pier, front at P1 to A2),
'  running +. The same train turned round gives the same values with the sign changed (CbMirror). Every position, both
'  directions, is ranked by a sum per rail element end: braking alone + TU- (largest = tension list), braking alone + TU+
'  (smallest = compression list). The sums only choose; the rail stress of the sheet comes from the combined stages of
'  the second model: the first CB_TOP of each list, the acceleration positions of CbAccel, braking alone with the largest
'  dB and dV (ballast: also du, dabs), TU+, TU-, END and the LM71 moving load.
' ============================================================================
' braking stage of the first model: a pier or abutment position; both directions only when the mirror does not hold
Private Function CbFirst(ByVal i As Long) As Boolean
    Dim a As Variant
    If Not wBr(i) Then Exit Function
    a = Split(wNm(i), "_")
    If UBound(a) <> 2 Then Exit Function
    CbFirst = (Left$(a(2), 1) <> "S") And (a(0) = "F" Or Not cbMir)
End Function

' True when every part acts the same both ways: bearings linear (GEN), bases fixed, track springs symmetrical (MlfcJson).
' Any other link (gap, hook, compression or tension only) = both directions are solved
Private Function CbMirror() As Boolean
    Dim n As Long, g As Long
    n = (Len(elnkJson) - Len(Replace(elnkJson, """LINK"":", ""))) \ 7
    g = (Len(elnkJson) - Len(Replace(elnkJson, """LINK"":""GEN""", ""))) \ 12
    CbMirror = (n > 0 And n = g)
End Function

' the same train place turned round, found by its place and not by its name (F_SON_x is B_BAS_x, F_BAS_x is B_SON_x)
Private Function CbTurned(ByVal i As Long) As Long
    Dim j As Long
    For j = 1 To nWin
        If wBr(j) And wS(j) = -wS(i) And Abs(wA(j) - wA(i)) < 0.002 And Abs(wB(j) - wB(i)) < 0.002 Then CbTurned = j: Exit Function
    Next j
    Err.Raise vbObjectError + 67, , "RTI short run: no turned position of " & wNm(i) & "."
End Function

' ranking: cbSel = train stages of the second model, cbRec = record for MIDAS_RTI, cbTxt = text of the report
Private Sub CbRank(ex() As String, kd() As Long, ByVal nEx As Long, bS() As Single)
    Dim f As Long, s As Long, j As Long, k As Long, n As Long, tp As Long, tm As Long, q As Long, c As Long, sg As Double, v As Double
    Dim cn() As String, vT() As Double, vC() As Double, oT() As Long, oC() As Long, wIx As Object, nA As Long, nB As Long
    For f = 1 To nEx
        If kd(f) = 1 Then tp = f
        If kd(f) = 2 Then tm = f
    Next f
    Set wIx = CreateObject("Scripting.Dictionary")
    For f = 1 To nWin: wIx(wNm(f)) = f: Next f
    ReDim cn(1 To 2 * nEx): ReDim vT(1 To 2 * nEx): ReDim vC(1 To 2 * nEx)
    For f = 1 To nEx
        If kd(f) = 0 Then
            nB = nB + 1
            For s = 1 To IIf(cbMir, 2, 1)
                n = n + 1: sg = IIf(s = 1, 1, -1)
                If s = 1 Then cn(n) = ex(f) Else cn(n) = wNm(CbTurned(wIx(ex(f))))
                vT(n) = -1E+30: vC(n) = 1E+30
                For j = 1 To 2 * reCnt
                    v = sg * bS(j, f)
                    If v + bS(j, tm) > vT(n) Then vT(n) = v + bS(j, tm)
                    If v + bS(j, tp) < vC(n) Then vC(n) = v + bS(j, tp)
                Next j
                vT(n) = vT(n) / 1000000#: vC(n) = vC(n) / 1000000#
            Next s
        End If
    Next f
    If n = 0 Then Err.Raise vbObjectError + 67, , "RTI short run: no braking stage to rank."
    CbSort vT, n, True, oT
    CbSort vC, n, False, oC
    For k = 1 To IIf(n < CB_TOP, n, CB_TOP)
        cbSel(cn(oT(k)) & "_TM") = 1: cbSel(cn(oC(k)) & "_TP") = 1
    Next k
    c = cbSel.Count
    CbAccel cn, oT, oC, n, wIx
    nA = cbSel.Count - c
    cbRec = ""
    For q = 3 To 6
        If gvS(q) = "" Then Err.Raise vbObjectError + 65, , "The ranking model gave no value for " & Split(GV_KEYS, ",")(q - 1) & "."
        cbRec = cbRec & Split(GV_KEYS, ",")(q - 1) & "|" & Trim$(Str$(Round(gvV(q), 5))) & "|" & gvS(q) & "|" & gvP(q) & vbCrLf
        If Not (slabTrk And q >= 5) Then cbSel(gvS(q)) = 1
    Next q
    cbRec = "RTI_KISA_COZUM|1" & vbCrLf & "FILE|" & cbNf & vbCrLf & "SIZE|" & Format$(nfLen, "0") & vbCrLf & "STAGES|" & nB & "|" & n & "|" & nA & vbCrLf & "N|" & CB_TOP & vbCrLf & cbRec
    For s = 1 To 2
        k = IIf(s = 1, tp, tm): v = -1E+30: sg = 1E+30
        For j = 1 To 2 * reCnt
            If bS(j, k) > v Then v = bS(j, k)
            If bS(j, k) < sg Then sg = bS(j, k)
        Next j
        cbRec = cbRec & IIf(s = 1, "TUP|", "TUN|") & Trim$(Str$(Round(v / 1000000#, 4))) & "|" & Trim$(Str$(Round(sg / 1000000#, 4))) & vbCrLf
    Next s
    For k = 1 To n: cbRec = cbRec & "T:" & cn(oT(k)) & "|" & k & "|" & Trim$(Str$(Round(vT(oT(k)), 3))) & vbCrLf: Next k
    For k = 1 To n: cbRec = cbRec & "C:" & cn(oC(k)) & "|" & k & "|" & Trim$(Str$(Round(vC(oC(k)), 3))) & vbCrLf: Next k
    cbTxt = "  " & nB & " braking stages " & IIf(cbMir, "in one direction, the other one by its mirror", "in both directions") & ": " & n & " positions ranked, " & c & " combined braking and " & nA & " acceleration stages chosen." & vbCrLf & _
        "  Tension list, first: " & cn(oT(1)) & " (sum " & Format$(vT(oT(1)), "0.0") & " N/mm2); compression list, first: " & cn(oC(1)) & " (sum " & Format$(vC(oC(1)), "0.0") & " N/mm2). The sums only rank, they are no results." & vbCrLf & _
        "  Braking alone: dB " & Format$(gvV(3), "0.000") & " mm (" & gvS(3) & ", " & gvP(3) & "), dV " & Format$(gvV(4), "0.000") & " mm (" & gvS(4) & ", " & gvP(4) & ")." & vbCrLf
End Sub

' order of v(1..n), largest or smallest first; equal values keep their order
Private Sub CbSort(v() As Double, ByVal n As Long, ByVal big As Boolean, o() As Long)
    Dim i As Long, j As Long, k As Long
    ReDim o(1 To n)
    For i = 1 To n
        k = i: j = i - 1
        Do While j >= 1
            If big Then
                If v(o(j)) >= v(k) Then Exit Do
            Else
                If v(o(j)) <= v(k) Then Exit Do
            End If
            o(j + 1) = o(j): j = j - 1
        Loop
        o(j + 1) = k
    Next i
End Sub

' acceleration + LM71 + temperature, positions by rule (24 stages; checked on the 768 saved ones: both extremes found):
' a) the train enters the bridge, its head (the traction) on the first CB_ENDS positions from that end, TU+ and TU-;
' b) head on the pier of the first position of each direction in each list, both directions, TU- (tension) / TU+ (compression).
' In the _T positions of one track the traction lies under the head: B_SON_x_T / F_SON_x_T = head at x (BuildTrainLoads)
Private Sub CbAccel(cn() As String, oT() As Long, oC() As Long, ByVal n As Long, wIx As Object)
    Dim k As Long, a As Long, d As Variant, e As Variant, l As Long, j As Long, nm As String
    For k = 1 To CB_ENDS
        For a = 1 To 2
            If k < 2 * nSp Then
                nm = IIf(a = 1, "B_SON_" & PosLabel(k), "F_SON_" & PosLabel(2 * nSp - k)) & "_T"
                If wIx.Exists(nm) Then cbSel(nm & "_TP") = 1: cbSel(nm & "_TM") = 1
            End If
        Next a
    Next k
    For l = 1 To 2
        For Each d In Array("F", "B")
            For k = 1 To n
                If l = 1 Then j = oT(k) Else j = oC(k)
                If Left$(cn(j), 1) = d Then Exit For
            Next k
            If k <= n Then
                For Each e In Array("F", "B")
                    nm = e & "_SON_" & Mid$(cn(j), 7) & "_T"
                    If wIx.Exists(nm) Then cbSel(nm & IIf(l = 1, "_TM", "_TP")) = 1
                Next e
            End If
        Next d
    Next l
End Sub

' the solver's log of a model: written after t0, every one of its nSt stages solved to 100 % and converged, no warning;
' "" = in order. doc/ANAL can answer 200 when the analysis failed, and 502 while it still runs: the log decides
Private Function CbLog(ByVal mcb As String, ByVal nSt As Long, ByVal t0 As Date, ByVal waitH As Double) As String
    Dim f As String, s As String, a As Variant, ln As Variant, i As Long, n As Long, last As String, p As Long, nm As String, h As Integer, tw As Date, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    f = Left$(mcb, Len(mcb) - 4) & "_Construction Stage.log"
    tw = Now
    Do
        s = ""
        If fso.FileExists(f) Then
            If fso.GetFile(f).DateLastModified >= t0 - 2 / 86400 Then
                h = FreeFile
                Open f For Binary Access Read Shared As #h
                If LOF(h) > 0 Then s = Space$(LOF(h)): Get #h, 1, s
                Close #h
            End If
        End If
        If InStr(s, "TOTAL WARNINGS :") > 0 Or InStr(s, "TERMINATE ANALYSIS") > 0 Then Exit Do
        If (Now - tw) * 24 > waitH Then Exit Do
        Application.StatusBar = "MIDAS_KOPRU: waiting for the end of the analysis, " & Format$((Now - tw) * 1440, "0") & " min..."
        DoEvents
        Application.Wait Now + TimeSerial(0, 0, 10)
    Loop
    If s = "" Then CbLog = "no log of this analysis (" & f & ")": Exit Function
    If InStr(s, "TERMINATE ANALYSIS") > 0 Then CbLog = "the analysis stopped (" & f & ")": Exit Function
    a = Split(Replace(s, vbCr, ""), "PERFORMING ANALYSIS TYPE=[StageNonlinearStatic] LABEL=[")
    n = UBound(a)
    If n <> nSt Then CbLog = n & " of " & nSt & " stages are in the log " & f: Exit Function
    For i = 1 To n
        nm = Left$(a(i), InStr(a(i), "]") - 1): last = ""
        For Each ln In Split(a(i), vbLf)
            If Left$(ln, 10) = "INCREMENT=" Then last = ln
        Next ln
        If InStr(last, "(100.00%)") = 0 Or Right$(RTrim$(last), 9) <> "CONVERGED" Or InStr(1, last, "NOT", vbTextCompare) > 0 Then CbLog = "stage " & nm & " did not converge (" & f & ")": Exit Function
        If InStr(a(i), "ANALYSIS COMPLETED") = 0 Then CbLog = "stage " & nm & " was not completed (" & f & ")": Exit Function
    Next i
    p = InStr(s, "TOTAL WARNINGS :")
    If p = 0 Then CbLog = "the log " & f & " has no end (the analysis stopped)": Exit Function
    If Val(Mid$(s, p + 16)) <> 0 Then CbLog = Trim$(Split(Mid$(s, p), vbLf)(0)) & " in " & f
End Function

' analysis of the open model mcb and its save; "" = solved, every stage converged
Private Function CbSolve(ByVal mcb As String) As String
    Dim resp As String, ok As Boolean, st As Long, t0 As Date, why As String
    t0 = Now
    ok = ApiLong("doc/ANAL", "{""Argument"":{}}", resp)
    st = McStatus()
    ' 0 / 500 / 503: the relay gave up, the solver may still run; any other refusal is final
    If Not ok And st <> 0 And st <> 500 And st <> 503 Then CbSolve = "the analysis did not run: " & Left$(resp, 300): Exit Function
    why = CbLog(mcb, cbNStg, t0, IIf(ok, 0.02, 1))
    If why <> "" Then CbSolve = why & IIf(ok, "", "; Civil NX answered: " & Left$(resp, 200)): Exit Function
    If Not Api("POST", "doc/SAVE", "{""Argument"":{}}", resp) Then CbSolve = "solved, but not saved: " & Left$(resp, 300)
End Function

' first model -> analysis -> ranking -> second model -> analysis; both are saved, the second one stays open and solved
Private Function SendShort() As String
    Dim rep As String, t0 As Date, t1 As Date, why As String, rf As String, sMax As Double, aP() As Double, aM() As Double, i As Long
    t0 = Now
    If Not GetKey() Then SendShort = "FAIL: no MAPI key.": Exit Function
    ProgReset 1
    If Not CbNewModel(cbF1, why) Then SendShort = "FAIL: " & why & vbCrLf & "Nothing was written.": Exit Function
    rep = SendAll(True)
    If Left$(rep, 7) = "STOPPED" Or InStr(rep, "FAIL") > 0 Then SendShort = "Step 1 of 2 (first model " & cbF1 & "):" & vbCrLf & rep: Exit Function
    ProgReset 4
    Prog "step 1 of 2: analysis of " & cbNStg & " stages (braking alone, TU+, TU-)"
    why = CbSolve(cbF1)
    If why <> "" Then SendShort = "FAIL: first model " & cbF1 & ": " & why & ". The second model was not built.": Exit Function
    ' slips by the API first: the same slips are read again from the result file, both must agree
    If Not ReadSlips(why, sMax) Then SendShort = "FAIL: the temperature slips could not be read: " & why & ". The second model was not built.": Exit Function
    aP = slP: aM = slM
    Prog "step 1 of 2: ranking"
    cbNf = Left$(cbF1, Len(cbF1) - 4) & "_Construction Stage.nfxp"
    If CreateObject("Scripting.FileSystemObject").GetFile(cbNf).DateLastModified < t0 Then SendShort = "FAIL: the result file " & cbNf & " is older than this analysis. The second model was not built.": Exit Function
    CbReadFull
    For i = 1 To rN(1)
        If Abs(aP(1, i) - slP(1, i)) > SLIP_TOL Or Abs(aM(1, i) - slM(1, i)) > SLIP_TOL Then SendShort = "FAIL: rail node " & rNode(1, i) & ": the slip of the result file is not the slip Civil NX gives. The second model was not built.": Exit Function
    Next i
    t1 = Now
    cbPhase = 3
    BuildPayloads
    If Not CbNewModel(cbF2, why) Then SendShort = "FAIL: " & why & vbCrLf & "The first model is saved: " & cbF1: Exit Function
    rep = SendAll(True)
    If Left$(rep, 7) = "STOPPED" Or InStr(rep, "FAIL") > 0 Then SendShort = "Step 2 of 2 (second model " & cbF2 & "):" & vbCrLf & rep & vbCrLf & "The first model is saved: " & cbF1: Exit Function
    rf = Left$(cbF2, Len(cbF2) - 4) & "_SIRA.txt"
    WriteUtf8 rf, cbRec
    ProgReset 3
    Prog "step 2 of 2: analysis of " & cbNStg & " stages and the LM71 moving load"
    why = CbSolve(cbF2)
    If why <> "" Then SendShort = "FAIL: second model " & cbF2 & ": " & why & ". Do not use its results.": Exit Function
    SendShort = "Short ranked run:" & vbCrLf & cbTxt & rep & vbCrLf & "First model: " & cbF1 & vbCrLf & "Second model (open now, analysed): " & cbF2 & ", " & cbNStg & " stages" & vbCrLf & "Lists: " & rf & vbCrLf & _
        Format$((t1 - t0) * 1440, "0.0") & " min for the first model, " & Format$((Now - t0) * 1440, "0.0") & " min in all. Now run 'RTI sonuclari'."
End Function

Private Function CbRow(ix As Object, ByVal nd As Long) As Long
    If Not ix.Exists(nd) Then Err.Raise vbObjectError + 65, , "Node " & nd & " is not in the results of the full model."
    CbRow = ix(nd)
End Function

' the governing values, for the question box and the report
Private Function CbSmallText() As String
    Dim q As Long, s As String, t As Variant
    t = Array("rail stress max", "rail stress min", "dB (braking)", "dV (braking)", "du (braking)", "dabs (braking)", "dV combined, information only", "dH combined, information only")
    For q = 1 To 8
        If Not (slabTrk And (q = 5 Or q = 6)) Then s = s & "  " & t(q - 1) & ": " & Format$(gvV(q), "0.000") & IIf(q <= 2, " N/mm2", " mm") & ", " & gvS(q) & ", " & gvP(q) & vbCrLf
    Next q
    CbSmallText = s
End Function

' new small model -> analysis -> save; the record of the full run goes beside it
Private Function SendSmall() As String
    Dim rep As String, resp As String, t0 As Date, why As String, rf As String
    t0 = Now
    If Not GetKey() Then SendSmall = "FAIL: no MAPI key.": Exit Function
    ProgReset 1
    If Not CbNewModel(cbF2, why) Then SendSmall = "FAIL: " & why & vbCrLf & "Nothing was written.": Exit Function
    rep = SendAll(True)
    If Left$(rep, 7) = "STOPPED" Or InStr(rep, "FAIL") > 0 Then SendSmall = "Small model " & cbF2 & ":" & vbCrLf & rep: Exit Function
    rf = Left$(cbF2, Len(cbF2) - 4) & "_TAM.txt"
    WriteUtf8 rf, cbRec
    ProgReset 3
    Prog "analysis of the small model (" & cbNStg & " stages and the LM71 moving load)"
    If Not ApiLong("doc/ANAL", "{""Argument"":{}}", resp) Then
        SendSmall = "FAIL: the analysis of the small model did not run: " & Left$(resp, 300) & vbCrLf & "The model is built and saved (" & cbF2 & "): start the analysis in Civil NX."
        Exit Function
    End If
    If Not Api("POST", "doc/SAVE", "{""Argument"":{}}", resp) Then SendSmall = "FAIL: the small model could not be saved after its analysis: " & Left$(resp, 300): Exit Function
    SendSmall = "Small model, " & cbNStg & " stages, from all stages of the full run:" & vbCrLf & CbSmallText() & rep & vbCrLf & _
        "Small model (open now, analysed): " & cbF2 & vbCrLf & "Values of the full run: " & rf & vbCrLf & Format$((Now - t0) * 1440, "0.0") & " min. Now run 'RTI sonuclari': it compares with the full run."
End Function

' active groups of one stage of the combined run
Private Sub CbGroups(ByVal kind As Long, ByVal i As Long, curB As Object, curL As Object)
    Dim t As Long, k As Long, nSeg As Long, m As Double, onTr As Boolean, train As Boolean, g As String, sg As String, x As String
    Const EPS As Double = 0.002
    train = (kind = 0 Or kind >= 5)
    curB("BG_MESNET") = 1: curB("BG_RAY") = 1
    x = IIf(kind = 6, "M", "P")
    For t = 1 To nTrk
        If t = 1 Then nSeg = UBound(cut1) + 1 Else nSeg = UBound(cut2) + 1
        For k = 1 To nSeg
            m = SegMid(t, k): sg = t & "_" & k: onTr = False
            If train Then
                If t = 1 Then onTr = (m >= wA(i) - EPS And m <= wB(i) + EPS) Else onTr = (m >= wE(i) - EPS And m <= wF(i) + EPS)
            ElseIf kind = 3 Then
                onTr = (m >= rSt(t, rFirst(t, 1)) - EPS And m <= rSt(t, rLast(t, nSp)) + EPS)
            End If
            If bgUsed.Exists("U" & sg) Then
                If kind >= 5 Then
                    curB("U" & sg) = 1
                    If onTr Then curB("X" & x & sg) = 1: curL("Q" & x & sg) = 1
                Else
                    curB(IIf(onTr, "L", "U") & sg) = 1
                End If
            End If
            If train Then
                If t = 1 And wBr(i) And onTr Then
                    g = IIf(wS(i) > 0, "FB_", "RB_") & k
                    If lgUsed.Exists(g) Then curL(g) = 1
                End If
                If t = nTrk And wTr(i) And m >= wC(i) - EPS And m <= wD(i) + EPS Then
                    g = IIf(wS(i) > 0, "FT_", "RT_") & k
                    If lgUsed.Exists(g) Then curL(g) = 1
                End If
                If kind >= 5 And onTr And lgUsed.Exists("LQ" & sg) Then curL("LQ" & sg) = 1
            End If
        Next k
    Next t
    If kind >= 5 Then
        If wL1(i) <> "" Then curL(wL1(i)) = 1
        If wL2(i) <> "" Then curL(wL2(i)) = 1
    End If
    If kind = 1 Or kind = 5 Then curL("LG_TUP") = 1
    If kind = 2 Or kind = 6 Then curL("LG_TUN") = 1
End Sub

Private Function StageJ(ByVal nm As String, ByVal acts As String) As String
    StageJ = "{""NAME"":" & QS(nm) & ",""DURATION"":0,""bSV_RSLT"":true,""bSV_STEP"":false,""bLOAD_STEP"":false,""ADD_STEP"":[]" & IIf(acts = "", "", "," & acts) & "}"
End Function

' activation and deactivation lists between two stages
Private Function ActJson(cur As Object, prev As Object, ByVal keyA As String, ByVal keyN As String, ByVal keyP As String, ByVal valP As String, ByVal keyD As String, ByVal dObj As Boolean) As String
    Dim a As String, d As String, k As Variant
    For Each k In cur.Keys
        If Not prev.Exists(k) Then a = a & IIf(a = "", "", ",") & "{" & QS(keyN) & ":" & QS(CStr(k)) & "," & QS(keyP) & ":" & QS(valP) & "}"
    Next k
    For Each k In prev.Keys
        If Not cur.Exists(k) Then
            If dObj Then
                d = d & IIf(d = "", "", ",") & "{" & QS(keyN) & ":" & QS(CStr(k)) & "," & QS(keyP) & ":" & QS(valP) & "}"
            Else
                d = d & IIf(d = "", "", ",") & QS(CStr(k))
            End If
        End If
    Next k
    If a <> "" Then ActJson = QS(keyA) & ":[" & a & "],"
    If d <> "" Then ActJson = ActJson & QS(keyD) & ":[" & d & "],"
End Function

' ============================================================================
'  FOUNDATION GATE (2026-12-01a; docs/global-input/bridge-py-gate-plan.md 13.2 = contract, 14 = owner answers G1-G10)
'  Window fields Temel (1 Sabit = fixed bases as 2026-11-19b, 2 Kazik grubu), Yay tipi (1 p-y initial, 2 secant, 3 linear
'  kh), Temel ag boyu (m), Pm (1 Satir, 2 Ortalama); scripted: the last arguments temel (0 / 1), yayTip (1-3), tMesh, pmMode
'  (1 / 2). Statik and Sismik models only;
'  RTI is always Sabit. Gate on: every KAZIKLI pier (G_AYAK_TABLOSU column 7) stands on its pile group:
'    footing  thick plates (STYPE 3) of thickness column 8, En = column 9 along the cap, Boy = column 10 along the bridge,
'             pier concrete (material 3), mid-plane h/2 below the column base (= footing top: the pier height ends there,
'             owner 2026-11-09); mesh lines and link rule = MIDAS_TEMEL BuildGeometry / LinesFrom / PierLinkNodes;
'    piles    grid of the foundation group (TEMEL_YAY group table), D = column 11, weightless material 4, SR section,
'             length = the pier's own (TEMEL_YAY part 4 column E, 8'8 T_KAZIK_BOY_AYAK; 2026-12-18b) or, empty, the group's;
'             Sismik: SECF Iyy = Izz x T_RIJITLIK_KAZIK (G2); node / element numbers after the whole bridge;
'    links    column base (master) -> footing nodes under the column (wall ring of a hollow section); footing node above a
'             pile (master) -> pile head, or the head joins the column's list when that node is under a column (R2);
'    springs  LINEAR NSPR on every pile node in its node axes = the pier frame (db/SKEW phiA): SpringItems of MIDAS_TEMEL
'             2026-11-30b node for node (Pm by row from the front = largest local x / y), Statik at y_ST / z_ST, Sismik at
'             y_EQ / z_EQ (secant), initial slopes in both; boundary group BG_TEMEL; Pm Ortalama (owner G11, 2026-12-01):
'             SDx = k x segL x Pm ort X, SDy = k x segL x Pm ort Y on every pile, no row (a response spectrum has no
'             sign); the two values typed by the owner in the group's PY band, block A, column +6, rows 9 (X) / 11 (Y);
'             linear kh never uses Pm;
'    loads    footing self weight in DC (and in mass); EV = -(fill height x unit weight) on the plates outside the columns,
'             in every Servis / STR / TKDY / H-TKDY combination at the T_YUK_KATSAYI EV factor of its class and in the
'             Sismik P-Delta at the TKDY factor (G3, G10); EV is not converted to mass.
'  Frame (G7): local x = Boy = phiA of the pier (the angle of its column elements and cap nodes, skew included), local y =
'  En = the cap line (rxA, ryA). Abutments (A1 / A2) and YUZEYSEL piers stay Fix1 (Q10, Q11); only the piers P1..Pn-1
'  are read, so abutment rows of TEMEL_YAY part 4 are never gated or checked (coordinator 2026-12-01).
' ============================================================================
Private Function FdPier(ByVal i As Long) As Boolean
    If Not fndOn Then Exit Function
    FdPier = fdPile(i)
End Function

' the EV case exists when the gate is on and a footing carries fill
Private Function EvOn() As Boolean
    If fndOn Or kaOn Then EvOn = (nPresPl > 0)
End Function

' EV member of a combination of class cls (T_YUK_KATSAYI EV factor); "" when the gate is off
Private Function EvIt(ByVal cls As Long) As String
    If Not EvOn() Then Exit Function
    If Abs(evFac(cls)) < 0.000000000001 Then Exit Function
    EvIt = ";ST|EV|" & JN(evFac(cls))
End Function

' earth pressures on the abutment walls exist (abutment gate, owner 2026-12-17)
Private Function EhOn() As Boolean
    If kaOn Then EhOn = (kaNEh > 0)
End Function

' EH members of the combination H-TKDY-EQ-<nm>: the Y-main ones only (owner E3, E7)
Private Function EhIt(ByVal nm As String) As String
    If Not EhOn() Then Exit Function
    If Left$(nm, 1) <> "Y" Then Exit Function
    EhIt = It("ST", "EHA", 1) & It("ST", "EH-EQX", eqOther)
    If kaEqY = 1 Then EhIt = EhIt & It("CB", "EH-EQY", 1)
End Function

' EV in the seismic P-Delta at the TKDY EV factor (owner G3); "" when the gate is off
Private Function EvPdel() As String
    If Not EvOn() Then Exit Function
    If Abs(evFac(C_TKDY)) < 0.000000000001 Then Exit Function
    EvPdel = ",{""LCNAME"":""EV"",""FACTOR"":" & JN(evFac(C_TKDY)) & "}"
End Function

' PJCF text of the gates (owner G6, G11), "" when both are off; ASCII, at most 25 characters, so the whole comment stays
' within 80 (100 spans, SEISMIC DD2a: 54 + 25 = 79); the Pm mode is named when the springs use Pm (not with linear kh);
' '; Kazik ' only when the piers stand on piles (MIDAS_KAZIK reads SG_KAZIK then), the abutment gate adds ' KA' or '; KA'
Private Function FndTag() As String
    Dim y As String
    If Not (fndOn Or kaOn) Then Exit Function
    y = Choose(fdYay, "p-y bas", "sekant", "kh")
    If Not fndOn Then
        FndTag = "; KA " & y & IIf(fdYay = 3, "", " Pm " & IIf(fdPm = 2, "ort", "satir"))
    ElseIf Not kaOn Then
        FndTag = "; Kazik " & y & IIf(fdYay = 3, "", " Pm " & IIf(fdPm = 2, "ort", "satir"))
    Else
        FndTag = "; Kazik " & y & IIf(fdYay = 3, "", " Pm " & IIf(fdPm = 2, "ort", "sat")) & " KA"
    End If
End Function

Private Function PmName() As String
    If fdYay = 3 Then
        PmName = "not used (linear kh)"
    ElseIf fdPm = 2 Then
        PmName = "Ortalama (the group's typed average Pm X / Y on every pile, no row)"
    Else
        PmName = "Satir (per row from the front = largest local x / y, rows over 4 at row 4)"
    End If
End Function

Private Function YayName() As String
    YayName = Choose(fdYay, "p-y initial (p1 / y1 of the first point with y > 0)", "secant at " & IIf(seisMode, "y_EQ / z_EQ", "y_ST / z_ST"), _
        "linear kh (EK-2 kh layers x D x segment, tip kv)")
End Function

Private Function ClassNm(ByVal c As Long) As String
    ClassNm = Choose(c, "Servis", "STR Maks", "STR-4 Maks", "STR Min", "TKDY", "H-TKDY")
End Function

Private Function FacList() As String
    Dim k As Long, s As String
    For k = 1 To 6
        s = s & IIf(k = 1, "", ", ") & ClassNm(k) & " " & JN(evFac(k))
    Next k
    FacList = s
End Function

Private Sub FWarn(ByVal t As String)
    warnText = warnText & "- " & t & vbCrLf
End Sub

Private Function FdTxt(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsNull(v) Then Exit Function
    FdTxt = Trim$(CStr(v))
End Function

' MIDAS_TEMEL Fold: upper case, Turkish letters to ASCII
Private Function FdFold(ByVal s As String) As String
    s = UCase$(Trim$(s))
    s = Replace(s, ChrW(220), "U"): s = Replace(s, ChrW(252), "U")
    s = Replace(s, ChrW(304), "I"): s = Replace(s, ChrW(305), "I")
    s = Replace(s, ChrW(350), "S"): s = Replace(s, ChrW(351), "S")
    s = Replace(s, ChrW(286), "G"): s = Replace(s, ChrW(287), "G")
    s = Replace(s, ChrW(199), "C"): s = Replace(s, ChrW(231), "C")
    s = Replace(s, ChrW(214), "O"): s = Replace(s, ChrW(246), "O")
    FdFold = s
End Function

' every build starts from an empty foundation model (module values persist between calls in one Excel session)
Private Sub FndReset()
    Set fdBase = CreateObject("Scripting.Dictionary")
    nCnt0 = 0: eCnt0 = 0: nPl = 0: nPresPl = 0: nThk = 0: nPileSec = 0: nRg = 0: nSpring = 0: ftRigd = ""
End Sub

' ---- inputs (gate on only) ----
' Temel Tip and footing / pile columns 7-11 of the main workbook's own pier table, then TEMEL_YAY
Private Sub ReadFoundation(wb As Workbook, tb As Range)
    Dim i As Long, rr As Long, w As String
    fndOn = False: nFnd = 0: nTg = 0: tyStamp = ""
    If fdReq <> 1 Or rtiMode Then Exit Sub
    If fdYay < 1 Or fdYay > 3 Then Err.Raise vbObjectError + 80, , "Yay tipi must be 1 (p-y initial), 2 (secant) or 3 (linear kh); found " & fdYay & "."
    If fdMesh < 0.1 Then Err.Raise vbObjectError + 80, , "Temel ag boyu = " & JN(fdMesh) & " m is too small (0.1 m at least)."
    If fdPm < 1 Or fdPm > 2 Then Err.Raise vbObjectError + 80, , "Pm must be 1 (Satir) or 2 (Ortalama); found " & fdPm & "."
    If nSp < 2 Then
        warnText = warnText & "- Temel Kazik grubu: the bridge has no pier, so the model is the Sabit one." & vbCrLf
        Exit Sub
    End If
    If tb.Columns.Count < 11 Then Err.Raise vbObjectError + 80, , "Temel Kazik grubu: G_AYAK_TABLOSU must be 11 columns wide (7 Temel Tip, 8 footing h, 9 footing En, 10 footing Boy, 11 pile D)."
    ReDim fdPile(1 To nSp - 1): ReDim fdLab(1 To nSp - 1): ReDim fdTyp(1 To nSp - 1): ReDim fdH(1 To nSp - 1)
    ReDim fdEn(1 To nSp - 1): ReDim fdBoy(1 To nSp - 1): ReDim fdD(1 To nSp - 1): ReDim fdGrp(1 To nSp - 1): ReDim fdL(1 To nSp - 1)
    For i = 1 To nSp - 1
        For rr = 1 To tb.Rows.Count
            If StrComp(Trim$(CStr(tb.Cells(rr, 1).Value)), "P" & i, vbTextCompare) = 0 Then Exit For
        Next rr
        fdLab(i) = Trim$(CStr(tb.Cells(rr, 1).Value))
        fdTyp(i) = FdFold(FdTxt(tb.Cells(rr, 7).Value))
        fdD(i) = NumOr0(tb.Cells(rr, 11).Value)
        If fdTyp(i) = TYPE_PILED Then
            w = "P" & i & " (G_AYAK_TABLOSU column "
            fdH(i) = Num(tb.Cells(rr, 8).Value, w & "8, footing h)")
            fdEn(i) = Num(tb.Cells(rr, 9).Value, w & "9, footing En)")
            fdBoy(i) = Num(tb.Cells(rr, 10).Value, w & "10, footing Boy)")
            fdD(i) = Num(tb.Cells(rr, 11).Value, w & "11, pile D)")
            If fdH(i) <= 0 Or fdEn(i) <= 0 Or fdBoy(i) <= 0 Or fdD(i) <= 0 Then Err.Raise vbObjectError + 80, , "P" & i & ": footing h, En, Boy and the pile diameter (G_AYAK_TABLOSU columns 8-11) must be > 0."
            fdPile(i) = True: nFnd = nFnd + 1
        End If
    Next i
    If nFnd = 0 Then
        warnText = warnText & "- Temel Kazik grubu: no KAZIKLI pier (G_AYAK_TABLOSU column 7), so every pier base stays fixed and the model is the Sabit one." & vbCrLf
        Exit Sub
    End If
    fndOn = True
    ReadTemelYay wb
End Sub

Private Function TyRange(wb As Workbook, ByVal nm As String) As Range
    On Error Resume Next
    Set TyRange = wb.Names(nm).RefersToRange
    On Error GoTo 0
    If TyRange Is Nothing Then Err.Raise vbObjectError + 80, , "Temel Kazik grubu: the name " & nm & " (sheet " & TY_SHEET & ") is missing: run the pull tool TEMEL_YAY_CEK first."
End Function

Private Sub TgAlloc(ByVal m As Long)
    ReDim tgNo(1 To m): ReDim tgRow(1 To m): ReDim tgName(1 To m): ReDim tgPiers(1 To m): ReDim tgNpx(1 To m): ReDim tgNpy(1 To m)
    ReDim tgSpx(1 To m): ReDim tgSpy(1 To m): ReDim tgL(1 To m): ReDim tgDz(1 To m): ReDim tgKv(1 To m): ReDim tgMesh(1 To m)
    ReDim tgFp(1 To m): ReDim tgHf(1 To m): ReDim tgGf(1 To m): ReDim tgEv(1 To m, 1 To 6): ReDim tgBand(1 To m)
    ReDim tgLayN(1 To m): ReDim tgLayD(1 To m, 1 To 16): ReDim tgLayK(1 To m, 1 To 16)
    ReDim tgPyN(1 To m): ReDim tgPyD(1 To m, 1 To PY_NC): ReDim tgPyK(1 To m, 1 To PY_NC)
    ReDim tgTzN(1 To m): ReDim tgTzBot(1 To m, 1 To PY_NL): ReDim tgTzK(1 To m, 1 To PY_NL): ReDim tgQzK(1 To m)
    ReDim tgPmX(1 To m, 1 To 4): ReDim tgPmY(1 To m, 1 To 4): ReDim tgPmAX(1 To m): ReDim tgPmAY(1 To m)
    ReDim tgPyWL(1 To m): ReDim tgTzWL(1 To m): ReDim tgSumKh(1 To m): ReDim tgSumPy(1 To m)
End Sub

' TEMEL_YAY (contract 13.2): the stops of the read rules come before anything is sent
Private Sub ReadTemelYay(wb As Workbook)
    Dim ws As Worksheet, rP As Range, rS As Range, rG As Range, rA As Range, i As Long, k As Long, gi As Long, g As Long, v As Variant
    Dim ayk As Object, grw As Object, gix As Object, noGrp As String, noRow As String, diff As String, emptyB As String
    On Error Resume Next
    Set ws = wb.Worksheets(TY_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then Err.Raise vbObjectError + 80, , "Temel Kazik grubu needs the hidden sheet " & TY_SHEET & " (pile groups of the 8'8 workbook, springs of EK-2): run the pull tool TEMEL_YAY_CEK first."
    Set rP = TyRange(wb, "M_TY_PY"): Set rS = TyRange(wb, "M_TY_DAMGA"): Set rG = TyRange(wb, "M_TY_GRUP"): Set rA = TyRange(wb, "M_TY_AYAK")
    ' part 2, stamp
    TyStampRead rS
    ' part 4, pier table of 8'8: Temel Tip and D must equal this workbook's (piers only; abutment rows are not read)
    Set ayk = CreateObject("Scripting.Dictionary"): ayk.CompareMode = vbTextCompare
    For k = 1 To rA.Rows.Count
        If Len(FdTxt(rA.Cells(k, 1).Value)) > 0 Then ayk(FdTxt(rA.Cells(k, 1).Value)) = k
    Next k
    For i = 1 To nSp - 1
        If ayk.Exists(fdLab(i)) Then
            k = ayk(fdLab(i))
            If FdFold(FdTxt(rA.Cells(k, 3).Value)) <> fdTyp(i) Or Abs(NumOr0(rA.Cells(k, 4).Value) - fdD(i)) > 0.0000005 Then _
                diff = diff & IIf(diff = "", "", "; ") & fdLab(i) & " (8'8: " & FdTxt(rA.Cells(k, 3).Value) & ", D " & FdTxt(rA.Cells(k, 4).Value) & "; here: " & fdTyp(i) & ", D " & JN(fdD(i)) & ")"
        End If
    Next i
    If diff <> "" Then Err.Raise vbObjectError + 82, , "8'8 pier table differs, run DEGER CAGIR in 8'8 and pull again: " & diff & "."
    ' part 3, group table
    Set grw = CreateObject("Scripting.Dictionary")
    For k = 1 To rG.Rows.Count
        g = CLng(NumOr0(rG.Cells(k, 1).Value))
        If g > 0 Then grw(CStr(g)) = k
    Next k
    Set gix = CreateObject("Scripting.Dictionary")
    TgAlloc nFnd + KaSlots()   ' the abutment gate puts A1 / A2 after the pier groups
    nTg = 0
    For i = 1 To nSp - 1
        If fdPile(i) Then
            g = 0
            If ayk.Exists(fdLab(i)) Then g = CLng(NumOr0(rA.Cells(ayk(fdLab(i)), 2).Value))
            If g <= 0 Then
                noGrp = noGrp & IIf(noGrp = "", "", ", ") & fdLab(i)
            ElseIf Not grw.Exists(CStr(g)) Then
                noRow = noRow & IIf(noRow = "", "", ", ") & fdLab(i) & " (group " & g & ")"
            Else
                If Not gix.Exists(CStr(g)) Then
                    nTg = nTg + 1: gix(CStr(g)) = nTg: tgNo(nTg) = g: tgRow(nTg) = grw(CStr(g))
                End If
                gi = gix(CStr(g)): fdGrp(i) = gi
                fdL(i) = TyPierL(rA, ayk(fdLab(i)), fdLab(i))
                tgPiers(gi) = tgPiers(gi) & IIf(tgPiers(gi) = "", "", ",") & fdLab(i) & IIf(fdL(i) > 0, " " & JN(fdL(i)) & " m", "")
            End If
        End If
    Next i
    If noGrp <> "" Then Err.Raise vbObjectError + 82, , "KAZIKLI pier(s) without a foundation group in " & TY_SHEET & " (8'8 T_GRUP_NO): " & noGrp & ". Give them a group in 8'8 and pull again."
    If noRow <> "" Then Err.Raise vbObjectError + 82, , "Foundation group(s) missing in the " & TY_SHEET & " group table (8'8 T_GRUP_TABLO): " & noRow & "."
    For gi = 1 To nTg
        ReadTyGroup gi, rG
    Next gi
    ' one EV case in the bridge model: one set of EV factors
    For k = 1 To 6
        evFac(k) = tgEv(1, k)
        For gi = 2 To nTg
            If Abs(tgEv(gi, k) - evFac(k)) > 0.000000001 Then Err.Raise vbObjectError + 83, , "The EV factor of " & ClassNm(k) & " differs between foundation groups " & tgNo(1) & " (" & JN(evFac(k)) & ") and " & _
                tgNo(gi) & " (" & JN(tgEv(gi, k)) & "): the bridge model has one EV case, so T_YUK_KATSAYI must be one table."
        Next gi
    Next k
    ' kh layers: needed by Lineer kh, else read for the comparison only
    For gi = 1 To nTg
        Call ReadLayersG(gi, rG, fdYay = 3)
    Next gi
    ' EK-2 stamp (M_TY_DAMGA row 2) must be there and not older than the file, for every Yay tipi: the p-y bands come from
    ' EK-2 since 2026-12-11a (owner Q12), the kh layers and tip kv too since 2026-12-14a (EK-2 spring groups plan D15)
    TyEk2Stamp rS
    ' p-y bands (owner G5: a missing or empty band stops the build, naming the groups)
    If fdYay <> 3 Then
        For gi = 1 To nTg
            If tgBand(gi) <= 0 Then
                emptyB = emptyB & IIf(emptyB = "", "", ", ") & tgNo(gi)
            Else
                If NumOr0(ws.Cells(rP.Row, tgBand(gi)).Value) <> tgNo(gi) Then Err.Raise vbObjectError + 84, , TY_SHEET & ": the PY band column " & tgBand(gi) & " of group " & tgNo(gi) & _
                    " (group table, last column) does not hold the group number in the band header row (M_TY_PY): pull again."
                If Not ReadBand(gi, ws, tgBand(gi)) Then emptyB = emptyB & IIf(emptyB = "", "", ", ") & tgNo(gi)
            End If
        Next gi
        If emptyB <> "" Then Err.Raise vbObjectError + 84, , "Yay tipi " & YayName() & " needs the p-y curves of every pile group, but the PY band is missing or empty for group(s) " & emptyB & _
            ": fill the group's band in the PY sheet of EK-2 and pull again (TEMEL_YAY_CEK), or pick Lineer kh."
    End If
End Sub

' one row of the TEMEL_YAY group table (13.2 part 3), checked as MIDAS_TEMEL ReadInputs checks the 8'8 group row
Private Sub ReadTyGroup(ByVal gi As Long, rG As Range)
    Dim r As Long, w As String, a As Double, b As Double, k As Long
    r = tgRow(gi): w = TY_SHEET & " group " & tgNo(gi) & " "
    tgName(gi) = FdTxt(rG.Cells(r, 2).Value)
    a = Num(rG.Cells(r, 3).Value, w & "nPx (T_KAZIK_ADET_X)"): b = Num(rG.Cells(r, 4).Value, w & "nPy (T_KAZIK_ADET_Y)")
    If a < 1 Or b < 1 Or a <> Int(a) Or b <> Int(b) Then Err.Raise vbObjectError + 85, , w & "pile counts must be whole numbers >= 1 (" & JN(a) & " / " & JN(b) & ")."
    tgNpx(gi) = CLng(a): tgNpy(gi) = CLng(b)
    tgSpx(gi) = Num(rG.Cells(r, 5).Value, w & "sPx (T_KAZIK_ARALIK_X)"): tgSpy(gi) = Num(rG.Cells(r, 6).Value, w & "sPy (T_KAZIK_ARALIK_Y)")
    If (tgNpx(gi) > 1 And tgSpx(gi) <= 0) Or (tgNpy(gi) > 1 And tgSpy(gi) <= 0) Then Err.Raise vbObjectError + 85, , w & "pile spacings must be > 0."
    tgL(gi) = Num(rG.Cells(r, 7).Value, w & "pile length (T_KAZIK_BOY)"): tgDz(gi) = Num(rG.Cells(r, 8).Value, w & "element length (T_KAZIK_ELEMAN)")
    tgKv(gi) = Num(rG.Cells(r, 9).Value, w & "tip kv (EK-2 spring group)"): tgMesh(gi) = NumOr0(rG.Cells(r, 10).Value)
    tgFp(gi) = Num(rG.Cells(r, 11).Value, w & "pile EQ factor (T_RIJITLIK_KAZIK)")
    tgHf(gi) = Num(rG.Cells(r, 12).Value, w & "fill height (T_DOLGU_YUKSEKLIK)"): tgGf(gi) = Num(rG.Cells(r, 13).Value, w & "fill unit weight (T_BIRIM_AGIRLIK_DOLGU)")
    If tgL(gi) <= 0 Or tgDz(gi) <= 0 Then Err.Raise vbObjectError + 85, , w & "pile length and element length must be > 0."
    If tgKv(gi) < 0 Then Err.Raise vbObjectError + 85, , w & "tip kv must be >= 0."
    If tgFp(gi) <= 0 Then Err.Raise vbObjectError + 85, , w & "pile EQ factor must be > 0."
    If tgHf(gi) < 0 Then Err.Raise vbObjectError + 85, , w & "fill height must be >= 0."
    If tgGf(gi) <= 0 And tgHf(gi) > 0 Then Err.Raise vbObjectError + 85, , w & "fill unit weight must be > 0."
    For k = 1 To 6
        tgEv(gi, k) = Num(rG.Cells(r, 25 + k).Value, w & "EV factor " & ClassNm(k) & " (T_YUK_KATSAYI)")
    Next k
    tgBand(gi) = CLng(NumOr0(rG.Cells(r, 38).Value))
End Sub

' kh layer pairs of the group row (from EK-2 since 2026-12-14a; MIDAS_TEMEL ReadLayers); strict = a bad table stops, else no layers
Private Function ReadLayersG(ByVal gi As Long, rG As Range, ByVal strict As Boolean) As Boolean
    Dim i As Long, d As Variant, k As Variant, n As Long, msg As String, w As String
    w = TY_SHEET & " group " & tgNo(gi) & " soil layers (kh layers of its EK-2 spring group)"
    Dim c As Long                                  ' layers 1 .. 6 in N:Y, 7 .. 16 in AM:BF (TEMEL_YAY_CEK 2026-12-21, 58 columns)
    For i = 1 To IIf(rG.Columns.Count >= 58, 16, 6)
        c = IIf(i <= 6, 12 + 2 * i, 25 + 2 * i)
        d = rG.Cells(tgRow(gi), c).Value: k = rG.Cells(tgRow(gi), c + 1).Value
        If FdTxt(d) = "" And FdTxt(k) = "" Then
            ' empty pair = no layer
        ElseIf NumOr0(d) > 0 And NumOr0(k) > 0 Then
            n = n + 1: tgLayD(gi, n) = CDbl(d): tgLayK(gi, n) = CDbl(k)
            If n > 1 Then
                If tgLayD(gi, n) <= tgLayD(gi, n - 1) Then msg = w & ": layer bottoms must increase (pair " & i & ")."
            End If
        Else
            msg = w & " pair " & i & ": bottom depth and kh must both be numbers > 0 (or both empty); found '" & FdTxt(d) & "' / '" & FdTxt(k) & "'."
        End If
        If msg <> "" Then Exit For
    Next i
    If msg = "" And n = 0 Then msg = w & " hold no layer (bottom depth and kh > 0)."
    tgLayN(gi) = n
    If msg <> "" Then
        tgLayN(gi) = 0
        If strict Then Err.Raise vbObjectError + 86, , msg
        Exit Function
    End If
    If strict Then
        Dim dMax As Double, who As String
        dMax = DeepestPile(gi, who)
        If tgLayD(gi, n) < dMax - FD_EPS Then FWarn "Soil layers of group " & tgNo(gi) & " end at " & JN(tgLayD(gi, n)) & " m, the piles at " & JN(dMax) & " m" & who & ": the last kh (" & JN(tgLayK(gi, n)) & ") is used below."
    End If
    ReadLayersG = True
End Function

' ---- PY band of a group (MIDAS_TEMEL ReadPY on the TEMEL_YAY copy of the EK-2 PY sheet); False = no p-y curve ----
Private Function ReadBand(ByVal gi As Long, ws As Worksheet, ByVal col As Long) As Boolean
    Dim k As Long, n As Long, r As Long, w As Long, ys() As Double, ps() As Double, np As Long, dep As Double, lastD As Double, q As Double, kk As Double
    Dim top As Double, bot As Double, lastBot As Double, gap As Boolean, used As Boolean, what As String, wn As String, g As Long, cnt As Long
    g = tgNo(gi): pyCol = col: Set pyWs = ws
    bandV = ws.Range(ws.Cells(1, col), ws.Cells(PY_ROWS, col + PY_BW - 1)).Value
    w = IIf(seisMode, 2, 1)
    ' block B: p-y curves, used when the depth or a point is filled; depths increasing
    lastD = -1
    For n = 1 To PY_NC
        r = PY_B0 + 1 + (n - 1) * PY_CR
        what = TgLab(gi) & " curve " & n
        used = PyPoints(r + 3, PY_NPT, ys, ps, np, what)
        If FdTxt(BV(r + 1, 1)) <> "" Then used = True
        If used Then
            dep = PyNum(r + 1, 1, what & " depth")
            If dep < 0 Then Err.Raise vbObjectError + 72, , what & ": depth " & JN(dep) & " m is negative."
            If dep <= lastD + FD_EPS Then Err.Raise vbObjectError + 72, , what & ": depth " & JN(dep) & " m does not increase (previous curve at " & JN(lastD) & " m)."
            If np < 2 Then Err.Raise vbObjectError + 72, , what & " (depth " & JN(dep) & " m) has fewer than 2 points."
            cnt = cnt + 1: tgPyD(gi, cnt) = dep: lastD = dep
            If fdYay = 1 Then
                kk = PyInit(ys, ps, np, what & " (depth " & JN(dep) & " m)")
            Else
                wn = what & " (depth " & JN(dep) & " m) " & IIf(w = 1, "y_ST", "y_EQ")
                q = PyPos(r + 1, 1 + w, wn)
                kk = PySecant(ys, ps, np, q, wn)
                PyAgree r + 1, 5 + w, kk, what & " " & IIf(w = 1, "k_ST", "k_EQ")
            End If
            tgPyK(gi, cnt) = kk
        End If
    Next n
    tgPyN(gi) = cnt
    If cnt = 0 Then Exit Function
    ' block A: Satir = row factors, row 1 = front; Ortalama (owner G11) = the typed averages in column +6 (row 9 X, row 11 Y)
    If fdPm = 2 Then
        tgPmAX(gi) = PyPos(PY_A0 + 5, 6, TgLab(gi) & " Pm ortalama X (Pm = Ortalama; typed in the group's band in the PY sheet of EK-2, then pull again with TEMEL_YAY_CEK)")
        tgPmAY(gi) = PyPos(PY_A0 + 7, 6, TgLab(gi) & " Pm ortalama Y (Pm = Ortalama; typed in the group's band in the PY sheet of EK-2, then pull again with TEMEL_YAY_CEK)")
        If tgPmAX(gi) > 1 + FD_EPS Then FWarn TgLab(gi) & ": Pm ortalama X = " & JN(tgPmAX(gi)) & " is above 1."
        If tgPmAY(gi) > 1 + FD_EPS Then FWarn TgLab(gi) & ": Pm ortalama Y = " & JN(tgPmAY(gi)) & " is above 1."
    Else
        For k = 1 To 4
            tgPmX(gi, k) = PyPos(PY_A0 + 5, k, TgLab(gi) & " Pm X row " & k)
            tgPmY(gi, k) = PyPos(PY_A0 + 7, k, TgLab(gi) & " Pm Y row " & k)
            If tgPmX(gi, k) > 1 + FD_EPS Then FWarn TgLab(gi) & ": Pm X row " & k & " = " & JN(tgPmX(gi, k)) & " is above 1."
            If tgPmY(gi, k) > 1 + FD_EPS Then FWarn TgLab(gi) & ": Pm Y row " & k & " = " & JN(tgPmY(gi, k)) & " is above 1."
        Next k
    End If
    ' block C: t-z layers from the pile head down, no gap, no overlap
    cnt = 0: lastBot = 0: gap = False
    For n = 1 To PY_NL
        r = PY_C0 + 1 + (n - 1) * PY_LR
        what = TgLab(gi) & " t-z layer " & n
        used = PyPoints(r + 3, PY_NTZ, ys, ps, np, what)
        If FdTxt(BV(r + 1, 1)) <> "" Or FdTxt(BV(r + 1, 2)) <> "" Then used = True
        If used Then
            If gap Then Err.Raise vbObjectError + 73, , what & " follows an empty layer: the t-z layers are filled from layer 1 without a gap."
            top = PyNum(r + 1, 1, what & " top"): bot = PyNum(r + 1, 2, what & " bottom")
            If Abs(top - lastBot) > FD_EPS Then Err.Raise vbObjectError + 73, , what & ": top " & JN(top) & " m must equal " & IIf(n = 1, "0 (the pile head)", "the bottom of layer " & n - 1 & " (" & JN(lastBot) & " m)") & ": no gap, no overlap."
            If bot <= top + FD_EPS Then Err.Raise vbObjectError + 73, , what & ": bottom " & JN(bot) & " m must be below the top " & JN(top) & " m."
            If np < 2 Then Err.Raise vbObjectError + 73, , what & " has fewer than 2 points."
            cnt = cnt + 1: tgTzBot(gi, cnt) = bot: lastBot = bot
            If fdYay = 1 Then
                kk = PyInit(ys, ps, np, what & " (" & JN(top) & "-" & JN(bot) & " m)")
            Else
                wn = what & " (" & JN(top) & "-" & JN(bot) & " m) " & IIf(w = 1, "z_ST", "z_EQ")
                q = PyPos(r + 1, 2 + w, wn)
                kk = PySecant(ys, ps, np, q, wn)
                PyAgree r + 1, 6 + w, kk, what & " " & IIf(w = 1, "kz_ST", "kz_EQ")
            End If
            tgTzK(gi, cnt) = kk
        Else
            gap = True
        End If
    Next n
    tgTzN(gi) = cnt
    If cnt = 0 Then FWarn TgLab(gi) & ": no t-z layer, so the pile shafts get no vertical springs (tip Q-z only)."
    ' block D: Q-z at the tip
    r = PY_D0 + 1
    what = TgLab(gi) & " Q-z"
    used = PyPoints(r + 3, PY_NQZ, ys, ps, np, what)
    If np < 2 Then Err.Raise vbObjectError + 74, , what & " has fewer than 2 points: Yay tipi " & YayName() & " needs the tip curve (block D)."
    If fdYay = 1 Then
        kk = PyInit(ys, ps, np, what)
    Else
        wn = what & " " & IIf(w = 1, "z_ST", "z_EQ")
        q = PyPos(r + 1, w, wn)
        kk = PySecant(ys, ps, np, q, wn)
        PyAgree r + 1, 4 + w, kk, what & " " & IIf(w = 1, "K_ST", "K_EQ")
    End If
    tgQzK(gi) = kk
    ReadBand = True
End Function

' value of the band cell (row r, band column pyCol + k)
Private Function BV(ByVal r As Long, ByVal k As Long) As Variant
    BV = bandV(r, k + 1)
End Function

Private Function PyAddr(ByVal r As Long, ByVal k As Long) As String
    PyAddr = pyWs.Name & "!" & pyWs.Cells(r, pyCol + k).Address(False, False)
End Function

' points of a curve in the band's columns 1-2 from row r0: from the top, no gap, two numbers a row, first column increasing
Private Function PyPoints(ByVal r0 As Long, ByVal nMax As Long, ys() As Double, ps() As Double, ByRef np As Long, ByVal what As String) As Boolean
    Dim i As Long, a As Variant, b As Variant, ended As Boolean
    ReDim ys(1 To nMax): ReDim ps(1 To nMax): np = 0
    For i = 0 To nMax - 1
        a = BV(r0 + i, 1): b = BV(r0 + i, 2)
        If FdTxt(a) = "" And FdTxt(b) = "" And Not IsError(a) And Not IsError(b) Then
            ended = True
        Else
            PyPoints = True
            If ended Then Err.Raise vbObjectError + 75, , what & ": point row " & i + 1 & " follows an empty row (points from the top, without a gap)."
            If IsError(a) Or IsError(b) Then Err.Raise vbObjectError + 75, , what & ": point row " & i + 1 & " holds an error value."
            If FdTxt(a) = "" Or FdTxt(b) = "" Or Not IsNumeric(a) Or Not IsNumeric(b) Then Err.Raise vbObjectError + 75, , what & ": point row " & i + 1 & " needs two numbers (found '" & FdTxt(a) & "' / '" & FdTxt(b) & "')."
            np = np + 1: ys(np) = CDbl(a): ps(np) = CDbl(b)
            If np > 1 Then
                If ys(np) <= ys(np - 1) Then Err.Raise vbObjectError + 75, , what & ": point " & np & " (" & JN(ys(np)) & ") does not increase (point " & np - 1 & ": " & JN(ys(np - 1)) & ")."
            End If
        End If
    Next i
End Function

Private Function PyNum(ByVal r As Long, ByVal k As Long, ByVal what As String) As Double
    Dim v As Variant
    v = BV(r, k)
    If IsError(v) Then Err.Raise vbObjectError + 76, , what & " (" & PyAddr(r, k) & ") holds an error value."
    If FdTxt(v) = "" Or Not IsNumeric(v) Then Err.Raise vbObjectError + 76, , what & " (" & PyAddr(r, k) & ") must be a number (found '" & FdTxt(v) & "')."
    PyNum = CDbl(v)
End Function

Private Function PyPos(ByVal r As Long, ByVal k As Long, ByVal what As String) As Double
    PyPos = PyNum(r, k, what)
    If PyPos <= 0 Then Err.Raise vbObjectError + 76, , what & " (" & PyAddr(r, k) & ") must be > 0 (found " & JN(PyPos) & ")."
End Function

' secant p(q) / q: straight line between points; at or past the last point the last value (warned past it); below the
' first point: stop (MIDAS_TEMEL PySecant)
Private Function PySecant(ys() As Double, ps() As Double, ByVal np As Long, ByVal q As Double, ByVal what As String) As Double
    Dim i As Long, p As Double
    If q < ys(1) - FD_EPS * Max2(1#, Abs(ys(1))) Then Err.Raise vbObjectError + 77, , what & " = " & JN(q) & " is below the first point (" & JN(ys(1)) & ")."
    If q >= ys(np) Then
        p = ps(np)
        If q > ys(np) * (1 + FD_EPS) Then FWarn what & " = " & JN(q) & " is beyond the last point (" & JN(ys(np)) & "): the last value " & JN(ps(np)) & " is used."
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

' p-y initial (Yay tipi 1, contract 13.2): p1 / y1 of the first point with y > 0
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

' formula check: the sheet's own secant must equal the one computed from the points (MIDAS_TEMEL PyAgree)
Private Sub PyAgree(ByVal r As Long, ByVal k As Long, ByVal kk As Double, ByVal what As String)
    Dim v As Variant
    v = BV(r, k)
    If IsError(v) Or FdTxt(v) = "" Or Not IsNumeric(v) Then Err.Raise vbObjectError + 78, , what & ": the PY sheet shows '" & FdTxt(v) & "' (" & PyAddr(r, k) & ") where the points give " & JN(kk) & ": check the sheet's formulas."
    If Abs(CDbl(v) - kk) > PY_KTOL * Max2(1#, Abs(kk)) Then Err.Raise vbObjectError + 78, , what & ": the PY sheet shows " & JN(CDbl(v)) & " (" & PyAddr(r, k) & ") where the points give " & JN(kk) & ": check the sheet's formulas."
End Sub

' p-y value of the nearest curve to depth d (exactly halfway: the upper curve; MIDAS_TEMEL PyK)
Private Function PyK(ByVal d As Double) As Double
    Dim i As Long, best As Long, bd As Double, dd As Double
    best = 1: bd = Abs(tgPyD(curG, 1) - d)
    For i = 2 To tgPyN(curG)
        dd = Abs(tgPyD(curG, i) - d)
        If dd < bd - FD_EPS Then best = i: bd = dd
    Next i
    If d > tgPyD(curG, tgPyN(curG)) + segL + FD_EPS And lPile > tgPyWL(curG) + FD_EPS Then
        FWarn TgLab(curG) & PierTag() & ": the piles reach " & JN(lPile) & " m, the last p-y curve is at " & JN(tgPyD(curG, tgPyN(curG))) & " m: its value is used below."
        tgPyWL(curG) = lPile
    End If
    PyK = tgPyK(curG, best)
End Function

' t-z value at depth d: the layer whose bottom is deeper than d; below the last layer its value (MIDAS_TEMEL TzK)
Private Function TzK(ByVal d As Double) As Double
    Dim i As Long
    If tgTzN(curG) = 0 Then Exit Function
    For i = 1 To tgTzN(curG)
        If d < tgTzBot(curG, i) - FD_EPS Then TzK = tgTzK(curG, i): Exit Function
    Next i
    If lPile > tgTzWL(curG) + FD_EPS Then
        FWarn TgLab(curG) & PierTag() & ": the t-z layers end at " & JN(tgTzBot(curG, tgTzN(curG))) & " m, the pile shafts reach " & JN(lPile - segL) & " m: the last layer's kz is used below."
        tgTzWL(curG) = lPile
    End If
    TzK = tgTzK(curG, tgTzN(curG))
End Function

' lateral subgrade modulus at depth d below the pile head: first layer whose bottom is deeper (MIDAS_TEMEL LayerK)
Private Function LayerK(ByVal d As Double) As Double
    Dim i As Long
    For i = 1 To tgLayN(curG)
        If d < tgLayD(curG, i) - FD_EPS Then LayerK = tgLayK(curG, i): Exit Function
    Next i
    LayerK = tgLayK(curG, tgLayN(curG))
End Function

' ---- geometry (gate on): after the whole bridge, one footing with its piles per KAZIKLI pier ----
Private Sub BuildFoundations()
    Dim i As Long, gi As Long, r As Double, kv As Variant
    nCnt0 = nCnt: eCnt0 = eCnt
    ReDim rgBuf(1 To 64): nRg = 0
    Set rgM = CreateObject("Scripting.Dictionary"): Set rgS = CreateObject("Scripting.Dictionary")
    ReDim spBuf(1 To 1024): ReDim sprId(1 To 1024): ReDim sprX(1 To 1024): ReDim sprY(1 To 1024): ReDim sprZ(1 To 1024)
    ReDim plN(1 To 4, 1 To 1024): ReDim plThk(1 To 1024): ReDim plP(1 To 1024): ReDim plMt(1 To 1024): ReDim plPsf(1 To 1024)
    For gi = 1 To nTg
        tgSumKh(gi) = 0: tgSumPy(gi) = 0: tgPyWL(gi) = 0: tgTzWL(gi) = 0
    Next gi
    nPg = 0
    If fndOn Then
        ReDim pgPier(1 To nSp): ReDim pgB0(1 To nSp): ReDim pgB1(1 To nSp): ReDim pgP0(1 To nSp): ReDim pgP1(1 To nSp)
        For i = 1 To nSp - 1
            If fdPile(i) Then
                nPg = nPg + 1
                pgPier(nPg) = i: pgB0(nPg) = eCnt + 1: pgP0(nPg) = nPl + 1
                BuildFoundation i
                pgB1(nPg) = eCnt: pgP1(nPg) = nPl
            End If
        Next i
    End If
    ' the pier part ends here (FOUNDATION summary, groups SG_KAZIK / SG_TEMEL); the abutments follow (ABUTMENT GATE)
    nCntP = nCnt: eCntP = eCnt: nPlP = nPl: nSprP = nSpring: nPresP = nPresPl: nThkP = nThk: nPileSecP = nPileSec
    If kaOn Then BuildAbutments
    For Each kv In rgM.Keys
        If rgS.Exists(kv) Then Err.Raise vbObjectError + 57, , "Foundation rigid links: node " & kv & " is a master and a slave (chained links are not allowed)."
    Next kv
    ftRigd = "," & SbJoin(rgBuf, nRg)
    ' MIDAS_TEMEL SpringRatioCheck, per group (and per abutment)
    If fdYay <> 3 Then
        For gi = 1 To nTg + IIf(kaOn, 2, 0)
            If tgLayN(gi) > 0 And tgSumKh(gi) > 0 Then
                r = tgSumPy(gi) / tgSumKh(gi)
                If r > 10 Or r < 0.1 Then FWarn IIf(gi > nTg, "Abutment A", "Group ") & tgNo(gi) & ": the lateral p-y springs (" & YayName() & ") total " & JN(Round(r, 3)) & " times the kh springs of " & "its EK-2 spring group" & ": check that y / z are typed in m (not mm)."
            End If
        Next gi
    End If
End Sub

' the pier being founded: its column section (as MIDAS_KOPRU builds it), its footing columns and its group
Private Sub LoadPier(ByVal i As Long)
    Dim q As Long
    q = pSec(i) - SEC_PIER0 + 1
    cEn = psEn(q): cBoy = psBoy(q): cT = psT(q)
    nCol = pCols(i): sCol = 0
    If nCol > 1 Then sCol = pSpc(i)
    Select Case psTyp(q)
        Case "B"
            secTyp = "KUTU": hollow = True
        Case "SB"
            secTyp = "DIKDORTGEN": hollow = False
        Case "SR"
            secTyp = "DAIRESEL": cBoy = cEn
            hollow = (cT > FD_EPS)
            If hollow Then Err.Raise vbObjectError + 88, , "P" & i & " is DAIRESEL with a wall (Kalinlik " & JN(cT) & " m): its footing link to a hollow round column is not built yet (as MIDAS_TEMEL: solid round, OVAL, KUTU and DIKDORTGEN only)."
        Case "STRK"
            secTyp = "OVAL": hollow = False   ' solid whatever Kalinlik says: the section goes out as the solid STRK (Boy, En)
        Case Else
            Err.Raise vbObjectError + 88, , "P" & i & ": no pile footing rule for the column section '" & psTyp(q) & "'."
    End Select
    curG = fdGrp(i): curPier = i
    fLx = fdBoy(i): fLy = fdEn(i): tFt = fdH(i): pDia = fdD(i)
    nPx = tgNpx(curG): nPy = tgNpy(curG): sPx = tgSpx(curG): sPy = tgSpy(curG)
    lPile = PierL(i): dzPile = tgDz(curG): kvTip = tgKv(curG): fPile = tgFp(curG): hFill = tgHf(curG): gFill = tgGf(curG)
End Sub

' node at (u along Boy, v along the cap) in the frame of pier i, at level z (G7; v alone = CapN)
Private Function FtNode(ByVal i As Long, ByVal u As Double, ByVal v As Double, ByVal z As Double) As Long
    FtNode = AddNode(pxA(i) + u * ryA(i) + v * rxA(i), pyA(i) - u * rxA(i) + v * ryA(i), z)
End Function

' one footing with its piles (MIDAS_TEMEL BuildGeometry, BuildFooting, PierLinkNodes, BuildPiles, PileLinks)
Private Sub BuildFoundation(ByVal i As Long)
    Dim c As Long, nB As Long, o As Variant, j As Long, k As Long, ix As Long, iy As Long, hxO As Double, hyO As Double, zB As Double, zM As Double
    Dim bLin() As Double, bPri() As Long, n(1 To 4) As Long, kv As Variant, lst As String, lk() As Object, pm() As Long, pt() As Long, pc() As Long
    Dim p As Long, s As Long, x As Double, y As Double, a As Long, b As Long, ex As Long, ey As Long, sec As Long, th As Long, w As String
    LoadPier i
    w = "P" & i & " (foundation group " & tgNo(curG) & ")"
    zB = nZ(fdBase(CStr(i) & "|1"))
    zFt = tFt / 2#
    zM = zB - zFt
    cPx = (fLx - (nPx - 1) * sPx) / 2#: cPy = (fLy - (nPy - 1) * sPy) / 2#
    If cPx < pDia / 2# - FD_EPS Or cPy < pDia / 2# - FD_EPS Then Err.Raise vbObjectError + 87, , w & ": the piles (" & nPx & " x " & nPy & " at " & JN(sPx) & " / " & JN(sPy) & " m, D " & JN(pDia) & _
        ") do not fit the footing " & JN(fLx) & " x " & JN(fLy) & " m (edge distance " & JN(Round(cPx, 3)) & " / " & JN(Round(cPy, 3)) & " m < D/2 = " & JN(pDia / 2#) & ")."
    fnP = nPx * nPy
    fnSeg = Int(lPile / dzPile + 0.5): If fnSeg < 1 Then fnSeg = 1
    segL = lPile / fnSeg
    ' columns: centre (0, yc), inside the footing, footprints apart
    ReDim colYc(1 To nCol)
    For c = 1 To nCol: colYc(c) = (c - (nCol + 1) / 2#) * sCol: Next c
    hxO = cBoy / 2#: hyO = cEn / 2#
    If hxO > fLx / 2# + FD_EPS Or Abs(colYc(1)) + hyO > fLy / 2# + FD_EPS Then Err.Raise vbObjectError + 87, , w & ": the column outline (" & JN(cEn) & " x " & JN(cBoy) & " m, " & nCol & " column(s)) does not fit the footing " & JN(fLx) & " x " & JN(fLy) & " m."
    If nCol > 1 And sCol < 2# * hyO - FD_EPS Then Err.Raise vbObjectError + 87, , w & ": column footprints overlap: Kolon Araligi " & JN(sCol) & " m < column width " & JN(2# * hyO) & " m along the cap."
    ' mesh lines along local x (bridge): outline first (LinesFrom takes the first two as the outline)
    nB = 0: ReDim bLin(1 To 64): ReDim bPri(1 To 64)
    PushL bLin, bPri, nB, -fLx / 2#, 2: PushL bLin, bPri, nB, fLx / 2#, 2
    For j = 0 To nPx - 1
        PushPile bLin, bPri, nB, -fLx / 2# + cPx + j * sPx
    Next j
    For Each o In ColOffsets(True)
        PushL bLin, bPri, nB, CDbl(o), 2
    Next o
    LinesFrom bLin, bPri, nB, 1.1 * fdMesh, fxL, nFxL, w & " footing lines along the bridge"
    ' mesh lines along local y (cap)
    nB = 0: ReDim bLin(1 To 64): ReDim bPri(1 To 64)
    PushL bLin, bPri, nB, -fLy / 2#, 2: PushL bLin, bPri, nB, fLy / 2#, 2
    For k = 0 To nPy - 1
        PushPile bLin, bPri, nB, -fLy / 2# + cPy + k * sPy
    Next k
    For c = 1 To nCol
        For Each o In ColOffsets(False)
            PushL bLin, bPri, nB, colYc(c) + CDbl(o), 2
        Next o
    Next c
    LinesFrom bLin, bPri, nB, 1.1 * fdMesh, fyL, nFyL, w & " footing lines along the cap"
    ' footing nodes at the mid-plane and thick plates
    ReDim ftId(1 To nFxL, 1 To nFyL)
    For ix = 1 To nFxL
        For iy = 1 To nFyL
            ftId(ix, iy) = FtNode(i, fxL(ix), fyL(iy), zM)
        Next iy
    Next ix
    th = ThkNo(tFt)
    For ix = 1 To nFxL - 1
        For iy = 1 To nFyL - 1
            n(1) = ftId(ix, iy): n(2) = ftId(ix + 1, iy): n(3) = ftId(ix + 1, iy + 1): n(4) = ftId(ix, iy + 1)
            AddPlateF n, th, (fxL(ix) + fxL(ix + 1)) / 2#, (fyL(iy) + fyL(iy + 1)) / 2#, -hFill * gFill
        Next iy
    Next ix
    ' linked sets (MIDAS_TEMEL PierLinkNodes): hollow = the wall ring, solid = every node inside the outline
    ReDim lk(1 To nCol)
    For c = 1 To nCol
        Set lk(c) = CreateObject("Scripting.Dictionary")
        For ix = 1 To nFxL
            For iy = 1 To nFyL
                If InOutline(fxL(ix), fyL(iy), c, False, FD_LTOL) Then
                    If Not hollow Then
                        lk(c)(ftId(ix, iy)) = 1
                    ElseIf Not InOutline(fxL(ix), fyL(iy), c, True, -FD_LTOL) Then
                        lk(c)(ftId(ix, iy)) = 1
                    End If
                End If
            Next iy
        Next ix
        If lk(c).Count = 0 Then Err.Raise vbObjectError + 87, , w & " column " & c & ": no footing node under it (Temel ag boyu too coarse for the outline)."
    Next c
    For c = 2 To nCol
        For Each kv In lk(c).Keys
            For j = 1 To c - 1
                If lk(j).Exists(kv) Then Err.Raise vbObjectError + 87, , w & ": column footprints overlap: footing node " & kv & " is under columns " & j & " and " & c & "."
            Next j
        Next kv
    Next c
    ' piles (MIDAS_TEMEL BuildPiles): pile p = nPy * i + j, i along local x, j along local y; head at the footing bottom
    sec = PileSec(pDia, fPile)
    ReDim pm(0 To fnP - 1): ReDim pt(0 To fnP - 1): ReDim pc(0 To fnP - 1)
    For j = 0 To nPx - 1
        For k = 0 To nPy - 1
            p = nPy * j + k
            x = -fLx / 2# + cPx + j * sPx: y = -fLy / 2# + cPy + k * sPy
            ex = LineIdx(fxL, nFxL, x): ey = LineIdx(fyL, nFyL, y)
            If ex = 0 Or ey = 0 Then Err.Raise vbObjectError + 87, , w & ": pile " & p + 1 & " is not on a footing node."
            pm(p) = ftId(ex, ey)
            For s = 0 To fnSeg
                b = FtNode(i, x, y, zM - zFt - s * segL)
                NodeAxis b, phiA(i)
                If s = 0 Then
                    pt(p) = b
                Else
                    AddElem MAT_PILE, sec, a, b
                    pierAng(CStr(eCnt)) = -phiA(i)
                End If
                AddSpring b, s * segL, s, j, k
                a = b
            Next s
        Next k
    Next j
    ' rigid links (MIDAS_TEMEL PileLinks + R2): a pile whose footing node is under column c joins that column's list
    For p = 0 To fnP - 1
        pc(p) = 0
        For c = 1 To nCol
            If lk(c).Exists(pm(p)) Then pc(p) = c: Exit For
        Next c
        If pc(p) = 0 Then
            RgNote pm(p), pt(p)
            RgRec pm(p), CStr(pt(p))
        End If
    Next p
    For c = 1 To nCol
        a = fdBase(CStr(i) & "|" & c)
        lst = ""
        For Each kv In SortedLongKeys(lk(c))
            lst = lst & IIf(lst = "", "", ",") & kv
            RgNote a, CLng(kv)
        Next kv
        For p = 0 To fnP - 1
            If pc(p) = c Then lst = lst & "," & pt(p): RgNote a, pt(p)
        Next p
        RgRec a, lst
    Next c
End Sub

' the spring item of one pile node (MIDAS_TEMEL SpringItems, one set); (i, j) = pile grid position, s = level
Private Sub AddSpring(ByVal id As Long, ByVal d As Double, ByVal s As Long, ByVal i As Long, ByVal j As Long)
    Dim sx As Double, sy As Double, sz As Double, kL As Double, rx As Long, ry As Long, kh As Double, khz As Double, m As Long
    If tgLayN(curG) > 0 Then
        kh = LayerK(d) * pDia * segL
        khz = 0
        If s = fnSeg Then khz = kvTip * PI * pDia * pDia / 4#
        tgSumKh(curG) = tgSumKh(curG) + kh
    End If
    rx = nPx - i: If rx > 4 Then rx = 4
    ry = nPy - j: If ry > 4 Then ry = 4
    If fdYay = 3 Then
        sx = kh: sy = kh: sz = khz
    Else
        kL = PyK(d) * segL
        If fdPm = 2 Then
            sx = kL * tgPmAX(curG): sy = kL * tgPmAY(curG)       ' Ortalama: every pile, no row (owner G11)
        Else
            sx = kL * tgPmX(curG, rx): sy = kL * tgPmY(curG, ry)
        End If
        If s = fnSeg Then sz = tgQzK(curG) Else sz = TzK(d) * segL
        tgSumPy(curG) = tgSumPy(curG) + sx
    End If
    nSpring = nSpring + 1
    If nSpring > UBound(sprId) Then
        m = 2 * UBound(sprId)
        ReDim Preserve sprId(1 To m): ReDim Preserve sprX(1 To m): ReDim Preserve sprY(1 To m): ReDim Preserve sprZ(1 To m): ReDim Preserve spBuf(1 To m)
    End If
    sprId(nSpring) = id: sprX(nSpring) = sx: sprY(nSpring) = sy: sprZ(nSpring) = sz
    spBuf(nSpring) = QS(CStr(id)) & ":{""ITEMS"":[{""ID"":1,""TYPE"":""LINEAR"",""GROUP_NAME"":""" & FD_BG & """,""FormType"":0,""SDR"":[" & JN(sx) & "," & JN(sy) & "," & JN(sz) & ",0,0,0]," & _
        """F_S"":[false,false,false,false,false,false],""DAMPING"":false,""Cr"":[0,0,0,0,0,0],""EFFAREA"":0,""DK"":[0,0,0]}]}"
End Sub

' plate n1..n4 (normal up, as MIDAS_TEMEL AddPlate) with its fill pressure when its centre (cu, cv) is outside the outer
' outline of every column (MIDAS_TEMEL FillPlate)
Private Sub AddPlateF(n() As Long, ByVal th As Long, ByVal cu As Double, ByVal cv As Double, ByVal pEv As Double)
    Dim ax As Double, ay As Double, bx As Double, by As Double, t As Long, c As Long, m As Long, outside As Boolean
    ax = nX(n(2)) - nX(n(1)): ay = nY(n(2)) - nY(n(1))
    bx = nX(n(4)) - nX(n(1)): by = nY(n(4)) - nY(n(1))
    If ax * by - ay * bx < 0 Then t = n(2): n(2) = n(4): n(4) = t
    nPl = nPl + 1
    PlGrow
    For t = 1 To 4: plN(t, nPl) = n(t): Next t
    plThk(nPl) = th: plMt(nPl) = 3: plPsf(nPl) = 0
    outside = True
    For c = 1 To nCol
        If InOutline(cu, cv, c, False, 0) Then outside = False: Exit For
    Next c
    plP(nPl) = 0
    If outside And Abs(pEv) > FD_EPS Then plP(nPl) = pEv: nPresPl = nPresPl + 1
End Sub

Private Sub RgNote(ByVal master As Long, ByVal slave As Long)
    rgM(master) = 1
    If rgS.Exists(slave) Then Err.Raise vbObjectError + 57, , "Foundation rigid links: node " & slave & " would be a slave twice."
    rgS(slave) = master
End Sub

Private Sub RgRec(ByVal master As Long, ByVal lst As String)
    SbPush rgBuf, nRg, QS(CStr(master)) & ":{""ITEMS"":[{""ID"":1,""GROUP_NAME"":""" & FD_BG & """,""DOF"":111111,""S_NODE"":[" & lst & "]}]}"
End Sub

Private Function LineIdx(arr() As Double, ByVal n As Long, ByVal v As Double) As Long
    Dim k As Long
    For k = 1 To n
        If Abs(arr(k) - v) <= FD_LTOL Then LineIdx = k: Exit Function
    Next k
End Function

' thickness record of t with offset off (abutment back / ear walls), named pre & k (pier footings TEMEL_k)
Private Function ThkNo(ByVal t As Double, Optional ByVal off As Double = 0, Optional ByVal pre As String = "TEMEL_") As Long
    Dim k As Long
    For k = 1 To nThk
        If Abs(thkV(k) - t) < 0.0000001 And Abs(thkO(k) - off) < 0.0000001 And thkP(k) = pre Then ThkNo = k: Exit Function
    Next k
    nThk = nThk + 1
    If nThk = 1 Then
        ReDim thkV(1 To 8): ReDim thkO(1 To 8): ReDim thkP(1 To 8)
    ElseIf nThk > UBound(thkV) Then
        ReDim Preserve thkV(1 To 2 * UBound(thkV)): ReDim Preserve thkO(1 To UBound(thkV)): ReDim Preserve thkP(1 To UBound(thkV))
    End If
    thkV(nThk) = t: thkO(nThk) = off: thkP(nThk) = pre
    ThkNo = nThk
End Function

' pile section of diameter d and EQ factor f (Sismik SECF per section)
Private Function PileSec(ByVal d As Double, ByVal f As Double) As Long
    Dim k As Long
    For k = 1 To nPileSec
        If Abs(pkD(k) - d) < 0.0000001 And Abs(pkF(k) - f) < 0.0000001 Then PileSec = SEC_PILE0 + k: Exit Function
    Next k
    nPileSec = nPileSec + 1
    If nPileSec = 1 Then
        ReDim pkD(1 To 8): ReDim pkF(1 To 8)
    ElseIf nPileSec > UBound(pkD) Then
        ReDim Preserve pkD(1 To 2 * UBound(pkD)): ReDim Preserve pkF(1 To 2 * UBound(pkF))
    End If
    pkD(nPileSec) = d: pkF(nPileSec) = f
    PileSec = SEC_PILE0 + nPileSec
End Function

' ---- copies of the MIDAS_TEMEL 2026-12-21a mesh rules (EPS = FD_EPS, mesh = the window's Temel ag boyu) ----
' offsets of the column mesh lines from the column centre (outer and inner outline); alongX = lines across local x
Private Function ColOffsets(ByVal alongX As Boolean) As Variant
    Dim h As Double, o As Double, ri As Double, a() As Double, n As Long
    ReDim a(1 To 8)
    Select Case secTyp
        Case "KUTU", "DIKDORTGEN"
            h = IIf(alongX, cBoy, cEn) / 2#
            PushV a, n, -h: PushV a, n, h
            If hollow Then PushV a, n, -(h - cT): PushV a, n, h - cT
        Case "DAIRESEL"
            h = cEn / 2#
            PushV a, n, -h: PushV a, n, h: PushV a, n, -h / Sqr(2#): PushV a, n, h / Sqr(2#)
            If hollow Then
                ri = h - cT
                PushV a, n, -ri: PushV a, n, ri: PushV a, n, -ri / Sqr(2#): PushV a, n, ri / Sqr(2#)
            End If
        Case "OVAL"
            h = IIf(alongX, cBoy, cEn) / 2#
            o = h - Min2(cBoy, cEn) / 2#
            PushV a, n, -h: PushV a, n, h
            If o > FD_EPS Then PushV a, n, -o: PushV a, n, o
            ' 45-degree points of the round ends, as DAIRESEL (owner 2026-12-21)
            ri = Min2(cBoy, cEn) / 2# / Sqr(2#)
            PushV a, n, -(o + ri): PushV a, n, o + ri
    End Select
    ReDim Preserve a(1 To n)
    ColOffsets = a
End Function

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

' sorted unique lines inside [first, last of the outline], each gap in round(gap / stp) parts. Priority 2 = outline and
' columns, 1 = pile axis, 0 = pile-square line. A pile-square line closer than 0.2 x mesh to another line is snapped onto
' it (no sliver plates); two such close lines of priority >= 1 are both kept and reported.
Private Sub LinesFrom(bLin() As Double, bPri() As Long, ByVal nB As Long, ByVal stp As Double, out() As Double, ByRef nOut As Long, ByVal what As String)
    Dim i As Long, j As Long, t As Double, tp As Long, k As Long, lo As Double, hi As Double, w() As Double, wp() As Long, nW As Long
    Dim tol As Double, nSnap As Long, nClose As Long, mv As Double, mvMax As Double
    lo = bLin(1): hi = bLin(2)
    tol = 0.2 * fdMesh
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
        If bLin(i) >= Min2(lo, hi) - FD_EPS And bLin(i) <= Max2(lo, hi) + FD_EPS Then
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
    If nSnap > 0 Then FWarn what & ": " & nSnap & " pile-square mesh line(s) closer than " & JN(tol) & " m to another line snapped onto it (largest move " & JN(Round(mvMax, 3)) & " m)."
    If nClose > 0 Then FWarn what & ": " & nClose & " pair(s) of outline / pile lines closer than " & JN(tol) & " m; the narrow plates between them are kept."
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

' ---- payloads (gate on): the large tables in chunks of FD_CHUNK records, the bridge records as the Sabit model writes them ----
Private Sub FndNodePayloads()
    Dim buf() As String, nb As Long, i As Long
    ReDim buf(1 To FD_CHUNK)
    For i = 1 To nCnt
        SbPush buf, nb, QS(CStr(i)) & ":{""X"":" & JN(nX(i)) & ",""Y"":" & JN(nY(i)) & ",""Z"":" & JN(nZ(i)) & "}"
        If nb = FD_CHUNK Then Add "db/NODE", "{""Assign"":{" & SbJoin(buf, nb) & "}}": nb = 0
    Next i
    If nb > 0 Then Add "db/NODE", "{""Assign"":{" & SbJoin(buf, nb) & "}}"
End Sub

' beams 1..eCnt (bridge, then piles), then the footing plates eCnt + 1 .. eCnt + nPl (material 3, thickness k, thick plate)
Private Sub FndElemPayloads()
    Dim buf() As String, nb As Long, i As Long, k As Long
    ReDim buf(1 To FD_CHUNK)
    For i = 1 To eCnt
        SbPush buf, nb, QS(CStr(i)) & ":{""TYPE"":""BEAM"",""MATL"":" & eMat(i) & ",""SECT"":" & eSec(i) & _
            ",""NODE"":[" & eN1(i) & "," & eN2(i) & ",0,0,0,0,0,0],""ANGLE"":" & JN(IIf(pierAng.Exists(CStr(i)), pierAng(CStr(i)), 0)) & ",""STYPE"":0}"
        If nb = FD_CHUNK Then Add "db/ELEM", "{""Assign"":{" & SbJoin(buf, nb) & "}}": nb = 0
    Next i
    For k = 1 To nPl
        SbPush buf, nb, QS(CStr(eCnt + k)) & ":{""TYPE"":""PLATE"",""MATL"":" & plMt(k) & ",""SECT"":" & plThk(k) & ",""NODE"":[" & plN(1, k) & "," & plN(2, k) & "," & plN(3, k) & "," & plN(4, k) & ",0,0,0,0],""ANGLE"":0,""STYPE"":3}"
        If nb = FD_CHUNK Then Add "db/ELEM", "{""Assign"":{" & SbJoin(buf, nb) & "}}": nb = 0
    Next k
    If nb > 0 Then Add "db/ELEM", "{""Assign"":{" & SbJoin(buf, nb) & "}}"
End Sub

Private Sub FndSkewPayloads()
    Dim buf() As String, nb As Long, k As Variant
    If nodeAng.Count = 0 Then Exit Sub
    ReDim buf(1 To FD_CHUNK)
    For Each k In SortedLongKeys(nodeAng)
        SbPush buf, nb, QS(CStr(k)) & ":{""iMETHOD"":1,""ANGLE_X"":0,""ANGLE_Y"":0,""ANGLE_Z"":" & JN(nodeAng(CLng(k))) & "}"
        If nb = FD_CHUNK Then Add "db/SKEW", "{""Assign"":{" & SbJoin(buf, nb) & "}}": nb = 0
    Next k
    If nb > 0 Then Add "db/SKEW", "{""Assign"":{" & SbJoin(buf, nb) & "}}"
End Sub

Private Sub FndSprPayloads()
    Dim buf() As String, nb As Long, k As Long
    ReDim buf(1 To FD_CHUNK)
    For k = 1 To nSpring
        SbPush buf, nb, spBuf(k)
        If nb = FD_CHUNK Then Add "db/NSPR", "{""Assign"":{" & SbJoin(buf, nb) & "}}": nb = 0
    Next k
    If nb > 0 Then Add "db/NSPR", "{""Assign"":{" & SbJoin(buf, nb) & "}}"
End Sub

' EV: -(fill height x unit weight) in local z (down) on the fill plates, requests cut by size (MIDAS_TEMEL R3)
Private Sub FndPresPayloads()
    Dim buf() As String, nb As Long, k As Long, rec As String, curLen As Double
    ReDim buf(1 To 64)
    For k = 1 To nPl
        rec = ""
        If plP(k) <> 0 Then
            rec = QS(CStr(eCnt + k)) & ":{""ITEMS"":[{""ID"":1,""LCNAME"":""EV"",""GROUP_NAME"":"""",""CMD"":""PRES"",""ELEM_TYPE"":""PLATE"",""FACE_EDGE_TYPE"":""FACE"",""DIRECTION"":""LZ"",""FORCES"":[" & JN(plP(k)) & ",0,0,0,0]}]}"
        ElseIf kaOn Then
            If kaPr.Exists(k) Then rec = QS(CStr(eCnt + k)) & ":{""ITEMS"":[" & kaPr(k) & "]}"     ' EH on an abutment wall
        End If
        If rec <> "" Then
            If nb > 0 And curLen + Len(rec) > FD_PRES_BYTES Then
                Add "db/PRES", "{""Assign"":{" & SbJoin(buf, nb) & "}}"
                ReDim buf(1 To 64): nb = 0: curLen = 0
            End If
            SbPush buf, nb, rec
            curLen = curLen + Len(rec) + 1
        End If
    Next k
    If nb > 0 Then Add "db/PRES", "{""Assign"":{" & SbJoin(buf, nb) & "}}"
End Sub

Private Function FndPileSect() As String
    Dim k As Long, s As String
    For k = 1 To nPileSec
        s = s & "," & DbSect(SEC_PILE0 + k, "KAZIK_" & k, SectHead2("CC", 0, 0), "SR", JN(pkD(k)) & ",0,0,0,0,0,0,0,0,0")
    Next k
    FndPileSect = s
End Function

Private Function FndThik() As String
    Dim k As Long, s As String
    For k = 1 To nThk
        s = s & IIf(k = 1, "", ",") & QS(CStr(k)) & ":{""NAME"":" & QS(thkP(k) & k) & ",""TYPE"":""VALUE"",""bINOUT"":false,""T_IN"":" & JN(thkV(k)) & ",""T_OUT"":0," & _
            IIf(Abs(thkO(k)) > FD_EPS, """OFFSET"":2,""O_VALUE"":" & JN(thkO(k)), """OFFSET"":0,""O_VALUE"":0") & "}"
    Next k
    FndThik = "{""Assign"":{" & s & "}}"
End Function

' groups of the foundation elements; 8.. = one pile and one footing group per KAZIKLI pier (owner 2026-12-18, read by MIDAS_KINEMATIK)
Private Function FndGrup() As String
    Dim k As Long
    If fndOn Then FndGrup = ",""4"":{""NAME"":""SG_KAZIK"",""P_TYPE"":0,""E_LIST"":[" & Seq(eCnt0 + 1, eCntP) & "]},""5"":{""NAME"":""SG_TEMEL"",""P_TYPE"":0,""E_LIST"":[" & Seq(eCnt + 1, eCnt + nPlP) & "]}"
    If kaOn Then FndGrup = FndGrup & ",""6"":{""NAME"":""SG_KA_KAZIK"",""P_TYPE"":0,""E_LIST"":[" & Seq(eCntP + 1, eCnt) & "]},""7"":{""NAME"":""SG_KENARAYAK"",""P_TYPE"":0,""E_LIST"":[" & Seq(eCnt + nPlP + 1, eCnt + nPl) & "]}"
    If fndOn Then
        For k = 1 To nPg
            FndGrup = FndGrup & ",""" & 6 + 2 * k & """:{""NAME"":""SG_KAZIK_P" & pgPier(k) & """,""P_TYPE"":0,""E_LIST"":[" & Seq(pgB0(k), pgB1(k)) & "]},""" & _
                7 + 2 * k & """:{""NAME"":""SG_TEMEL_P" & pgPier(k) & """,""P_TYPE"":0,""E_LIST"":[" & Seq(eCnt + pgP0(k), eCnt + pgP1(k)) & "]}"
        Next k
    End If
End Function

' tables a foundation build adds that the fixed list does not clear, when the open model holds them
Private Function CleanProbe() As String
    Dim t As Variant, resp As String, s As String
    For Each t In Array("PRES", "THIK", "PSSF", "NMAS")
        If Api("GET", "db/" & t, "", resp) Then
            If TableHasRecords(resp, CStr(t)) Then s = s & "|" & t & "|"
        End If
    Next t
    CleanProbe = s
End Function

' ---- read-back (gate on) ----
' every pile spring against the payload; the answer is parsed once (about 10,000 records on a whole bridge)
Private Function FndSpringCheck() As String
    Dim resp As String, p As Long, q As Long, a As Long, b As Long, nxt As Long, key As String, got As Object, i As Long, k As Long
    Dim nums As Variant, v As Double, w As Double, nCmp As Long, nBad As Long, nMiss As Long, bad As String, r As String
    If Not Api("GET", "db/NSPR", "", resp) Then FndSpringCheck = "  pile springs: FAIL (db/NSPR not readable)" & vbCrLf: Exit Function
    resp = Replace(Replace(Replace(resp, " ", ""), vbCr, ""), vbLf, "")
    Set got = CreateObject("Scripting.Dictionary")
    p = InStr(1, resp, ":{""ITEMS"":[", vbBinaryCompare)
    Do While p > 1
        q = InStrRev(resp, """", p - 2)
        key = Mid$(resp, q + 1, p - q - 2)
        nxt = InStr(p + 11, resp, ":{""ITEMS"":[", vbBinaryCompare)
        a = InStr(p, resp, """SDR"":[", vbBinaryCompare)
        If a > 0 And (nxt = 0 Or a < nxt) Then
            b = InStr(a, resp, "]", vbBinaryCompare)
            got(key) = Mid$(resp, a + 7, b - a - 7)
        End If
        p = nxt
    Loop
    r = "  pile springs " & got.Count & " / " & nSpring & IIf(got.Count = nSpring, "", "  FAIL") & vbCrLf
    For i = 1 To nSpring
        If got.Exists(CStr(sprId(i))) Then
            nums = Split(got(CStr(sprId(i))), ",")
            For k = 1 To 3
                v = Val(nums(k - 1)): w = Choose(k, sprX(i), sprY(i), sprZ(i))
                nCmp = nCmp + 1
                If Abs(v - w) > 0.000001 * Max2(1#, Abs(w)) Then
                    nBad = nBad + 1
                    If Len(bad) < 200 Then bad = bad & " " & sprId(i) & "/" & k
                End If
            Next k
        Else
            nMiss = nMiss + 1
        End If
    Next i
    FndSpringCheck = r & "  spring values " & nCmp & " compared, " & nBad & " differ" & IIf(nMiss > 0, ", " & nMiss & " pile node(s) missing in the read-back", "") & IIf(nBad + nMiss > 0, "  FAIL" & bad, "") & vbCrLf
End Function

Private Function FndReadBack() As String
    Dim resp As String, n As Long, r As String, k As Long
    Prog "read-back foundation"
    r = FndSpringCheck()
    If Api("GET", "db/PRES", "", resp) Then
        n = CountOf(Replace(resp, " ", ""), """ITEMS"":")
        k = nPresPl + IIf(kaOn, kaNEh, 0)
        r = r & IIf(EhOn(), "  fill and wall pressures ", "  footing fill pressures ") & n & " / " & k & IIf(n = k, "", "  FAIL") & vbCrLf
    Else
        r = r & "  footing fill pressures: FAIL (db/PRES not readable)" & vbCrLf
    End If
    If Api("GET", "db/THIK", "", resp) Then
        n = CountOf(Replace(resp, " ", ""), """T_IN"":")
        r = r & "  footing thickness records " & n & " / " & nThk & IIf(n = nThk, "", "  FAIL") & vbCrLf
    Else
        r = r & "  footing thickness records: FAIL (db/THIK not readable)" & vbCrLf
    End If
    If kaOn Then
        If Api("GET", "db/NMAS", "", resp) Then
            n = CountOf(Replace(resp, " ", ""), """mY"":")
            r = r & "  abutment nodal masses " & n & " / " & kaNMas & IIf(n = kaNMas, "", "  FAIL") & vbCrLf
        Else
            r = r & "  abutment nodal masses: FAIL (db/NMAS not readable)" & vbCrLf
        End If
        If Api("GET", "db/PSSF", "", resp) Then
            n = CountOf(Replace(resp, " ", ""), """AXIAL_X"":")
            r = r & "  abutment wall stiffness factors " & n & " / " & kaNPs & IIf(n = kaNPs, "", "  FAIL") & vbCrLf
        Else
            r = r & "  abutment wall stiffness factors: FAIL (db/PSSF not readable)" & vbCrLf
        End If
    End If
    FndReadBack = r
End Function

Private Function FndSummary() As String
    Dim gi As Long, s As String
    If Not fndOn Then Exit Function
    s = vbCrLf & "FOUNDATION (Temel Kazik grubu): " & nFnd & " KAZIKLI pier(s) on pile groups, the other piers " & IIf(kaOn, "fixed", "and the abutments fixed") & "; Yay tipi " & YayName() & "; Pm " & PmName() & "; footing mesh " & JN(fdMesh) & " m" & vbCrLf
    For gi = 1 To nTg
        s = s & "  group " & tgNo(gi) & IIf(tgName(gi) = "", "", " " & tgName(gi)) & " (" & tgPiers(gi) & "): " & tgNpx(gi) & " x " & tgNpy(gi) & " piles at " & JN(tgSpx(gi)) & " / " & JN(tgSpy(gi)) & " m, " & _
            JN(tgL(gi)) & " m in " & JN(tgDz(gi)) & " m elements, EQ factor " & JN(tgFp(gi)) & ", fill " & JN(tgHf(gi)) & " m x " & JN(tgGf(gi)) & " kN/m3, " & _
            IIf(fdYay = 3, tgLayN(gi) & " kh layer(s)", tgPyN(gi) & " p-y curve(s), " & tgTzN(gi) & " t-z layer(s), Q-z" & _
            IIf(fdPm = 2, ", Pm ortalama X " & JN(tgPmAX(gi)) & " / Y " & JN(tgPmAY(gi)), "")) & vbCrLf
    Next gi
    s = s & "  added " & nCntP - nCnt0 & " nodes (footings + piles) and " & eCntP - eCnt0 + nPlP & " elements (" & eCntP - eCnt0 & " pile beams, " & nPlP & " footing plates); model total " & nCnt & " nodes, " & eCnt + nPl & " elements" & vbCrLf & _
        "  " & nSprP & " pile node springs (LINEAR, " & FD_BG & ", node axes of the pier frame), " & nPileSecP & " pile section(s), " & nThkP & " footing thickness(es); EV fill on " & nPresP & " plate(s)" & _
        IIf(EvOn(), ", EV factors " & FacList(), "") & vbCrLf & "  " & tyStamp
    FndSummary = s
End Function

' ============================================================================
'  ABUTMENT GATE (owner 2026-12-04, docs/global-input/bridge-abutment-gate-plan.md: Q1-Q8, window option A, S3 polls
'  P1-P8). Window field Kenar ayak (Sismik) = Sabit (default: abutment bearing bottoms fixed, payloads as 2026-12-03a) /
'  Kazikli model (seismic model only, independent of Temel): every KAZIKLI abutment of the sheet KA_YAY (pulled from the
'  closed KA1 / KA2 workbooks by KA_YAY_CEK) is built as a regular cantilever abutment (stem, back wall, wing walls, ear
'  walls, footing plates, piles: the MIDAS_KENARAYAK 2026-11-19d geometry through the KA_GEO port below) under its bearings:
'    frame    stem mid-plane on the bearing line, seat at the bearing-bottom level, local +y = +chord of span 1 at A1,
'             -chord of the last span at A2, skew = skA of the axis (KA_VEREVLIK only compared); every abutment node is
'             new, never merged with a bridge node (a place shared with a deck or bearing node is counted, kept apart)
'    seat     (owner 2026-12-04, P1 changed to the example model models/ALT_1AS_PY_OAT+KAT.mct) one rigid link per
'             abutment, DOF 111111, group BG_TEMEL: master = a new node at the centre of the stem top, slaves = every
'             bearing bottom of the axis (no Fix1) and every stem-top node from wing-wall axis to wing-wall axis; the
'             mesh stays regular (no girder lines); a bearing beyond a wing-wall axis is only reported
'    material weightless MAT_PILE (pier concrete E, DEN 0) for walls, footing and piles; walls PSSF = KA_RIJITLIK_PLAK
'             (empty = 0.5) on all 8 factors with no boundary group (as this model's SECF); footing unreduced; piles
'             Iyy = Izz x KA_RIJITLIK_KAZIK (SECF per pile section)
'    masses   db/NMAS mY only (Q2, TKDY 7.1.3(c)): each plate's volume x G_BIRIM_AGIRLIK_BETONARME / g shared equally to
'             its nodes (P3), plus half the enclosed fill: 0.5 x G_GRANULER_DOLGU x (KA_PERDE_YUKSEKLIK + KA_ALIN_YUKSEKLIK)
'             x clear width between the wing walls x heel along the wings (KA_ARKA_GENISLIK / cos skew: the parallelogram
'             on a skew) / g, equal on every stem node between the wing walls' inner faces (Q1, Q3, P2)
'    loads    the same plate weights as DC nodal loads (P3); EV = KA_P_EV on the heel plates between the wing walls and
'             KA_P_EV_ON on the toe (P4, the MIDAS_KENARAYAK rule) in case EV, in the P-Delta and in the TKDY / H-TKDY
'             combinations at the T_YUK_KATSAYI factors of TEMEL_YAY (P5, read from TEMEL_YAY also when Temel = Sabit);
'    EH       (owner 2026-12-17, replaces 'no EH' of Q7) pressures of the MIDAS_KENARAYAK rule in local z of the wall
'             plates, away from the fill: case EHA = KA_P_EHA x depth on stem, back wall, ear walls and the wing walls
'             beside the fill; EH-EQX = KA_P_EQX - KA_P_EQ_EGIM x depth on stem and back wall; EH-EQY+ / EH-EQY- = KA_P_EQY
'             - KA_P_EQ_EGIM x depth on the wing and ear wall that is pushed toward global +Y / -Y. Combination EH-EQY =
'             envelope of the two. Members of H-TKDY-EQ-Y-1..4 only: EHA x 1, EH-EQX x the second direction factor,
'             EH-EQY x 1 (window field Enine dinamik itki = Var); not in TKDY, not in the P-Delta, not converted to mass
'    springs  the window's Yay tipi and Pm on the abutment piles (Q6): p-y / t-z / Q-z from the abutment's PY band in
'             KA_YAY (band X = boyuna, Y = enine), Lineer kh from KA_ZEMIN_TABAKA and KA_KAZIK_UC_KV (EK-2 since 2026-12-14a); node axes along the
'             end-span chord; Pm Satir: row 1 along the bridge = the toe row (away from the fill), across = the largest
'             local y (P6)
'  A YUZEYSEL abutment, or one with no KA file (YOK), stays fixed with a warning (P7). Groups SG_KA_KAZIK / SG_KENARAYAK;
'  the pier groups SG_KAZIK / SG_TEMEL keep only the piers. PJCF tag '; KA ...' (alone) or '... KA' after '; Kazik ...'.
' ============================================================================
Private Function KaSlots() As Long
    If kaReq = 1 And seisMode And Not rtiMode Then KaSlots = 2
End Function

' axis -> modelled abutment (1 = A1 at axis 0, 2 = A2 at axis nSp), 0 = fixed
Private Function KaAxis(ByVal ax As Long) As Long
    If Not kaOn Then Exit Function
    If ax = 0 Then
        If kaMod(1) Then KaAxis = 1
    ElseIf ax = nSp Then
        If kaMod(2) Then KaAxis = 2
    End If
End Function

' every build starts from an empty abutment model (module values persist between calls in one Excel session)
Private Sub KaReset()
    kaNLo(1) = 0: kaNLo(2) = 0: kaNCo = 0: kaNMas = 0: kaNPs = 0: kaNEv = 0: kaNEh = 0
    Set kaPr = CreateObject("Scripting.Dictionary")
    Erase kaRes
    ReDim kaLo(1 To 2, 1 To 64): ReDim kaLoY(1 To 2, 1 To 64)
    Set kaW = CreateObject("Scripting.Dictionary"): Set kaF = CreateObject("Scripting.Dictionary")
    nCntP = 0: eCntP = 0: nPlP = 0: nSprP = 0: nPresP = 0: nThkP = 0: nPileSecP = 0
End Sub

' bearing bottom lo of girder offset yj (BearingLine) at a modelled abutment
Private Sub KaLoAdd(ByVal side As Long, ByVal lo As Long, ByVal yj As Double)
    kaNLo(side) = kaNLo(side) + 1
    If kaNLo(side) > UBound(kaLo, 2) Then
        ReDim Preserve kaLo(1 To 2, 1 To 2 * UBound(kaLo, 2)): ReDim Preserve kaLoY(1 To 2, 1 To UBound(kaLo, 2))
    End If
    kaLo(side, kaNLo(side)) = lo: kaLoY(side, kaNLo(side)) = yj
End Sub

' ---- inputs (gate on only) ----
Private Function KyRange(wb As Workbook, ByVal nm As String) As Range
    On Error Resume Next
    Set KyRange = wb.Names(nm).RefersToRange
    On Error GoTo 0
    If KyRange Is Nothing Then Err.Raise vbObjectError + 90, , "Kenar ayak Kazikli model: the name " & nm & " (sheet " & KY_SHEET & ") is missing: run the pull tool KA_YAY_CEK (Kenar ayak yaylari) first."
End Function

' KA_YAY (KA_YAY_CEK 2026-12-04b): stamp rows M_KY_DAMGA (A1, A2), key rows M_KY_KA (A key, B A1, C A2), PY bands at
' columns 1 (A1) and 1 + PY_BW (A2) with the abutment number in the header row M_KY_PY; the stops come before anything
' is sent
Private Sub ReadAbutments(wb As Workbook)
    Dim ws As Worksheet, rP As Range, rS As Range, rK As Range, side As Long, st As String, k As Long, gi As Long, col As Long
    Dim keys As Object, kk As Variant, pth As String, v As Variant, t0 As Double, tf As Double, pull As String, needEv As Boolean
    kaOn = False: kaMod(1) = False: kaMod(2) = False: kaStamp = ""
    If KaSlots() = 0 Then Exit Sub
    If fdYay < 1 Or fdYay > 3 Then Err.Raise vbObjectError + 80, , "Yay tipi must be 1 (p-y initial), 2 (secant) or 3 (linear kh); found " & fdYay & "."
    If fdPm < 1 Or fdPm > 2 Then Err.Raise vbObjectError + 80, , "Pm must be 1 (Satir) or 2 (Ortalama); found " & fdPm & "."
    If kaMesh < 0.1 Then Err.Raise vbObjectError + 90, , "Kenar ayak ag boyu = " & JN(kaMesh) & " m is too small (0.1 m at least)."
    On Error Resume Next
    Set ws = wb.Worksheets(KY_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then Err.Raise vbObjectError + 90, , "Kenar ayak Kazikli model needs the hidden sheet " & KY_SHEET & " (abutment inputs of the KA workbooks, springs of EK-2): run the pull tool KA_YAY_CEK (Kenar ayak yaylari) first."
    Set rP = KyRange(wb, "M_KY_PY"): Set rS = KyRange(wb, "M_KY_DAMGA"): Set rK = KyRange(wb, "M_KY_KA")
    Set keys = CreateObject("Scripting.Dictionary"): keys.CompareMode = vbTextCompare
    For k = 1 To rK.Rows.Count
        If FdTxt(rK.Cells(k, 1).Value) <> "" Then keys(FdTxt(rK.Cells(k, 1).Value)) = k
    Next k
    ' abutment type of each end, also of an end without a file (stage B4: a type at both ends shares one design end)
    For side = 1 To 2
        kaTyp(side) = ""
        If rS.Columns.Count >= 10 Then kaTyp(side) = UCase$(Replace(FdTxt(rS.Cells(side, 10).Value), " ", ""))
    Next side
    For side = 1 To 2
        st = FdFold(FdTxt(rS.Cells(side, 6).Value))
        If st = "" Or st = "YOK" Then
            FWarn "Kenar ayak A" & side & ": no KA file in " & KY_SHEET & " (" & IIf(st = "", "never pulled", "YOK") & "), so its bearing bottoms stay fixed."
        ElseIf st <> TYPE_PILED Then
            FWarn "Kenar ayak A" & side & " is " & st & " (KA_TEMEL_TIPI), not KAZIKLI: its bearing bottoms stay fixed (owner P7)."
        Else
            ' stamp: the KA file must not be newer than the pull (the TEMEL_YAY rule)
            pth = FdTxt(rS.Cells(side, 2).Value)
            v = rS.Cells(side, 3).Value
            If VarType(v) = vbDate Then
                t0 = CDbl(v)
            ElseIf IsNumeric(v) And Not IsEmpty(v) And Not IsError(v) Then
                t0 = CDbl(v)
            Else
                Err.Raise vbObjectError + 91, , KY_SHEET & ": the stamp of A" & side & " (M_KY_DAMGA) holds no KA file time: run KA_YAY_CEK again."
            End If
            If Len(pth) > 0 Then
                tf = 0
                On Error Resume Next
                If Len(Dir$(pth)) > 0 Then tf = CDbl(FileDateTime(pth))
                On Error GoTo 0
                If tf > t0 + 1# / 86400# Then Err.Raise vbObjectError + 91, , "The KA file of A" & side & " was saved after the pull: pull again (KA_YAY_CEK). " & pth & " was saved " & Format(tf, "yyyy-mm-dd hh:nn:ss") & _
                    ", " & KY_SHEET & " holds its save of " & Format(t0, "yyyy-mm-dd hh:nn:ss") & "."
            End If
            v = rS.Cells(side, 4).Value
            If VarType(v) = vbDate Then
                pull = Format(v, "yyyy-mm-dd hh:nn")
            Else
                pull = FdTxt(v)
            End If
            kaStamp = kaStamp & IIf(kaStamp = "", "", "; ") & "A" & side & " pulled " & pull & " from " & Mid$(pth, InStrRev(pth, "\") + 1) & " (save " & Format(t0, "yyyy-mm-dd hh:nn") & ")"
            KaTypeCheck wb, side
            KyEk2Stamp rS, side   ' every Yay tipi (D15: kh layers and tip kv from EK-2 too)
            Set kaV(side) = CreateObject("Scripting.Dictionary"): kaV(side).CompareMode = vbTextCompare
            For Each kk In keys.Keys
                kaV(side)(kk) = rK.Cells(keys(kk), 1 + side).Value
            Next kk
            kaMod(side) = True
        End If
    Next side
    If Not (kaMod(1) Or kaMod(2)) Then
        FWarn "Kenar ayak Kazikli model: no KAZIKLI abutment in " & KY_SHEET & ", so the model is the Sabit one."
        Exit Sub
    End If
    kaOn = True
    kaGFill = Num(NmRange(wb, "G_GRANULER_DOLGU").Cells(1).Value, "G_GRANULER_DOLGU (fill unit weight of the abutment fill mass)")
    If kaGFill <= 0 Then Err.Raise vbObjectError + 93, , "G_GRANULER_DOLGU must be > 0."
    ' spring groups: the pier groups first (TgAlloc nFnd + 2 in ReadTemelYay), the abutments after them
    If Not fndOn Then
        nTg = 0
        TgAlloc 2
    End If
    For side = 1 To 2
        If kaMod(side) Then
            gi = nTg + side: kaG(side) = gi
            KaReadSide side, gi, wb
            If fdYay <> 3 Then
                col = 1 + (side - 1) * PY_BW
                If NumOr0(ws.Cells(rP.Row, col).Value) <> side Then Err.Raise vbObjectError + 92, , KY_SHEET & ": the PY band of A" & side & " (column " & col & ") does not hold " & side & " in its header row (M_KY_PY): pull again."
                If Not ReadBand(gi, ws, col) Then Err.Raise vbObjectError + 92, , "Yay tipi " & YayName() & " needs the p-y curves of the abutment piles, but the PY band of A" & side & " in " & KY_SHEET & _
                    " holds no p-y curve: fill the band of type " & KaTypName(side) & " in the PY sheet of EK-2 and pull again (KA_YAY_CEK), or pick Lineer kh."
            End If
            If Abs(kaPEv(side)) > FD_EPS Or Abs(kaPEvOn(side)) > FD_EPS Then needEv = True
        End If
    Next side
    ' EV factors (owner P5): the TEMEL_YAY table whenever either gate is on (with Temel = Kazik grubu ReadTemelYay set them)
    If needEv And Not fndOn Then KaTyFactors wb
End Sub

' a type used at both ends (both stamps carry it, KA_YAY_CEK 2026-12-11a)
Private Function KaShared() As Boolean
    KaShared = (kaTyp(1) <> "" And kaTyp(1) = kaTyp(2))
End Function

Private Function KaTypName(ByVal side As Long) As String
    If kaTyp(side) = "" Then KaTypName = "KA" & side Else KaTypName = kaTyp(side)
End Function

' the end's type in G_KA_TIPI (main workbook; no name or an empty cell = KA<end>, as KA_YAY_CEK) must be the one pulled:
' a table changed after the pull stops (the Q12 rule)
Private Sub KaTypeCheck(wb As Workbook, ByVal side As Long)
    Dim r As Range, want As String, got As String
    On Error Resume Next
    Set r = wb.Names("G_KA_TIPI").RefersToRange
    On Error GoTo 0
    If Not r Is Nothing Then
        If side <= r.Cells.Count Then want = UCase$(Replace(FdTxt(r.Cells(side).Value), " ", ""))
    End If
    If want = "" Then want = "KA" & side
    got = KaTypName(side)
    If want <> got Then Err.Raise vbObjectError + 95, , "G_KA_TIPI gives A" & side & " type " & want & ", but " & KY_SHEET & " A" & side & " was pulled as " & got & IIf(kaTyp(side) = "", " (a pull before abutment types)", "") & ": pull again (KA_YAY_CEK)."
    If kaTyp(side) <> "" Then kaStamp = kaStamp & ", type " & kaTyp(side)
End Sub

' KA_YAY stamp columns H:I (KA_YAY_CEK 2026-12-11a): the EK-2 file of the abutment springs (p-y band; kh layers and tip
' kv since 2026-12-14a; every Yay tipi) must not be newer than the
' pull (owner Q12); a pull without them took its bands from the KA PY sheet
Private Sub KyEk2Stamp(rS As Range, ByVal side As Long)
    Dim pth As String, v As Variant, t0 As Double, tf As Double
    If rS.Columns.Count >= 9 Then pth = FdTxt(rS.Cells(side, 8).Value)
    If pth = "" Then Err.Raise vbObjectError + 91, , KY_SHEET & " A" & side & " was pulled before the abutment springs moved to EK-2 (no EK-2 stamp, M_KY_DAMGA columns H:I): pull again (KA_YAY_CEK 2026-12-11a or later)."
    v = rS.Cells(side, 9).Value
    If VarType(v) = vbDate Then
        t0 = CDbl(v)
    ElseIf IsNumeric(v) And Not IsEmpty(v) And Not IsError(v) Then
        t0 = CDbl(v)
    Else
        Err.Raise vbObjectError + 91, , KY_SHEET & ": the EK-2 stamp of A" & side & " (M_KY_DAMGA column I) holds no EK-2 file time: run KA_YAY_CEK again."
    End If
    tf = 0
    On Error Resume Next
    If Len(Dir$(pth)) > 0 Then tf = CDbl(FileDateTime(pth))
    On Error GoTo 0
    If tf > t0 + 1# / 86400# Then Err.Raise vbObjectError + 91, , "EK-2 saved after the pull: pull again (KA_YAY_CEK). " & pth & " was saved " & Format(tf, "yyyy-mm-dd hh:nn:ss") & _
        ", " & KY_SHEET & " A" & side & " holds its save of " & Format(t0, "yyyy-mm-dd hh:nn:ss") & "."
    kaStamp = kaStamp & ", springs from " & Mid$(pth, InStrRev(pth, "\") + 1) & " (EK-2 save " & Format(t0, "yyyy-mm-dd hh:nn") & ")"
End Sub

Private Function KaVal(ByVal side As Long, ByVal nm As String) As Variant
    If Not kaV(side).Exists(nm) Then Err.Raise vbObjectError + 93, , KY_SHEET & " has no row " & nm & ": pull both abutments again with KA_YAY_CEK 2026-12-04b or later."
    KaVal = kaV(side)(nm)
End Function

Private Function KaNum(ByVal side As Long, ByVal nm As String) As Double
    Dim v As Variant
    v = KaVal(side, nm)
    If IsError(v) Then Err.Raise vbObjectError + 93, , KY_SHEET & " A" & side & " " & nm & " holds an error value: fix it in the KA workbook and pull again."
    If FdTxt(v) = "" Or Not IsNumeric(v) Then Err.Raise vbObjectError + 93, , KY_SHEET & " A" & side & " " & nm & " must be a number (found '" & FdTxt(v) & "'): fill it in the KA workbook and pull again."
    KaNum = CDbl(v)
End Function

' optional value: empty = 0
Private Function KaNum0(ByVal side As Long, ByVal nm As String) As Double
    If FdTxt(KaVal(side, nm)) = "" Then Exit Function
    KaNum0 = KaNum(side, nm)
End Function

' the values of one abutment the springs, masses and loads need (its geometry is checked by KgBuild in BuildModel)
Private Sub KaReadSide(ByVal side As Long, ByVal gi As Long, wb As Workbook)
    Dim w As String, a As Double, b As Double, i As Long, n As Long, d As Variant, kv As Variant, msg As String, ax As Long, sp As Long, gab As Long, sk As Double, sel As String
    w = KY_SHEET & " A" & side & ": "
    ax = IIf(side = 1, 0, nSp): sp = IIf(side = 1, 1, nSp)
    ' design end (owner 2026-12-11): a type at one end is designed there; a type at both ends keeps one design end and
    ' the other end is its copy, built on its own axis and skew (poll 'Copy, warn')
    sel = FdFold(FdTxt(KaVal(side, "KA_SECIM")))
    If KaShared() Then
        If sel <> "A1" And sel <> "A2" Then Err.Raise vbObjectError + 93, , w & "KA_SECIM is '" & FdTxt(KaVal(side, "KA_SECIM")) & "'; type " & kaTyp(side) & " is used at both ends, so its design end must be A1 or A2: fix it in the KA workbook and pull again."
        If sel <> "A" & side Then FWarn "Kenar ayak A" & side & ": type " & kaTyp(side) & " is designed at " & sel & " (KA_SECIM), so A" & side & " is a copy of that abutment, built on axis " & ax & " with its own skew (owner 2026-12-11); KA_YAY_CEK warned where the pier-table row of A" & side & " differs."
    ElseIf sel <> "A" & side Then
        Err.Raise vbObjectError + 93, , w & "KA_SECIM is '" & FdTxt(KaVal(side, "KA_SECIM")) & "', the slot holds another abutment's file: pull again."
    End If
    tgNo(gi) = side: tgName(gi) = "A" & side: tgPiers(gi) = "A" & side
    ' pile grid in the spring frame: X = boyuna (along the bridge), Y = enine (owner poll 2026-12-04)
    a = KaNum(side, "KA_KAZIK_ADET_BOYUNA"): b = KaNum(side, "KA_KAZIK_ADET_ENINE")
    If a < 1 Or b < 1 Or a <> Int(a) Or b <> Int(b) Then Err.Raise vbObjectError + 93, , w & "pile counts KA_KAZIK_ADET_BOYUNA / _ENINE must be whole numbers >= 1 (" & JN(a) & " / " & JN(b) & ")."
    tgNpx(gi) = CLng(a): tgNpy(gi) = CLng(b)
    tgSpx(gi) = KaNum(side, "KA_KAZIK_ARALIK_BOYUNA"): tgSpy(gi) = KaNum(side, "KA_KAZIK_ARALIK_ENINE")
    If (tgNpx(gi) > 1 And tgSpx(gi) <= 0) Or (tgNpy(gi) > 1 And tgSpy(gi) <= 0) Then Err.Raise vbObjectError + 93, , w & "pile spacings must be > 0."
    tgL(gi) = KaNum(side, "KA_KAZIK_BOY"): tgDz(gi) = KaNum(side, "KA_KAZIK_ELEMAN"): tgKv(gi) = KaNum(side, "KA_KAZIK_UC_KV")
    If tgL(gi) <= 0 Or tgDz(gi) <= 0 Then Err.Raise vbObjectError + 93, , w & "pile length KA_KAZIK_BOY and element length KA_KAZIK_ELEMAN must be > 0."
    If tgKv(gi) < 0 Then Err.Raise vbObjectError + 93, , w & "tip kv (EK-2 spring group, KA_KAZIK_UC_KV) must be >= 0."
    ' pile stiffness factor (settled 2026-12-04: KA_RIJITLIK_KAZIK, empty stops)
    If FdTxt(KaVal(side, "KA_RIJITLIK_KAZIK")) = "" Then Err.Raise vbObjectError + 93, , w & "KA_RIJITLIK_KAZIK (pile EQ stiffness factor) is empty: type it in the KA workbook and pull again."
    tgFp(gi) = KaNum(side, "KA_RIJITLIK_KAZIK")
    If tgFp(gi) <= 0 Then Err.Raise vbObjectError + 93, , w & "KA_RIJITLIK_KAZIK must be > 0."
    kaD(side) = KaNum(side, "KA_KAZIK_CAP")
    If kaD(side) <= 0 Then Err.Raise vbObjectError + 93, , w & "pile diameter KA_KAZIK_CAP must be > 0."
    ' wall stiffness factor (settled 2026-12-04: KA_RIJITLIK_PLAK, empty = 0.5, TKDY 4.3.7.6)
    If FdTxt(KaVal(side, "KA_RIJITLIK_PLAK")) = "" Then
        kaFPl(side) = 0.5
        FWarn "Kenar ayak A" & side & ": KA_RIJITLIK_PLAK is empty, so the walls take PSSF 0.5 (TKDY 4.3.7.6)."
    Else
        kaFPl(side) = KaNum(side, "KA_RIJITLIK_PLAK")
        If kaFPl(side) <= 0 Then Err.Raise vbObjectError + 93, , w & "KA_RIJITLIK_PLAK must be > 0."
    End If
    ' fill pressures on the footing (owner P4)
    kaPEv(side) = KaNum(side, "KA_P_EV")
    kaPEvOn(side) = KaNum0(side, "KA_P_EV_ON")
    If Not kaV(side).Exists("KA_P_EHA") Then Err.Raise vbObjectError + 93, , w & "no earth pressures (KA_P_EHA ...): pull both abutments again with KA_YAY_CEK 2026-12-17a or later."
    kaPEha(side) = KaNum(side, "KA_P_EHA"): kaPEqx(side) = KaNum(side, "KA_P_EQX"): kaPEgim(side) = KaNum(side, "KA_P_EQ_EGIM")
    kaPEqy(side) = 0
    If kaEqY = 1 Then kaPEqy(side) = KaNum(side, "KA_P_EQY")
    If kaPEha(side) < 0 Or kaPEqx(side) < 0 Or kaPEqy(side) < 0 Or kaPEgim(side) < 0 Then Err.Raise vbObjectError + 93, , w & "an earth pressure (KA_P_EHA, KA_P_EQX, KA_P_EQY, KA_P_EQ_EGIM) is negative."
    ' wing walls out to out = G_YATAY_GABARI of the end span's Yatay Gabari (as MIDAS_KENARAYAK)
    gab = tGab(spType(sp))
    kaWOut(side) = Num(NmRange(wb, "G_YATAY_GABARI").Cells(gab).Value, "G_YATAY_GABARI " & gab & " (wing walls out to out of A" & side & ")")
    ' skew: built with the bridge skew of the axis; KA_VEREVLIK only compared (settled 2026-12-04)
    If FdTxt(KaVal(side, "KA_VEREVLIK")) <> "" Then
        sk = NumOr0(KaVal(side, "KA_VEREVLIK"))
        If Abs(sk - skA(ax)) > 0.01 Then FWarn "Kenar ayak A" & side & ": KA_VEREVLIK = " & JN(sk) & " deg, the bridge axis " & ax & " has " & JN(skA(ax)) & " deg: the abutment is built with the bridge skew."
    End If
    ' soil layers KA_ZEMIN_TABAKA (8 x 2: bottom depth, kh; a row with both > 0 is a layer, as MIDAS_KENARAYAK): Lineer kh
    ' needs them, the other spring types read them for the spring ratio check only
    n = 0: msg = ""
    For i = 1 To IIf(kaV(side).Exists("KA_ZEMIN_TABAKA 16.2"), 16, 8)    ' 9 .. 16 since KA_YAY_CEK 2026-12-21
        d = KaVal(side, "KA_ZEMIN_TABAKA " & i & ".1"): kv = KaVal(side, "KA_ZEMIN_TABAKA " & i & ".2")
        If NumOr0(d) > 0 And NumOr0(kv) > 0 Then
            n = n + 1: tgLayD(gi, n) = CDbl(d): tgLayK(gi, n) = CDbl(kv)
            If n > 1 Then
                If tgLayD(gi, n) <= tgLayD(gi, n - 1) Then msg = w & "kh layers (EK-2 spring group, KA_ZEMIN_TABAKA): bottoms must increase (row " & i & ")."
            End If
        End If
        If msg <> "" Then Exit For
    Next i
    If msg = "" And n = 0 Then msg = w & "the kh layers (EK-2 spring group, KA_ZEMIN_TABAKA) hold no layer (bottom depth and kh > 0): fill them in EK-2 and pull again (KA_YAY_CEK)."
    tgLayN(gi) = n
    If msg <> "" Then
        tgLayN(gi) = 0
        If fdYay = 3 Then Err.Raise vbObjectError + 94, , msg
    ElseIf fdYay = 3 Then
        If tgLayD(gi, n) < tgL(gi) - FD_EPS Then FWarn "Soil layers of A" & side & " end at " & JN(tgLayD(gi, n)) & " m, the piles at " & JN(tgL(gi)) & " m: the last kh (" & JN(tgLayK(gi, n)) & ") is used below."
    End If
End Sub

' EV factors when Temel = Sabit (owner P5): T_YUK_KATSAYI of every group row of TEMEL_YAY, one table
Private Sub KaTyFactors(wb As Workbook)
    Dim ws As Worksheet, rS As Range, rG As Range, r As Long, k As Long, g As Long, n As Long, g1 As Long, f(1 To 6) As Double
    On Error Resume Next
    Set ws = wb.Worksheets(TY_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then Err.Raise vbObjectError + 91, , "Kenar ayak Kazikli model with Temel = Sabit takes the EV factors (T_YUK_KATSAYI) from the hidden sheet " & TY_SHEET & " (owner P5): run the pull tool TEMEL_YAY_CEK first."
    Set rS = TyRange(wb, "M_TY_DAMGA"): Set rG = TyRange(wb, "M_TY_GRUP")
    TyStampRead rS
    For r = 1 To rG.Rows.Count
        g = CLng(NumOr0(rG.Cells(r, 1).Value))
        If g > 0 Then
            For k = 1 To 6
                f(k) = Num(rG.Cells(r, 25 + k).Value, TY_SHEET & " group " & g & " EV factor " & ClassNm(k) & " (T_YUK_KATSAYI)")
            Next k
            n = n + 1
            If n = 1 Then
                g1 = g
                For k = 1 To 6: evFac(k) = f(k): Next k
            Else
                For k = 1 To 6
                    If Abs(f(k) - evFac(k)) > 0.000000001 Then Err.Raise vbObjectError + 83, , "The EV factor of " & ClassNm(k) & " differs between foundation groups " & g1 & " (" & JN(evFac(k)) & ") and " & g & " (" & JN(f(k)) & _
                        "): the bridge model has one EV case, so T_YUK_KATSAYI must be one table."
                Next k
            End If
        End If
    Next r
    If n = 0 Then Err.Raise vbObjectError + 91, , TY_SHEET & " holds no foundation group with EV factors (T_YUK_KATSAYI): pull again (TEMEL_YAY_CEK)."
End Sub

' ---- geometry (gate on): after the pier foundations, inside BuildFoundations ----
Private Sub BuildAbutments()
    Dim side As Long
    For side = 1 To 2
        If kaMod(side) Then BuildAbutment side
    Next side
    kaNMas = KaMasses().Count
End Sub

' KA_GEO inputs of one abutment: KA_YAY values, the window's mesh, the bridge skew, the bearing offsets along the stem
Private Sub KgFromKa(ByVal side As Long)
    Dim j As Long, ax As Long, gi As Long
    ax = IIf(side = 1, 0, nSp): gi = kaG(side)
    kgNm = "A" & side
    kgB = KaNum(side, "KA_TEMEL_EN"): kgL = KaNum(side, "KA_TEMEL_BOY"): kgTFt = KaNum(side, "KA_TEMEL_KALINLIK")
    kgTSt = KaNum(side, "KA_PERDE_KALINLIK"): kgTBw = KaNum(side, "KA_ALIN_KALINLIK"): kgTWg = KaNum(side, "KA_RICAT_KALINLIK")
    kgTEr = KaNum0(side, "KA_KULAK_KALINLIK")
    kgHStem = KaNum(side, "KA_PERDE_YUKSEKLIK"): kgHBack = KaNum(side, "KA_ALIN_YUKSEKLIK")
    kgHeel = KaNum(side, "KA_ARKA_GENISLIK"): kgToe = KaNum(side, "KA_ON_GENISLIK")
    kgWOut = kaWOut(side)
    kgLEar = KaNum0(side, "KA_KULAK_BOYU"): kgHTip = KaNum0(side, "KA_KULAK_UC_YUKSEKLIK")
    kgHRoot = KaNum0(side, "KA_KULAK_KOK_YUKSEKLIK"): kgOffEar = KaNum0(side, "KA_KULAK_KACIKLIK")
    kgMesh = kaMesh: kgSkew = skA(ax): kgPiled = True
    ' KA_GEO pile grid: x = enine (across), y = boyuna (along)
    kgPDia = kaD(side): kgNPx = tgNpy(gi): kgNPy = tgNpx(gi): kgSPx = tgSpy(gi): kgSPy = tgSpx(gi)
    kgLPile = tgL(gi): kgDz = tgDz(gi)
    ' no girder lines (owner 2026-12-04: the bearings hang on the seat rigid link, the mesh stays regular)
    kgNGw = 0
End Sub

' one abutment (owner P1-P7, P1 as changed 2026-12-04): KA_GEO geometry placed in the bridge frame, the seat rigid link
' (master at the stem-top centre, slaves = bearing bottoms + stem-top nodes wing axis to wing axis), then plates, piles,
' rigid links, springs, nodal weights and masses
Private Sub BuildAbutment(ByVal side As Long)
    Dim ax As Long, sp As Long, i As Long, j As Long, k As Long, e As Long, q As Long, mp() As Long, nd As Long, best As Long, bd As Double, dd As Double
    Dim n(1 To 4) As Long, th As Long, pEv As Double, psf As Double, wt As Double, sec As Long, prev As Long, ia As Long, ja As Long
    Dim nN0 As Long, eB0 As Long, nP0 As Long, nS0 As Long, ev0 As Long, nM As Long, sl As String, wAll As Double, wFill As Double, pre As String, w As String, nCo0 As Long
    ax = IIf(side = 1, 0, nSp): sp = IIf(side = 1, 1, nSp): curG = kaG(side): w = "Kenar ayak A" & side
    If kaNLo(side) = 0 Then Err.Raise vbObjectError + 95, , w & ": no bearing bottom recorded at axis " & ax & "."
    nN0 = nCnt: eB0 = eCnt: nP0 = nPl: nS0 = nSpring: ev0 = nPresPl: nCo0 = kaNCo
    tgSumKh(curG) = 0: tgSumPy(curG) = 0: tgPyWL(curG) = 0: tgTzWL(curG) = 0: curPier = 0
    KgFromKa side
    KgBuild
    If kgWarn <> "" Then warnText = warnText & kgWarn
    KgPlace side, pxA(ax), pyA(ax), phiS(sp), nZ(kaLo(side, 1))
    ' nodes: every KA_GEO node is new (never merged with a bridge node)
    ReDim mp(1 To kgNN)
    For i = 1 To kgNN
        mp(i) = KaNewNode(kgGX(i), kgGY(i), kgGZ(i))
    Next i
    ' seat (owner 2026-12-04, example model): one rigid link, master = new node at the stem-top centre (midpoint of the
    ' two wing-axis stem-top nodes), slaves = the bearing bottoms of the axis + every stem-top node wing axis to wing axis
    nM = KaNewNode((kgGX(kgSeat(1)) + kgGX(kgSeat(kgNSeat))) / 2#, (kgGY(kgSeat(1)) + kgGY(kgSeat(kgNSeat))) / 2#, (kgGZ(kgSeat(1)) + kgGZ(kgSeat(kgNSeat))) / 2#)
    sl = ""
    For j = 1 To kaNLo(side)
        If Abs(kaLoY(side, j)) > (kgXW2 - kgXW1) / 2# + KA_WTOL Then warnText = warnText & w & ": the bearing at " & JN(Round(kaLoY(side, j), 4)) & _
            " m from the axis lies beyond the wing-wall axis (" & JN(Round((kgXW2 - kgXW1) / 2#, 4)) & " m); the seat rigid link still carries it." & vbCrLf
        RgNote nM, kaLo(side, j)
        sl = sl & IIf(sl = "", "", ",") & kaLo(side, j)
    Next j
    For i = 1 To kgNSeat
        RgNote nM, mp(kgSeat(i))
        sl = sl & "," & mp(kgSeat(i))
    Next i
    RgRec nM, sl
    ' plates: weightless (MAT_PILE); self weight as DC nodal loads and its mass (P3); EV on the footing (P4); walls PSSF
    pre = "KENAR_A" & side & "_"
    For e = 1 To kgNE
        If kgEKind(e) = 1 Then
            For q = 1 To 4
                If q <= kgENn(e) Then n(q) = mp(kgENd(e, q)) Else n(q) = 0
            Next q
            th = ThkNo(kgET(e), kgEOff(e), pre)
            pEv = 0: psf = 0
            If kgEMem(e) = KG_FOOT Then
                If KgIn(kgECu(e), kgFi1, kgFi2) And kgECv(e) <= kgVBk + KG_EPS Then
                    pEv = -kaPEv(side)
                ElseIf kgECv(e) > kgVFr + KG_EPS And Abs(kaPEvOn(side)) > KG_EPS Then
                    pEv = -kaPEvOn(side)
                End If
            Else
                psf = kaFPl(side)
            End If
            KaAddPlate n, th, pEv, psf
            If kgEMem(e) <> KG_FOOT Then KaEhPlate side, e
            wt = KgArea(e) * kgET(e) * denS
            wAll = wAll + wt
            For q = 1 To kgENn(e)
                KaAddW kaW, n(q), wt / kgENn(e)
            Next q
        End If
    Next e
    ' piles (weightless) with their springs: the spring frame of AddSpring = x along the bridge (rows counted from the toe,
    ' owner P6), y across (rows counted from the largest local y); node axes along the end-span chord
    sec = PileSec(kgPDia, tgFp(curG))
    pDia = kgPDia: segL = kgSegL: fnSeg = kgNSeg: lPile = kgLPile: kvTip = tgKv(curG)
    nPx = kgNPy: nPy = kgNPx
    For k = 1 To kgNK
        nd = mp(kgKN(k))
        NodeAxis nd, phiS(sp)
        If kgKS(k) > 0 Then
            AddElem MAT_PILE, sec, prev, nd
            pierAng(CStr(eCnt)) = -phiS(sp)
        End If
        ia = kgKJ(k)
        If side = 1 Then ja = kgNPx - 1 - kgKI(k) Else ja = kgKI(k)
        AddSpring nd, kgKD(k), kgKS(k), ia, ja
        prev = nd
    Next k
    ' rigid links footing node (master) -> pile head (KA_GEO / MIDAS_KENARAYAK)
    For i = 1 To kgNR
        RgNote mp(kgRM(i)), mp(kgRS(i))
        RgRec mp(kgRM(i)), CStr(mp(kgRS(i)))
    Next i
    ' half the enclosed fill as mass on the stem nodes between the wing walls (Q1, Q3, P2)
    wFill = 0.5 * kaGFill * (kgHStem + kgHBack) * (kgFi2 - kgFi1) * kgVBk
    For i = 1 To kgNStem
        KaAddW kaF, mp(kgStem(i)), wFill / kgNStem
    Next i
    kaInfo(side) = "A" & side & " (axis " & ax & ", skew " & JN(kgSkew) & "): footing " & JN(kgB) & " x " & JN(kgL) & " x " & JN(kgTFt) & " m, stem " & JN(kgTSt) & " / " & JN(kgHStem) & " m, back wall " & JN(kgTBw) & " / " & JN(kgHBack) & _
        " m, wing walls " & JN(kgTWg) & " m, " & JN(kgWOut) & " m out to out (clear seat " & JN(Round(kgFi2 - kgFi1, 3)) & " m)" & IIf(kgEarOn, ", ear walls " & JN(kgLEar) & " m", "") & vbCrLf & _
        "    " & nCnt - nN0 & " new nodes; seat rigid link: master " & nM & ", slaves " & kaNLo(side) & " bearing bottoms + " & kgNSeat & " stem-top nodes (wing axis to wing axis)" & IIf(kaNCo > nCo0, " (" & kaNCo - nCo0 & " new node(s) share a place with a bridge node, kept apart)", "") & ", " & nPl - nP0 & " plates, " & eCnt - eB0 & " pile beams, " & _
        kgNP & " piles " & kgNPy & " x " & kgNPx & " (along x across) D " & JN(kgPDia) & " m, " & JN(kgLPile) & " m, " & nSpring - nS0 & " pile node springs" & vbCrLf & _
        "    walls + footing " & JN(Round(wAll, 1)) & " kN as DC nodal loads and " & JN(Round(wAll / GRAV_STYP, 2)) & " t in Y; fill mass " & JN(Round(wFill / GRAV_STYP, 2)) & " t in Y on " & kgNStem & " stem nodes; EV on " & nPresPl - ev0 & _
        " plate(s) (heel " & JN(kaPEv(side)) & ", toe " & JN(kaPEvOn(side)) & " kPa); walls PSSF " & JN(kaFPl(side)) & ", piles EQ factor " & JN(tgFp(curG))
End Sub

' a new abutment node: never merged with a bridge node (a deck or bearing node at the same place stays separate)
Private Function KaNewNode(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Long
    Dim k As String
    k = JN(Round(x, 6)) & "|" & JN(Round(y, 6)) & "|" & JN(Round(z, 6))
    If nodeKey.Exists(k) Then kaNCo = kaNCo + 1
    nCnt = nCnt + 1
    If nCnt > UBound(nX) Then ReDim Preserve nX(1 To nCnt * 2): ReDim Preserve nY(1 To nCnt * 2): ReDim Preserve nZ(1 To nCnt * 2)
    nX(nCnt) = Round(x, 6): nY(nCnt) = Round(y, 6): nZ(nCnt) = Round(z, 6)
    KaNewNode = nCnt
End Function

' plate of the abutment (node order of KA_GEO: normal up on the footing, toward the fill on the stem and back wall)
Private Sub KaAddPlate(n() As Long, ByVal th As Long, ByVal pEv As Double, ByVal psf As Double)
    Dim t As Long
    nPl = nPl + 1
    PlGrow
    For t = 1 To 4: plN(t, nPl) = n(t): Next t
    plThk(nPl) = th: plMt(nPl) = MAT_PILE: plPsf(nPl) = psf: plP(nPl) = 0
    If psf > 0 Then kaNPs = kaNPs + 1
    If Abs(pEv) > FD_EPS Then plP(nPl) = pEv: nPresPl = nPresPl + 1: kaNEv = kaNEv + 1
End Sub

' EH of wall plate e of the abutment being built (= plate nPl): nodal pressures, negative = away from the fill
Private Sub KaEhPlate(ByVal side As Long, ByVal e As Long)
    Dim mem As Long, i As Long, nn As Long, dep(1 To 4) As Double, p(1 To 4) As Double, cz As Double, earth As Boolean, s As String, c As Long, a As Double, yPos As Boolean
    mem = kgEMem(e): nn = kgENn(e)
    For i = 1 To nn
        dep(i) = kgZTop - kgZ(kgENd(e, i)): cz = cz + kgZ(kgENd(e, i)) / nn
    Next i
    earth = True
    ' a wing wall is loaded beside the fill only: above the footing and behind the stem
    If mem = KG_WINGL Or mem = KG_WINGR Then earth = (kgECv(e) <= kgVBk + KG_EPS And cz >= kgZFt - KG_EPS)
    If Not earth Then Exit Sub
    a = KgArea(e)
    ' the right wing / ear wall (largest local x) pushes along +kgS, the left one along -kgS
    yPos = ((mem = KG_WINGR Or mem = KG_EARR) = (kgSy > 0))
    For c = 1 To 3
        For i = 1 To nn
            Select Case c
                Case 1: p(i) = -kaPEha(side) * dep(i)
                Case 2: p(i) = -Pos0(kaPEqx(side) - kaPEgim(side) * dep(i))
                Case 3: p(i) = -Pos0(kaPEqy(side) - kaPEgim(side) * dep(i))
            End Select
        Next i
        Select Case c
            Case 1: KaPresAdd s, "EHA", p, nn: KaResAdd side, 1, p, nn, a
            Case 2: If mem = KG_STEM Or mem = KG_BACK Then KaPresAdd s, "EH-EQX", p, nn: KaResAdd side, 2, p, nn, a
            Case 3
                If kaEqY = 1 And mem <> KG_STEM And mem <> KG_BACK Then
                    KaPresAdd s, IIf(yPos, "EH-EQY+", "EH-EQY-"), p, nn
                    KaResAdd side, IIf(yPos, 3, 4), p, nn, a
                End If
        End Select
    Next c
    If s <> "" Then kaPr(nPl) = s: kaNEh = kaNEh + 1
End Sub

Private Function Pos0(ByVal v As Double) As Double
    If v > 0 Then Pos0 = v
End Function

' one PRES item (uniform, or HYDRO with the nodal values, as MIDAS_KENARAYAK PresItem); a zero pressure is left out
Private Sub KaPresAdd(s As String, ByVal lc As String, p() As Double, ByVal nn As Long)
    Dim i As Long, uni As Boolean, zero As Boolean, f As String, id As Long
    uni = True: zero = True
    For i = 1 To nn
        If Abs(p(i) - p(1)) > 0.0000001 Then uni = False
        If Abs(p(i)) > 0.0000001 Then zero = False
    Next i
    If zero Then Exit Sub
    If uni Then
        f = "[" & JN(p(1)) & ",0,0,0,0]"
    Else
        If nn = 3 Then p(4) = 0
        f = "[0," & JN(p(1)) & "," & JN(p(2)) & "," & JN(p(3)) & "," & JN(p(4)) & "]"
    End If
    id = (Len(s) - Len(Replace(s, "LCNAME", ""))) / 6 + 1
    s = s & IIf(s = "", "", ",") & "{""ID"":" & id & ",""LCNAME"":" & QS(lc) & ",""GROUP_NAME"":"""",""CMD"":""" & IIf(uni, "PRES", "HYDRO") & """,""ELEM_TYPE"":""PLATE"",""FACE_EDGE_TYPE"":""FACE"",""DIRECTION"":""LZ"",""FORCES"":" & f & "}"
End Sub

' pressure sum of the summary: mean nodal pressure x area (1 EHA, all walls; 2 EQ-X; 3 EQ-Y+; 4 EQ-Y-)
Private Sub KaResAdd(ByVal side As Long, ByVal c As Long, p() As Double, ByVal nn As Long, ByVal a As Double)
    Dim i As Long, m As Double
    For i = 1 To nn: m = m - p(i) / nn: Next i
    kaRes(side, c) = kaRes(side, c) + m * a
End Sub

' grow the plate arrays to hold plate nPl
Private Sub PlGrow()
    Dim m As Long
    If nPl <= UBound(plThk) Then Exit Sub
    m = 2 * UBound(plThk)
    ReDim Preserve plN(1 To 4, 1 To m): ReDim Preserve plP(1 To m): ReDim Preserve plThk(1 To m): ReDim Preserve plMt(1 To m): ReDim Preserve plPsf(1 To m)
End Sub

Private Sub KaAddW(d As Object, ByVal nd As Long, ByVal w As Double)
    If d.Exists(nd) Then d(nd) = d(nd) + w Else d(nd) = w
End Sub

' nodal masses (t) in Y: (plate weight + fill share) / g per node
Private Function KaMasses() As Object
    Dim d As Object, k As Variant
    Set d = CreateObject("Scripting.Dictionary")
    For Each k In kaW.Keys
        d(CLng(k)) = kaW(k) / GRAV_STYP
    Next k
    For Each k In kaF.Keys
        If d.Exists(CLng(k)) Then d(CLng(k)) = d(CLng(k)) + kaF(k) / GRAV_STYP Else d(CLng(k)) = kaF(k) / GRAV_STYP
    Next k
    Set KaMasses = d
End Function

' area of KA_GEO plate e (local frame): half the cross product of the diagonals (quad) or of two edges (triangle)
Private Function KgArea(ByVal e As Long) As Double
    Dim a1 As Long, a2 As Long, b1 As Long, b2 As Long, ux As Double, uy As Double, uz As Double, vx As Double, vy As Double, vz As Double
    If kgENn(e) = 3 Then
        a1 = kgENd(e, 1): a2 = kgENd(e, 2): b1 = kgENd(e, 1): b2 = kgENd(e, 3)
    Else
        a1 = kgENd(e, 1): a2 = kgENd(e, 3): b1 = kgENd(e, 2): b2 = kgENd(e, 4)
    End If
    ux = kgX(a2) - kgX(a1): uy = kgY(a2) - kgY(a1): uz = kgZ(a2) - kgZ(a1)
    vx = kgX(b2) - kgX(b1): vy = kgY(b2) - kgY(b1): vz = kgZ(b2) - kgZ(b1)
    KgArea = 0.5 * Sqr((uy * vz - uz * vy) ^ 2 + (uz * vx - ux * vz) ^ 2 + (ux * vy - uy * vx) ^ 2)
End Function

' ---- payloads (gate on) ----
' DC nodal loads of the abutments (after the bridge's own CNLD records; other nodes, so no key is replaced)
Private Sub KaCnldPayloads()
    Dim buf() As String, nb As Long, k As Variant
    ReDim buf(1 To FD_CHUNK)
    For Each k In SortedLongKeys(kaW)
        SbPush buf, nb, QS(CStr(k)) & ":{""ITEMS"":[{""ID"":1,""LCNAME"":""DC"",""GROUP_NAME"":"""",""FZ"":" & JN(-kaW(CLng(k))) & "}]}"
        If nb = FD_CHUNK Then Add "db/CNLD", "{""Assign"":{" & SbJoin(buf, nb) & "}}": nb = 0
    Next k
    If nb > 0 Then Add "db/CNLD", "{""Assign"":{" & SbJoin(buf, nb) & "}}"
End Sub

' wall plate stiffness factors: all 8 = the abutment's factor, no boundary group (as this model's SECF)
Private Sub KaPssfPayloads()
    Dim buf() As String, nb As Long, k As Long, f As String
    ReDim buf(1 To FD_CHUNK)
    For k = 1 To nPl
        If plPsf(k) > 0 Then
            f = JN(plPsf(k))
            SbPush buf, nb, QS(CStr(eCnt + k)) & ":{""ITEMS"":[{""ID"":1,""GROUP_NAME"":"""",""AXIAL_X"":" & f & ",""AXIAL_Y"":" & f & ",""SHEAR"":" & f & _
                ",""OUT_BENDING_X"":" & f & ",""OUT_BENDING_Y"":" & f & ",""OUT_TORSION"":" & f & ",""OUT_SHEAR_X"":" & f & ",""OUT_SHEAR_Y"":" & f & "}]}"
            If nb = FD_CHUNK Then Add "db/PSSF", "{""Assign"":{" & SbJoin(buf, nb) & "}}": nb = 0
        End If
    Next k
    If nb > 0 Then Add "db/PSSF", "{""Assign"":{" & SbJoin(buf, nb) & "}}"
End Sub

' nodal masses in Y only (Q2), tonnes (db/NMAS measured in t in a kN-m model, 2026-11-20)
Private Sub KaNmasPayloads()
    Dim buf() As String, nb As Long, k As Variant, d As Object
    Set d = KaMasses()
    ReDim buf(1 To FD_CHUNK)
    For Each k In SortedLongKeys(d)
        SbPush buf, nb, QS(CStr(k)) & ":{""mX"":0,""mY"":" & JN(d(CLng(k))) & ",""mZ"":0,""rmX"":0,""rmY"":0,""rmZ"":0}"
        If nb = FD_CHUNK Then Add "db/NMAS", "{""Assign"":{" & SbJoin(buf, nb) & "}}": nb = 0
    Next k
    If nb > 0 Then Add "db/NMAS", "{""Assign"":{" & SbJoin(buf, nb) & "}}"
End Sub

Private Function KaSummary() As String
    Dim s As String, side As Long, tw As Double, tf As Double, k As Variant
    If Not kaOn Then Exit Function
    For Each k In kaW.Keys: tw = tw + kaW(k): Next k
    For Each k In kaF.Keys: tf = tf + kaF(k): Next k
    s = vbCrLf & "ABUTMENTS (Kenar ayak Kazikli model): " & IIf(kaMod(1) And kaMod(2), "A1 and A2", IIf(kaMod(1), "A1 (A2 fixed)", "A2 (A1 fixed)")) & " on their piles; Yay tipi " & YayName() & "; Pm " & PmName() & "; mesh " & JN(kaMesh) & " m" & vbCrLf
    For side = 1 To 2
        If kaMod(side) Then
            s = s & "  " & kaInfo(side) & vbCrLf
            s = s & "    EH (sum of pressure x area): EHA " & JN(Round(kaRes(side, 1), 1)) & " kN on all walls, EH-EQX " & JN(Round(kaRes(side, 2), 1)) & " kN" & _
                IIf(kaEqY = 1, ", EH-EQY+ " & JN(Round(kaRes(side, 3), 1)) & " kN, EH-EQY- " & JN(Round(kaRes(side, 4), 1)) & " kN", "; no EQ-Y (window: fill mass only)") & vbCrLf
        End If
    Next side
    s = s & "  masses in Y only: " & kaNMas & " nodes, " & JN(Round((tw + tf) / GRAV_STYP, 2)) & " t (no X / Z abutment mass); weightless material; " & kaNPs & " wall plates PSSF; EV on " & kaNEv & " plate(s)" & _
        IIf(EvOn(), ", EV factors " & FacList(), "") & "; EH on " & kaNEh & " wall plates, in H-TKDY-EQ-Y-1..4 only; ENV_DEP_Y = the 8 Y-main combinations" & vbCrLf & "  " & kaStamp
    KaSummary = s
End Function

' TEMEL_YAY part 2, row 2 (TEMEL_YAY_CEK 2026-12-11a): the EK-2 file of the springs (p-y bands; kh layers and tip kv
' since 2026-12-14a) must not be newer than the pull, for every Yay tipi
' (owner Q12: stop, 'EK-2 saved after the pull: pull again'); a pull without this row took its bands from the 8'8 PY sheet
Private Sub TyEk2Stamp(rS As Range)
    Dim pth As String, v As Variant, t0 As Double, tf As Double
    If rS.Rows.Count < 2 Then Err.Raise vbObjectError + 81, , TY_SHEET & " was pulled before the springs moved to EK-2 (no EK-2 stamp, M_TY_DAMGA row 2): pull again (TEMEL_YAY_CEK 2026-12-11a or later)."
    If StrComp(FdTxt(rS.Cells(2, 1).Value), "EK-2", vbTextCompare) <> 0 Then Err.Raise vbObjectError + 81, , TY_SHEET & ": M_TY_DAMGA row 2 is not the EK-2 stamp: pull again (TEMEL_YAY_CEK 2026-12-11a or later)."
    pth = FdTxt(rS.Cells(2, 2).Value)
    v = rS.Cells(2, 3).Value
    If VarType(v) = vbDate Then
        t0 = CDbl(v)
    ElseIf IsNumeric(v) And Not IsEmpty(v) And Not IsError(v) Then
        t0 = CDbl(v)
    Else
        Err.Raise vbObjectError + 81, , TY_SHEET & ": the EK-2 stamp (M_TY_DAMGA row 2) holds no EK-2 file time: run TEMEL_YAY_CEK again."
    End If
    If Len(pth) > 0 Then
        tf = 0
        On Error Resume Next
        If Len(Dir$(pth)) > 0 Then tf = CDbl(FileDateTime(pth))
        On Error GoTo 0
        If tf > t0 + 1# / 86400# Then Err.Raise vbObjectError + 81, , "EK-2 saved after the pull: pull again (TEMEL_YAY_CEK). " & pth & " was saved " & Format(tf, "yyyy-mm-dd hh:nn:ss") & _
            ", " & TY_SHEET & " holds its save of " & Format(t0, "yyyy-mm-dd hh:nn:ss") & "."
    End If
    tyStamp = tyStamp & "; springs from " & Mid$(pth, InStrRev(pth, "\") + 1) & " (EK-2 save " & Format(t0, "yyyy-mm-dd hh:nn") & ")"
End Sub

' TEMEL_YAY part 2, stamp: the 8'8 file must not be newer than the pull (also read for the EV factors of the abutment gate)
Private Sub TyStampRead(rS As Range)
    Dim pth As String, v As Variant, t0 As Double, tf As Double, pull As String
    ' part 2, stamp: the 8'8 file must not be newer than the pull
    pth = FdTxt(rS.Cells(1, 2).Value)
    v = rS.Cells(1, 3).Value
    If VarType(v) = vbDate Then
        t0 = CDbl(v)
    ElseIf IsNumeric(v) And Not IsEmpty(v) And Not IsError(v) Then
        t0 = CDbl(v)
    Else
        Err.Raise vbObjectError + 81, , TY_SHEET & ": the stamp (M_TY_DAMGA) holds no 8'8 file time: run TEMEL_YAY_CEK again."
    End If
    If Len(pth) > 0 Then
        tf = 0
        On Error Resume Next
        If Len(Dir$(pth)) > 0 Then tf = CDbl(FileDateTime(pth))
        On Error GoTo 0
        If tf > t0 + 1# / 86400# Then Err.Raise vbObjectError + 81, , "8'8 saved after the pull: pull again (TEMEL_YAY_CEK). " & pth & " was saved " & Format(tf, "yyyy-mm-dd hh:nn:ss") & _
            ", " & TY_SHEET & " holds its save of " & Format(t0, "yyyy-mm-dd hh:nn:ss") & "."
    End If
    v = rS.Cells(1, 4).Value
    If VarType(v) = vbDate Then
        pull = Format(v, "yyyy-mm-dd hh:nn")
    Else
        pull = FdTxt(v)
    End If
    tyStamp = TY_SHEET & " pulled " & pull & " from " & Mid$(pth, InStrRev(pth, "\") + 1) & " (8'8 save " & Format(t0, "yyyy-mm-dd hh:nn") & "; " & FdTxt(rS.Cells(1, 5).Value) & ")"
End Sub

' the pier's own pile length from TEMEL_YAY part 4 column E (8'8 T_KAZIK_BOY_AYAK, owner 2026-12-18 'Pile length per
' pier'): empty = 0 = the group's T_KAZIK_BOY; a TEMEL_YAY pulled before 2026-12-18a has no column E (all the group's)
Private Function TyPierL(rA As Range, ByVal k As Long, ByVal lab As String) As Double
    Dim v As Variant
    If rA.Columns.Count < 5 Then Exit Function
    v = rA.Cells(k, 5).Value
    If IsError(v) Then Err.Raise vbObjectError + 82, , lab & ": its own pile length (8'8 T_KAZIK_BOY_AYAK, " & TY_SHEET & " part 4 column E) is an error value: fix it in 8'8 and pull again."
    If FdTxt(v) = "" Then Exit Function
    If Not IsNumeric(v) Then Err.Raise vbObjectError + 82, , lab & ": its own pile length (8'8 T_KAZIK_BOY_AYAK) '" & FdTxt(v) & "' is not a number: give a length > 0 or leave it empty (= the group's T_KAZIK_BOY)."
    If CDbl(v) <= 0 Then Err.Raise vbObjectError + 82, , lab & ": its own pile length (8'8 T_KAZIK_BOY_AYAK) " & JN(CDbl(v)) & " must be > 0, or empty (= the group's T_KAZIK_BOY)."
    TyPierL = CDbl(v)
End Function

' pile length of pier i: its own, else its group's
Private Function PierL(ByVal i As Long) As Double
    If fdL(i) > 0 Then PierL = fdL(i) Else PierL = tgL(fdGrp(i))
End Function

' deepest pile tip below the head among the piers of group gi (the group's length for an abutment group); who = " (Pn)"
' when it is a pier's own length
Private Function DeepestPile(ByVal gi As Long, ByRef who As String) As Double
    Dim i As Long, found As Boolean, best As Double
    who = ""
    If gi <= nTg Then
        For i = 1 To nSp - 1
            If fdPile(i) Then
                If fdGrp(i) = gi Then
                    If Not found Or PierL(i) > best + FD_EPS Then
                        best = PierL(i): found = True
                        who = IIf(fdL(i) > 0, " (deepest, " & fdLab(i) & ")", "")
                    End If
                End If
            End If
        Next i
    End If
    If Not found Then best = tgL(gi): who = ""
    DeepestPile = best
End Function

' " Pn" in a warning when the pier being founded has its own pile length
Private Function PierTag() As String
    If curPier > 0 Then
        If fdL(curPier) > 0 Then PierTag = " " & fdLab(curPier)
    End If
End Function

Private Function TgLab(ByVal gi As Long) As String
    If kaOn And gi > nTg Then TgLab = KY_SHEET & " A" & tgNo(gi) Else TgLab = "PY group " & tgNo(gi)
End Function

' ---- KA_GEO port (tools/bridge_py/KA_GEO.bas 2026-12-04a, S1): geometry of MIDAS_KENARAYAK 2026-11-19d from plain
'      numbers; changes here: inputs from KgFromKa, the footing plate centres (u, v) kept for the EV rule ----
' ============================================================================
'  geometry (MIDAS_KENARAYAK BuildGeometry)
' ============================================================================
Private Sub KgBuild()
    Dim i As Long, j As Long, k As Long, a As Double, nB As Long, bLin() As Double, bPri() As Long, u As Double
    kgWarn = ""
    If kgMesh < 0.1 Then Err.Raise vbObjectError + 102, , kgNm & ": mesh " & KgS(kgMesh) & " m is too small (0.1 m at least)."
    If kgTFt <= 0 Or kgTSt <= 0 Or kgTBw <= 0 Or kgTWg <= 0 Or kgHStem <= 0 Or kgHBack <= 0 Then Err.Raise vbObjectError + 103, , kgNm & ": thicknesses (footing, stem, back wall, wing walls) and heights must be > 0."
    If kgLEar < 0 Or kgTEr < 0 Then Err.Raise vbObjectError + 103, , kgNm & ": ear-wall length and thickness must be >= 0 (0 = no ear walls)."
    kgEarOn = (kgLEar > KG_EPS And kgTEr > KG_EPS)
    If kgEarOn And (kgHRoot <= 0 Or kgHTip < 0) Then Err.Raise vbObjectError + 103, , kgNm & ": ear-wall heights must be > 0."
    If Abs(kgSkew) >= 60 Then Err.Raise vbObjectError + 104, , kgNm & ": skew " & KgS(kgSkew) & " deg cannot be built (60 deg at most)."
    kgTan = Tan(kgSkew * KG_PI / 180#): kgCos = Cos(kgSkew * KG_PI / 180#)
    kgE0 = (kgB - kgWOut) / 2#
    If kgE0 < -KG_EPS Then Err.Raise vbObjectError + 105, , kgNm & ": wing walls " & KgS(kgWOut) & " m out to out are wider than the footing " & KgS(kgB) & " m."
    If kgE0 < 0 Then kgE0 = 0
    kgXW1 = kgE0 + kgTWg / 2#: kgXW2 = kgB - kgE0 - kgTWg / 2#
    kgFi1 = kgE0 + kgTWg: kgFi2 = kgB - kgE0 - kgTWg
    If kgFi2 - kgFi1 < 0.5 Then Err.Raise vbObjectError + 106, , kgNm & ": clear width between the wing walls is " & KgS(kgFi2 - kgFi1) & " m."
    kgTStV = kgTSt / kgCos
    kgFLv = kgL / kgCos
    kgVBk = kgHeel / kgCos: kgVFr = kgVBk + kgTStV: kgYS = kgVBk + kgTStV / 2#
    kgToeUsed = (kgFLv - kgVFr) * kgCos
    If kgToeUsed < 0.05 Then Err.Raise vbObjectError + 107, , kgNm & ": heel " & KgS(kgHeel) & " + stem " & KgS(kgTSt) & " leave no toe on a footing of " & KgS(kgL) & " m (normal to the stem)."
    If Abs(kgToeUsed - kgToe) > 0.01 Then KgW "Toe from the footing length = " & KgS(Round(kgToeUsed, 3)) & " m (toe input " & KgS(kgToe) & "); the model uses " & KgS(Round(kgToeUsed, 3)) & "."
    kgZFt = kgTFt / 2#: kgZSeat = kgZFt + kgHStem: kgZTop = kgZSeat + kgHBack
    If kgPiled Then
        kgCPx = (kgB - (kgNPx - 1) * kgSPx) / 2#: kgCPy = (kgL - (kgNPy - 1) * kgSPy) / 2#
        If kgNPx < 1 Or kgNPy < 1 Or kgPDia <= 0 Or kgLPile <= 0 Or kgDz <= 0 Then Err.Raise vbObjectError + 108, , kgNm & ": pile count, diameter, length and element length must be > 0."
        If kgCPx < kgPDia / 2# - KG_EPS Or kgCPy < kgPDia / 2# - KG_EPS Then Err.Raise vbObjectError + 108, , kgNm & ": piles do not fit the footing (edge distance " & KgS(Round(kgCPx, 3)) & " / " & KgS(Round(kgCPy, 3)) & " m < D/2)."
        kgNP = kgNPx * kgNPy
        kgNSeg = Int(kgLPile / kgDz + 0.5): If kgNSeg < 1 Then kgNSeg = 1
        kgSegL = kgLPile / kgNSeg
    End If
    ' footing lines across (u); girder lines (priority 2) between the wing walls' inner faces
    nB = 0: ReDim bLin(1 To 64): ReDim bPri(1 To 64)
    KgPushL bLin, bPri, nB, 0, 2: KgPushL bLin, bPri, nB, kgB, 2: KgPushL bLin, bPri, nB, kgE0, 2: KgPushL bLin, bPri, nB, kgXW1, 2: KgPushL bLin, bPri, nB, kgFi1, 2
    KgPushL bLin, bPri, nB, kgFi2, 2: KgPushL bLin, bPri, nB, kgXW2, 2: KgPushL bLin, bPri, nB, kgB - kgE0, 2
    If kgPiled Then
        For i = 0 To kgNPx - 1
            a = kgCPx + i * kgSPx
            KgPushPile bLin, bPri, nB, a, True
        Next i
    End If
    For i = 1 To kgNGw
        u = kgB / 2# + kgGw(i)
        If u < kgFi1 - KG_EPS Or u > kgFi2 + KG_EPS Then Err.Raise vbObjectError + 109, , kgNm & ": girder " & i & " (" & KgS(kgGw(i)) & " m from the centre line) is not on the seat between the wing walls (" & KgS(kgFi1 - kgB / 2#) & " .. " & KgS(kgFi2 - kgB / 2#) & " m)."
        KgPushL bLin, bPri, nB, u, 2
    Next i
    KgLinesFrom bLin, bPri, nB, 1.1 * kgMesh, kgUF, kgNUF, "Footing lines across"
    ' footing lines along (v); pile rows at their normal distance / cos(skew) (M21)
    nB = 0: ReDim bLin(1 To 64): ReDim bPri(1 To 64)
    KgPushL bLin, bPri, nB, 0, 2: KgPushL bLin, bPri, nB, kgFLv, 2: KgPushL bLin, bPri, nB, kgVBk, 2: KgPushL bLin, bPri, nB, kgYS, 2: KgPushL bLin, bPri, nB, kgVFr, 2
    If kgPiled Then
        For j = 0 To kgNPy - 1
            a = (kgCPy + j * kgSPy) / kgCos
            KgPushPile bLin, bPri, nB, a, False
        Next j
    End If
    KgLinesFrom bLin, bPri, nB, 1.1 * kgMesh, kgVF, kgNVF, "Footing lines along"
    ' wall levels
    kgNZW = 0: ReDim kgZW(1 To 256)
    KgPushV kgZW, kgNZW, 0: KgPushV kgZW, kgNZW, kgZFt
    k = Int(kgHStem / kgMesh + 0.5): If k < 1 Then k = 1
    For i = 1 To k: KgPushV kgZW, kgNZW, kgZFt + kgHStem * i / k: Next i
    k = Int(kgHBack / kgMesh + 0.5): If k < 1 Then k = 1
    For i = 1 To k: KgPushV kgZW, kgNZW, kgZSeat + kgHBack * i / k: Next i
    ' ear walls: 0 back to -lEar
    kgNVE = 0: ReDim kgVE(1 To 64)
    If kgEarOn Then
        k = Int(kgLEar / (1.5 * kgMesh) + 0.5): If k < 1 Then k = 1
        For i = 0 To k: KgPushV kgVE, kgNVE, -kgLEar * i / k: Next i
    End If
    ' elements
    Set kgKey = CreateObject("Scripting.Dictionary")
    kgNN = 0: kgNE = 0: kgNR = 0: kgNK = 0: kgPlaced = False
    ReDim kgX(1 To 4096): ReDim kgY(1 To 4096): ReDim kgZ(1 To 4096)
    ReDim kgEKind(1 To 4096): ReDim kgEMem(1 To 4096): ReDim kgENn(1 To 4096): ReDim kgENd(1 To 4096, 1 To 4)
    ReDim kgET(1 To 4096): ReDim kgEOff(1 To 4096): ReDim kgERj(1 To 4096): ReDim kgEPs(1 To 4096): ReDim kgECu(1 To 4096): ReDim kgECv(1 To 4096)
    KgFooting
    KgWall KG_STEM
    KgWall KG_BACK
    KgWing KG_WINGL
    KgWing KG_WINGR
    If kgNVE > 1 Then
        KgEar KG_EARL
        KgEar KG_EARR
    End If
    kgNPl = kgNE
    KgSeatStem
    If kgPiled Then KgPiles
End Sub

Private Sub KgW(ByVal t As String)
    kgWarn = kgWarn & "- " & kgNm & ": " & t & vbCrLf
End Sub

Private Sub KgPushV(arr() As Double, ByRef n As Long, ByVal v As Double)
    n = n + 1
    If n > UBound(arr) Then ReDim Preserve arr(1 To 2 * UBound(arr))
    arr(n) = v
End Sub

' pile axis (priority 1) and the two lines of the square inscribed in the pile circle (priority 0); across the
' bridge the square lines are skipped inside a wing-wall footprint; along the bridge they keep the normal distance
Private Sub KgPushPile(arr() As Double, pri() As Long, ByRef n As Long, ByVal a As Double, ByVal across As Boolean)
    Dim d As Double, k As Long, v As Double
    d = kgPDia / (2# * Sqr(2#))
    If Not across Then d = d / kgCos
    For k = -1 To 1
        v = a + k * d
        If across And k <> 0 Then
            If (v > kgE0 + KG_EPS And v < kgFi1 - KG_EPS) Or (v > kgFi2 + KG_EPS And v < kgB - kgE0 - KG_EPS) Then GoTo NextK
        End If
        KgPushL arr, pri, n, v, IIf(k = 0, 1, 0)
NextK:
    Next k
End Sub

Private Sub KgPushL(arr() As Double, pri() As Long, ByRef n As Long, ByVal v As Double, ByVal p As Long)
    n = n + 1
    If n > UBound(arr) Then
        ReDim Preserve arr(1 To 2 * UBound(arr)): ReDim Preserve pri(1 To 2 * UBound(pri))
    End If
    arr(n) = v: pri(n) = p
End Sub

' sorted unique lines inside [first, last of the outline], each gap in round(gap / stp) parts; priority 2 = outline,
' walls and girders, 1 = pile axis, 0 = pile-square line (snapped onto a line closer than 0.2 x mesh)
Private Sub KgLinesFrom(bLin() As Double, bPri() As Long, ByVal nB As Long, ByVal stp As Double, out() As Double, ByRef nOut As Long, ByVal what As String)
    Dim i As Long, j As Long, t As Double, tp As Long, k As Long, lo As Double, hi As Double, u() As Double, up() As Long, nU As Long
    Dim tol As Double, nSnap As Long, nClose As Long, mv As Double, mvMax As Double
    lo = bLin(1): hi = bLin(2)
    tol = 0.2 * kgMesh
    For i = 2 To nB
        t = bLin(i): tp = bPri(i): j = i - 1
        Do While j >= 1
            If bLin(j) <= t Then Exit Do
            bLin(j + 1) = bLin(j): bPri(j + 1) = bPri(j): j = j - 1
        Loop
        bLin(j + 1) = t: bPri(j + 1) = tp
    Next i
    ReDim u(1 To nB): ReDim up(1 To nB): nU = 0
    For i = 1 To nB
        If bLin(i) >= KgMin(lo, hi) - KG_EPS And bLin(i) <= KgMax(lo, hi) + KG_EPS Then
            If nU = 0 Then
                nU = 1: u(1) = bLin(i): up(1) = bPri(i)
            ElseIf bLin(i) - u(nU) <= 0.0001 Then
                If bPri(i) > up(nU) Then up(nU) = bPri(i)
            ElseIf bLin(i) - u(nU) < tol And (bPri(i) = 0 Or up(nU) = 0) Then
                mv = bLin(i) - u(nU): If mv > mvMax Then mvMax = mv
                nSnap = nSnap + 1
                If bPri(i) > up(nU) Then u(nU) = bLin(i): up(nU) = bPri(i)
            Else
                If bLin(i) - u(nU) < tol Then nClose = nClose + 1
                nU = nU + 1: u(nU) = bLin(i): up(nU) = bPri(i)
            End If
        End If
    Next i
    If nSnap > 0 Then KgW what & ": " & nSnap & " pile-square mesh line(s) closer than " & KgS(tol) & " m to another line snapped onto it (largest move " & KgS(Round(mvMax, 3)) & " m)."
    If nClose > 0 Then KgW what & ": " & nClose & " pair(s) of wall / pile / girder lines closer than " & KgS(tol) & " m; the narrow plates between them are kept."
    nOut = 0: ReDim out(1 To 512)
    KgPushV out, nOut, u(1)
    For i = 2 To nU
        k = Int((u(i) - u(i - 1)) / stp + 0.5): If k < 1 Then k = 1
        For j = 1 To k
            KgPushV out, nOut, u(i - 1) + (u(i) - u(i - 1)) * j / k
        Next j
    Next i
End Sub

Private Function KgMin(ByVal a As Double, ByVal b As Double) As Double
    KgMin = IIf(a < b, a, b)
End Function

Private Function KgMax(ByVal a As Double, ByVal b As Double) As Double
    KgMax = IIf(a > b, a, b)
End Function

Private Function KgIn(ByVal x As Double, ByVal a As Double, ByVal b As Double) As Boolean
    KgIn = (x >= a - KG_EPS And x <= b + KG_EPS)
End Function

Private Sub KgFooting()
    Dim i As Long, j As Long, n(1 To 4) As Long, cu As Double, cv As Double, rj As Boolean
    For i = 1 To kgNUF - 1
        For j = 1 To kgNVF - 1
            n(1) = KgNodeAt(kgUF(i), kgVF(j), 0): n(2) = KgNodeAt(kgUF(i + 1), kgVF(j), 0)
            n(3) = KgNodeAt(kgUF(i + 1), kgVF(j + 1), 0): n(4) = KgNodeAt(kgUF(i), kgVF(j + 1), 0)
            cu = (kgUF(i) + kgUF(i + 1)) / 2#: cv = (kgVF(j) + kgVF(j + 1)) / 2#
            rj = ((KgIn(cu, kgE0, kgFi1) Or KgIn(cu, kgFi2, kgB - kgE0)) And cv <= kgVFr + KG_EPS) Or (KgIn(cv, kgVBk, kgVFr) And KgIn(cu, kgE0, kgB - kgE0))
            KgPlate KG_FOOT, kgTFt, 0, n, 4, 0, 0, 1, rj, Not rj, cu, cv
        Next j
    Next i
End Sub

Private Sub KgWall(ByVal mem As Long)
    Dim i As Long, k As Long, n(1 To 4) As Long, cu As Double, cz As Double, rj As Boolean, zA As Double, zB As Double
    zA = IIf(mem = KG_STEM, 0, kgZSeat): zB = IIf(mem = KG_STEM, kgZSeat, kgZTop)
    For i = 1 To kgNUF - 1
        If kgUF(i) >= kgXW1 - KG_EPS And kgUF(i + 1) <= kgXW2 + KG_EPS Then
            For k = 1 To kgNZW - 1
                If kgZW(k) >= zA - KG_EPS And kgZW(k + 1) <= zB + KG_EPS Then
                    n(1) = KgNodeAt(kgUF(i), kgYS, kgZW(k)): n(2) = KgNodeAt(kgUF(i + 1), kgYS, kgZW(k))
                    n(3) = KgNodeAt(kgUF(i + 1), kgYS, kgZW(k + 1)): n(4) = KgNodeAt(kgUF(i), kgYS, kgZW(k + 1))
                    cu = (kgUF(i) + kgUF(i + 1)) / 2#: cz = (kgZW(k) + kgZW(k + 1)) / 2#
                    rj = (cz < kgZFt) Or (cu < kgFi1) Or (cu > kgFi2)
                    ' local z toward the fill (-y); back wall offset (stem - back wall) / 2 toward the fill
                    If mem = KG_STEM Then
                        KgPlate mem, kgTSt, 0, n, 4, 0, -1, 0, rj, (cz > kgZFt)
                    Else
                        KgPlate mem, kgTBw, (kgTSt - kgTBw) / 2#, n, 4, 0, -1, 0, rj, True
                    End If
                End If
            Next k
        End If
    Next i
End Sub

Private Sub KgWing(ByVal mem As Long)
    Dim j As Long, k As Long, n(1 To 4) As Long, x As Double, cv As Double, cz As Double, rj As Boolean
    x = IIf(mem = KG_WINGL, kgXW1, kgXW2)
    For j = 1 To kgNVF - 1
        If kgVF(j + 1) <= kgYS + KG_EPS Then
            For k = 1 To kgNZW - 1
                n(1) = KgNodeAt(x, kgVF(j), kgZW(k)): n(2) = KgNodeAt(x, kgVF(j + 1), kgZW(k))
                n(3) = KgNodeAt(x, kgVF(j + 1), kgZW(k + 1)): n(4) = KgNodeAt(x, kgVF(j), kgZW(k + 1))
                cv = (kgVF(j) + kgVF(j + 1)) / 2#: cz = (kgZW(k) + kgZW(k + 1)) / 2#
                rj = (cz < kgZFt) Or (cv > kgVBk)
                KgPlate mem, kgTWg, 0, n, 4, IIf(mem = KG_WINGL, 1, -1), 0, 0, rj, Not rj, x, cv
            Next k
        End If
    Next j
End Sub

' ear wall: bottom edge from zTop - hRoot at v = 0 to zTop - hTip at v = -lEar, snapped to the wall levels; a column
' whose bottom steps is closed by triangles
Private Sub KgEar(ByVal mem As Long)
    Dim i As Long, k As Long, x As Double, b() As Long, lo As Long, hi As Long, n(1 To 4) As Long, deep As Double, shal As Double, zb As Double, nrm As Double
    x = IIf(mem = KG_EARL, kgXW1, kgXW2): nrm = IIf(mem = KG_EARL, 1, -1)
    ReDim b(1 To kgNVE)
    For i = 1 To kgNVE
        zb = kgZTop - kgHRoot + (kgHRoot - kgHTip) * (-kgVE(i) / kgLEar)
        b(i) = KgNearestLevel(zb)
    Next i
    For i = 1 To kgNVE - 1
        lo = IIf(b(i) < b(i + 1), b(i), b(i + 1)): hi = IIf(b(i) > b(i + 1), b(i), b(i + 1))
        For k = hi To kgNZW - 1
            n(1) = KgNodeAt(x, kgVE(i + 1), kgZW(k)): n(2) = KgNodeAt(x, kgVE(i), kgZW(k))
            n(3) = KgNodeAt(x, kgVE(i), kgZW(k + 1)): n(4) = KgNodeAt(x, kgVE(i + 1), kgZW(k + 1))
            KgPlate mem, kgTEr, kgOffEar, n, 4, nrm, 0, 0, False, False
        Next k
        If hi > lo Then
            If b(i) < b(i + 1) Then deep = kgVE(i): shal = kgVE(i + 1) Else deep = kgVE(i + 1): shal = kgVE(i)
            For k = lo To hi - 1
                n(1) = KgNodeAt(x, shal, kgZW(hi)): n(2) = KgNodeAt(x, deep, kgZW(k)): n(3) = KgNodeAt(x, deep, kgZW(k + 1)): n(4) = 0
                KgPlate mem, kgTEr, kgOffEar, n, 3, nrm, 0, 0, False, False
            Next k
        End If
    Next i
End Sub

Private Function KgNearestLevel(ByVal z As Double) As Long
    Dim k As Long, best As Long, d As Double
    best = 1: d = 1E+30
    For k = 1 To kgNZW
        If Abs(kgZW(k) - z) < d Then d = Abs(kgZW(k) - z): best = k
    Next k
    If best >= kgNZW Then best = kgNZW - 1
    KgNearestLevel = best
End Function

' local node (u, v, z): x = u, y = v + (u - B/2) tan(theta); merged at 4 decimals (KENARAYAK KeyOf)
Private Function KgNodeAt(ByVal u As Double, ByVal v As Double, ByVal z As Double) As Long
    Dim k As String, x As Double, y As Double
    x = u: y = v + (u - kgB / 2#) * kgTan
    k = KgKeyOf(x, y, z)
    If kgKey.Exists(k) Then KgNodeAt = kgKey(k): Exit Function
    KgNodeAt = KgNewNode(x, y, z)
    kgKey(k) = KgNodeAt
End Function

Private Function KgNodeFind(ByVal u As Double, ByVal v As Double, ByVal z As Double) As Long
    Dim k As String
    k = KgKeyOf(u, v + (u - kgB / 2#) * kgTan, z)
    If kgKey.Exists(k) Then KgNodeFind = kgKey(k)
End Function

Private Function KgNewNode(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Long
    kgNN = kgNN + 1
    If kgNN > UBound(kgX) Then
        ReDim Preserve kgX(1 To 2 * UBound(kgX)): ReDim Preserve kgY(1 To 2 * UBound(kgY)): ReDim Preserve kgZ(1 To 2 * UBound(kgZ))
    End If
    kgX(kgNN) = x: kgY(kgNN) = y: kgZ(kgNN) = z
    KgNewNode = kgNN
End Function

Private Function KgKeyOf(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    KgKeyOf = Trim$(Str$(Round(x, 4))) & "|" & Trim$(Str$(Round(y, 4))) & "|" & Trim$(Str$(Round(z, 4)))
End Function

' plate of nn = 3 or 4 nodes (local frame); when its normal points away from (dx, dy, dz) the plate is mirrored along
' its first edge (1 <-> 2, 3 <-> 4): local x stays along that edge, local y keeps its direction (owner 2026-12-28)
Private Sub KgPlate(ByVal mem As Long, ByVal t As Double, ByVal off As Double, n() As Long, ByVal nn As Long, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal rj As Boolean, ByVal ps As Boolean, _
        Optional ByVal cu As Double = 0, Optional ByVal cv As Double = 0)
    Dim ax As Double, ay As Double, az As Double, bx As Double, by As Double, bz As Double, cx As Double, cy As Double, cz As Double, q As Long, last As Long
    last = nn
    ax = kgX(n(2)) - kgX(n(1)): ay = kgY(n(2)) - kgY(n(1)): az = kgZ(n(2)) - kgZ(n(1))
    bx = kgX(n(last)) - kgX(n(1)): by = kgY(n(last)) - kgY(n(1)): bz = kgZ(n(last)) - kgZ(n(1))
    cx = ay * bz - az * by: cy = az * bx - ax * bz: cz = ax * by - ay * bx
    If cx * dx + cy * dy + cz * dz < 0 Then
        q = n(1): n(1) = n(2): n(2) = q
        If nn = 4 Then q = n(3): n(3) = n(4): n(4) = q
    End If
    KgGrowE
    kgEKind(kgNE) = 1: kgEMem(kgNE) = mem: kgENn(kgNE) = nn: kgET(kgNE) = t: kgEOff(kgNE) = off
    For q = 1 To 4: kgENd(kgNE, q) = IIf(q <= nn, n(q), 0): Next q
    kgERj(kgNE) = rj: kgEPs(kgNE) = ps: kgECu(kgNE) = cu: kgECv(kgNE) = cv
End Sub

Private Sub KgGrowE()
    Dim m As Long, a() As Long, i As Long, j As Long
    kgNE = kgNE + 1
    If kgNE <= UBound(kgEKind) Then Exit Sub
    m = 2 * UBound(kgEKind)
    ReDim Preserve kgEKind(1 To m): ReDim Preserve kgEMem(1 To m): ReDim Preserve kgENn(1 To m): ReDim Preserve kgET(1 To m)
    ReDim Preserve kgEOff(1 To m): ReDim Preserve kgERj(1 To m): ReDim Preserve kgEPs(1 To m): ReDim Preserve kgECu(1 To m): ReDim Preserve kgECv(1 To m)
    ReDim a(1 To m, 1 To 4)
    For i = 1 To UBound(kgENd, 1)
        For j = 1 To 4: a(i, j) = kgENd(i, j): Next j
    Next i
    kgENd = a
End Sub

' seat = stem-top nodes from wing-wall axis to wing-wall axis (slaves of the seat rigid link, owner 2026-12-04 as the
' example model); stem nodes for the fill mass (owner Q3) = every stem node between the wing walls' inner faces from the
' footing top to the stem top
Private Sub KgSeatStem()
    Dim i As Long, k As Long, nd As Long
    ReDim kgSeat(1 To kgNUF): kgNSeat = 0
    ReDim kgStem(1 To kgNUF * kgNZW): kgNStem = 0
    For i = 1 To kgNUF
        If kgUF(i) >= kgXW1 - KG_EPS And kgUF(i) <= kgXW2 + KG_EPS Then
            nd = KgNodeFind(kgUF(i), kgYS, kgZSeat)
            If nd > 0 Then kgNSeat = kgNSeat + 1: kgSeat(kgNSeat) = nd
        End If
        If kgUF(i) >= kgFi1 - KG_EPS And kgUF(i) <= kgFi2 + KG_EPS Then
            For k = 1 To kgNZW
                If kgZW(k) >= kgZFt - KG_EPS And kgZW(k) <= kgZSeat + KG_EPS Then
                    nd = KgNodeFind(kgUF(i), kgYS, kgZW(k))
                    If nd > 0 Then kgNStem = kgNStem + 1: kgStem(kgNStem) = nd
                End If
            Next k
        End If
    Next i
    If kgNSeat < 2 Then Err.Raise vbObjectError + 110, , kgNm & ": fewer than two stem-top nodes between the wing-wall axes."
End Sub

' piles (KENARAYAK BuildPiles, geometry only): pile p = nPy * i + j (i across, j along), head at the footing bottom,
' nodes after the plate nodes in pile order, level s from the head; rigid link footing node (master) -> head
Private Sub KgPiles()
    Dim i As Long, j As Long, s As Long, p As Long, u As Double, v As Double, x As Double, y As Double, m As Long, nd As Long, prev As Long
    For i = 0 To kgNPx - 1
        For j = 0 To kgNPy - 1
            p = kgNPy * i + j
            u = kgCPx + i * kgSPx: v = (kgCPy + j * kgSPy) / kgCos
            m = KgNodeFind(u, v, 0)
            If m = 0 Then Err.Raise vbObjectError + 111, , kgNm & ": pile " & p + 1 & " is not on a footing node."
            x = u: y = v + (u - kgB / 2#) * kgTan
            For s = 0 To kgNSeg
                nd = KgNewNode(x, y, -kgZFt - s * kgSegL)
                kgNK = kgNK + 1
                If kgNK = 1 Then
                    ReDim kgKN(1 To kgNP * (kgNSeg + 1)): ReDim kgKD(1 To kgNP * (kgNSeg + 1)): ReDim kgKS(1 To kgNP * (kgNSeg + 1))
                    ReDim kgKI(1 To kgNP * (kgNSeg + 1)): ReDim kgKJ(1 To kgNP * (kgNSeg + 1))
                End If
                kgKN(kgNK) = nd: kgKD(kgNK) = s * kgSegL: kgKS(kgNK) = s: kgKI(kgNK) = i: kgKJ(kgNK) = j
                If s = 0 Then
                    kgNR = kgNR + 1
                    If kgNR = 1 Then ReDim kgRM(1 To kgNP): ReDim kgRS(1 To kgNP)
                    kgRM(kgNR) = m: kgRS(kgNR) = nd
                Else
                    KgGrowE
                    kgEKind(kgNE) = 2: kgEMem(kgNE) = 0: kgENn(kgNE) = 2: kgET(kgNE) = kgPDia: kgEOff(kgNE) = 0
                    kgENd(kgNE, 1) = prev: kgENd(kgNE, 2) = nd: kgENd(kgNE, 3) = 0: kgENd(kgNE, 4) = 0
                End If
                prev = nd
            Next s
        Next j
    Next i
End Sub

' ============================================================================
'  placement in the bridge frame
' ============================================================================
' side 1 = A1 (local +y = +chord of span 1), 2 = A2 (local +y = -chord of the last span); chordDeg = that span's chord
' direction in plan (degrees from model X); (ox, oy) = abutment axis point; zSeat = seat level (bearing bottom)
Private Sub KgPlace(ByVal side As Long, ByVal ox As Double, ByVal oy As Double, ByVal chordDeg As Double, ByVal zSeat As Double)
    Dim i As Long, w As Double, d As Double, c As Double
    c = chordDeg * KG_PI / 180#
    kgTx = Cos(c): kgTy = Sin(c)
    If side = 2 Then kgTx = -kgTx: kgTy = -kgTy
    kgSx = kgTy: kgSy = -kgTx
    kgOx = ox: kgOy = oy: kgZ0 = zSeat
    ReDim kgGX(1 To kgNN): ReDim kgGY(1 To kgNN): ReDim kgGZ(1 To kgNN)
    For i = 1 To kgNN
        w = kgX(i) - kgB / 2#: d = kgY(i) - kgYS
        kgGX(i) = kgOx + w * kgSx + d * kgTx
        kgGY(i) = kgOy + w * kgSy + d * kgTy
        kgGZ(i) = kgZ0 + kgZ(i) - kgZSeat
    Next i
    kgPlaced = True
End Sub

Private Function KgS(ByVal v As Double) As String
    KgS = Trim$(Str$(v))
End Function

' ============================================================================
'  ENGINE (copied from MIDAS_USTYAPI)
' ============================================================================
Private Function OpenWb(ByVal p As String, ByRef opened As Boolean) As Workbook
    Dim w As Workbook, nm As String
    nm = Mid$(p, InStrRev(p, "\") + 1)
    For Each w In Application.Workbooks
        If StrComp(w.Name, nm, vbTextCompare) = 0 Then Set OpenWb = w: Exit Function
    Next w
    Application.ScreenUpdating = False
    Set OpenWb = Application.Workbooks.Open(Filename:=p, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    Application.ScreenUpdating = True
    opened = True
End Function

Private Sub ReadGirder(wb As Workbook, ByVal typ As String, Optional ByVal isY As Boolean = False)
    Dim t(1 To 12) As Double
    Dim r As Range, hr As Long, rr As Long, cc As Long, i As Long, nm As Variant, col As Long, found As Boolean
    Set r = NmRange(wb, "G_KIRIS_TABLOSU")
    ' the header row (Ad, b2, ...) may sit just above the named range
    hr = r.Row - 2: If hr < 1 Then hr = 1
    Set r = r.Worksheet.Range(r.Worksheet.Cells(hr, r.Column), r.Cells(r.Rows.Count, r.Columns.Count))
    For hr = 1 To r.Rows.Count
        For cc = 1 To r.Columns.Count
            If Trim$(CStr(r.Cells(hr, cc).Value)) = "b2" Then GoTo HaveHeader
        Next cc
    Next hr
    Err.Raise vbObjectError + 4, , "KIRIS_INPUT: header row with b2 not found."
HaveHeader:
    For rr = hr + 1 To r.Rows.Count
        If StrComp(Trim$(CStr(r.Cells(rr, 1).Value)), Trim$(typ), vbTextCompare) = 0 Then found = True: Exit For
    Next rr
    If Not found Then Err.Raise vbObjectError + 5, , "KIRIS_INPUT: girder type '" & typ & "' not found."
    nm = Array("b2", "b3", "b4", "b5", "b6", "b7", "h2", "h3", "h4", "h5", "h6", "h7")
    For i = 0 To 11
        col = 0
        For cc = 1 To r.Columns.Count
            If Trim$(CStr(r.Cells(hr, cc).Value)) = nm(i) Then col = cc: Exit For
        Next cc
        If col = 0 Then Err.Raise vbObjectError + 6, , "KIRIS_INPUT: column " & nm(i) & " not found."
        t(i + 1) = NumOr0(r.Cells(rr, col).Value) / 100#
    Next i
    If isY Then
        For i = 1 To 12: kbY(i) = t(i): Next i
        If Abs(t(7) + t(8) + t(9) + t(10) + t(11) + t(12) - Hg) > 0.001 Then Err.Raise vbObjectError + 12, , "KIRIS_INPUT: '" & typ & "' height differs from the span girder."
        Exit Sub
    End If
    For i = 1 To 12: kb(i) = t(i): Next i
    Dim hs As Double: hs = kb(7) + kb(8) + kb(9) + kb(10) + kb(11) + kb(12)
    If Abs(hs - Hg) > 0.001 Then warnText = warnText & "- KIRIS_INPUT h2..h7 = " & hs & " m, G_KIRIS_YUKSEKLIGI = " & Hg & " m (KIRIS_INPUT used)." & vbCrLf
    Hg = hs
    If Abs(kb(1) / 2 - (kb(2) / 2 + kb(4) + kb(5))) > 0.0005 Then warnText = warnText & "- KIRIS_INPUT: b2/2 <> b3/2 + b5 + b6." & vbCrLf
    If Abs(kb(3) / 2 - (kb(2) / 2 + kb(6))) > 0.0005 Then warnText = warnText & "- KIRIS_INPUT: b4/2 <> b3/2 + b7." & vbCrLf
End Sub

' db/CO_S (Section Color): W = wireframe (2D), HF = hidden fill (3D surface), HE = hidden edge (3D outline)
Private Function SectColorJson() As String
    Dim i As Long, s As String
    For i = 1 To nDk
        s = s & ColorItem(DeckSec(i), 45, 110, 200, i) & "," & ColorItem(SlabSec(i), 60, 140, 75, i) & ","
    Next i
    s = s & ColorItem(SEC_CAP, 205, 125, 40, 1)
    For i = 1 To nPS
        s = s & "," & ColorItem(SEC_PIER0 + i - 1, 150, 150, 150, i)
    Next i
    SectColorJson = "{""Assign"":{" & s & "}}"
End Function

Private Function ColorItem(ByVal no As Long, ByVal r As Long, ByVal g As Long, ByVal bl As Long, ByVal typeNo As Long) As String
    Dim f As Double, v(1 To 3) As Long, t(1 To 3) As Long, k As Long
    f = 1 - SECT_SHADE_STEP * (typeNo - 1)
    If f < 0.4 Then f = 0.4
    v(1) = CLng(r * f): v(2) = CLng(g * f): v(3) = CLng(bl * f)
    For k = 1 To 3
        t(k) = CLng(v(k) + (255 - v(k)) * SECT_FILL_TINT)
    Next k
    ColorItem = QS(CStr(no)) & ":{""W_R"":" & v(1) & ",""W_G"":" & v(2) & ",""W_B"":" & v(3) & _
        ",""HF_R"":" & t(1) & ",""HF_G"":" & t(2) & ",""HF_B"":" & t(3) & _
        ",""HE_R"":" & v(1) & ",""HE_G"":" & v(2) & ",""HE_B"":" & v(3) & ",""bBLEMD"":false,""FACT"":0.5}"
End Function

Private Function AddNode(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Long
    Dim k As String
    k = JN(Round(x, 6)) & "|" & JN(Round(y, 6)) & "|" & JN(Round(z, 6))
    If nodeKey.Exists(k) Then AddNode = nodeKey(k): Exit Function
    nCnt = nCnt + 1
    If nCnt > UBound(nX) Then ReDim Preserve nX(1 To nCnt * 2): ReDim Preserve nY(1 To nCnt * 2): ReDim Preserve nZ(1 To nCnt * 2)
    nX(nCnt) = Round(x, 6): nY(nCnt) = Round(y, 6): nZ(nCnt) = Round(z, 6)
    nodeKey(k) = nCnt
    AddNode = nCnt
End Function

Private Function AddElem(ByVal mat As Long, ByVal sec As Long, ByVal a As Long, ByVal b As Long) As Long
    eCnt = eCnt + 1
    If eCnt > UBound(eMat) Then ReDim Preserve eMat(1 To eCnt * 2): ReDim Preserve eSec(1 To eCnt * 2): ReDim Preserve eN1(1 To eCnt * 2): ReDim Preserve eN2(1 To eCnt * 2)
    eMat(eCnt) = mat: eSec(eCnt) = sec: eN1(eCnt) = a: eN2(eCnt) = b
    AddElem = eCnt
End Function

Private Sub AddX(d As Object, ByVal v As Double)
    Dim k As Variant
    For Each k In d.Keys
        If Abs(CDbl(d(k)) - v) < 0.0005 Then Exit Sub
    Next k
    d(CStr(d.Count)) = v
End Sub

' the value kept in d nearest to v when it lies within tol, else v (a column top is tied to that cap node)
Private Function NearX(d As Object, ByVal v As Double, ByVal tol As Double) As Double
    Dim k As Variant, best As Double
    NearX = v: best = tol
    For Each k In d.Keys
        If Abs(CDbl(d(k)) - v) <= best Then best = Abs(CDbl(d(k)) - v): NearX = CDbl(d(k))
    Next k
End Function

Private Function SortedKeys(d As Object) As Variant
    Dim a() As Double, i As Long, j As Long, t As Double, k As Variant
    ReDim a(1 To d.Count)
    For Each k In d.Keys: i = i + 1: a(i) = d(k): Next k
    For i = 1 To UBound(a) - 1
        For j = i + 1 To UBound(a)
            If a(j) < a(i) Then t = a(i): a(i) = a(j): a(j) = t
        Next j
    Next i
    SortedKeys = a
End Function

Private Function EnDb(ByVal cls As String) As String
    Dim a As Variant, i As Long, c As String
    c = UCase$(Replace(Trim$(cls), " ", ""))
    a = Array("C12/15", "C16/20", "C20/25", "C25/30", "C30/37", "C35/45", "C40/50", "C45/55", "C50/60", "C55/67", "C60/75", "C70/85", "C80/95", "C90/105")
    For i = 0 To UBound(a)
        If Split(a(i), "/")(0) = c Or a(i) = c Then EnDb = a(i): Exit Function
    Next i
    Err.Raise vbObjectError + 11, , "Concrete class '" & cls & "' has no EN04(RC) database name."
End Function

Private Sub Add(ByVal ep As String, ByVal body As String)
    payloads.Add Array(ep, body)
End Sub

' PRES and THIK (foundation and abutment gates), PSSF and NMAS (abutment gate) join only when the open model holds them
' (CleanProbe), in the delete order: loads before their cases, thickness after the plates, PSSF with SECF, NMAS before
' the nodes
Private Function CleanTables() As Variant
    Dim a As Variant, s As String
    a = Array("LCOM-CONC", "LCOM-GEN", "BCCT", "DYNF", "SPLC", "SPFC", "ETMP", "CNLD", "STCT", "TDPL", "TDCS", "TDNA", "TDGR", "TDNT", "CSCS", "STAG", _
        "DYFG", "MVLDeu", "MVHL", "LLAN", "MVCD", "THGC", "EIGV", "ACTL", "LTOM", "PDEL", "BMLD", "BODF", "STMP", "LDGR", "STLD", "ESSF", "SECF", "MLFC", _
        "NSPR", "ELNK", "RIGD", "CONS", "SKEW", "BNGR", "GRUP", "ELEM", "NODE", "SECT", "TMAT", "TDME", "TDMT", "MATL")
    If cleanExtra <> "" Then
        s = "|" & Join(a, "|") & "|"
        If InStr(cleanExtra, "|PRES|") > 0 Then s = Replace(s, "|BMLD|", "|PRES|BMLD|")
        If InStr(cleanExtra, "|THIK|") > 0 Then s = Replace(s, "|SECT|", "|SECT|THIK|")
        If InStr(cleanExtra, "|PSSF|") > 0 Then s = Replace(s, "|SECF|", "|PSSF|SECF|")
        If InStr(cleanExtra, "|NMAS|") > 0 Then s = Replace(s, "|NSPR|", "|NMAS|NSPR|")
        a = Split(Mid$(s, 2, Len(s) - 2), "|")
    End If
    CleanTables = a
End Function

' The project comment of a model built by this macro says which type it is (ends SEISMIC or not).
Private Function ModelTypeOk(ByRef msg As String) As Boolean
    Dim pj As String, was As String, txt As String
    ModelTypeOk = True
    If Not Api("GET", "db/PJCF", "", pj) Then Exit Function
    If InStr(pj, SCRIPT_ID) = 0 Then Exit Function
    was = IIf(InStr(pj, " SEISMIC") > 0, "SEISMIC", IIf(InStr(pj, " RTI") > 0, "RTI", "STATIC"))
    If was = ModelName() Then Exit Function
    txt = "The model open in Civil NX is a " & was & " model, but you are building the " & ModelName() & " model."
    If askUser Then
        If UiMsg(txt & vbCrLf & vbCrLf & "WIPE it anyway?", vbYesNo + vbExclamation + vbDefaultButton2, MSG_TITLE) = vbYes Then Exit Function
    End If
    msg = "STOPPED: " & txt & " Nothing was changed. Open the right .mcb, or use an empty file."
    ModelTypeOk = False
End Function

Private Function ModelName() As String
    ModelName = IIf(seisMode, "SEISMIC", IIf(rtiMode, "RTI", "STATIC"))
End Function

' stiffness factors of the seismic model: one record per section, no boundary group
Private Function SecfCheck() As String
    Dim resp As String, n As Long, nWant As Long, sReport As String
    nWant = 2 * nDk + 1 + IIf(crOn, 0, nPS) + IIf(fndOn Or kaOn, nPileSec, 0)
    If Not Api("GET", "db/SECF", "", resp) Then SecfCheck = "  stiffness factors: FAIL (db/SECF not readable)" & vbCrLf: Exit Function
    n = CountOf(resp, """IYY_SF"":")
    sReport = "  stiffness factors " & n & " / " & nWant
    If n <> nWant Then sReport = sReport & "  FAIL"
    SecfCheck = sReport & vbCrLf
    If Not crOn Then Exit Function
    sReport = CrEssf(1, nWant)
    If Not Api("GET", "db/ESSF", "", resp) Then SecfCheck = SecfCheck & "  column element factors: FAIL (db/ESSF not readable)" & vbCrLf: Exit Function
    n = CountOf(resp, """IYY_SF"":")
    SecfCheck = SecfCheck & "  column element factors " & n & " / " & nWant & IIf(n <> nWant, "  FAIL", "") & vbCrLf
End Function

Private Function CleanModel() As String
    Dim t As Variant, resp As String, remain As String, nTry As Long
    ' pass 1: keyless DELETE of every table; pass 2: what is still there is deleted BY KEY
    ' (Civil NX answers 200 to a keyless DELETE of db/ACTL but keeps the record; with
    ' {"Argument":["1"]} it is removed - tested live 2026-11-03).
    Dim leftTbl As Collection, keys As String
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
    ' ChrW keeps this file ASCII: 9608 full block, 9617 light shade
    Application.StatusBar = "MIDAS_KOPRU  [" & String(filled, ChrW(9608)) & String(PROG_BAR_WIDTH - filled, ChrW(9617)) & _
        "] " & pct & "%   (" & progStep & "/" & progTotal & ")  " & stepName
    On Error GoTo 0
    DoEvents
End Sub

Private Function Api(ByVal method As String, ByVal ep As String, ByVal body As String, ByRef resp As String) As Boolean
    Api = McApi(method, ep, body, resp)
    If McStatus() = 404 Then McForgetKey
End Function

Private Function GetKey() As Boolean
    GetKey = McGetKey(ThisWorkbook, True, MSG_TITLE)
End Function

Private Function SectArea(ByVal resp As String, ByVal key As String) As Double
    Dim p As Long, q As Long
    p = InStr(1, resp, """" & key & """:{")
    If p = 0 Then Exit Function
    p = InStr(p, resp, """AREA"":")
    If p = 0 Then Exit Function
    q = p + 7
    SectArea = Val(Mid$(resp, q, 30))
End Function

Private Function FitBox(ByVal txt As String, ByVal tag As String, ByVal reserve As Long) As String
    FitBox = txt
    Exit Function
    Dim lim As Long, p As String
    lim = 1000 - reserve
    If Len(txt) <= lim Then FitBox = txt: Exit Function
    On Error Resume Next
    p = ThisWorkbook.Path & "\MIDAS"
    MakeDir p
    If Err.Number <> 0 Or Len(Dir$(p, vbDirectory)) = 0 Then Err.Clear: p = Environ$("TEMP")
    p = p & "\" & tag & ".txt"
    WriteText p, txt
    On Error GoTo 0
    FitBox = Left$(txt, lim - Len(p) - 30) & " ..." & vbCrLf & "(full text: " & p & ")"
End Function

Private Function FindLabel(ws As Worksheet, ByVal col As Long, ByVal startText As String, Optional ByVal fromRow As Long = 1) As Range
    Dim r As Long, last As Long, t As String
    last = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
    For r = fromRow To last
        t = Trim$(CStr(IIf(IsError(ws.Cells(r, col).Value), "", ws.Cells(r, col).Value)))
        If StrComp(Left$(t, Len(startText)), startText, vbTextCompare) = 0 Then Set FindLabel = ws.Cells(r, col): Exit Function
    Next r
    Err.Raise vbObjectError + 22, , ws.Name & ": label '" & startText & "' not found in column " & col & "."
End Function

Private Function LabelValue(ws As Worksheet, ByVal col As Long, ByVal startText As String, ByVal valCol As Long) As Variant
    LabelValue = ws.Cells(FindLabel(ws, col, startText).Row, valCol).Value
End Function

Private Function Pj(ByVal s As String) As String
    Dim i As Long, c As Long, o As String, tr As Variant, k As Long
    tr = Array(199, "C", 231, "c", 208, "G", 286, "G", 287, "g", 304, "I", 305, "i", 214, "O", 246, "o", 350, "S", 351, "s", 220, "U", 252, "u", 194, "A", 226, "a", 206, "I", 238, "i", 219, "U", 251, "u")
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        If c >= 32 And c <= 126 Then
            o = o & ChrW(c)
        Else
            For k = 0 To UBound(tr) Step 2
                If tr(k) = c Then o = o & tr(k + 1): Exit For
            Next k
            If k > UBound(tr) Then o = o & "?"
        End If
    Next i
    Pj = Left$(o, 80)
End Function

