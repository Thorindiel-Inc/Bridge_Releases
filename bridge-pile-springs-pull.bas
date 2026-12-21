Attribute VB_Name = "TEMEL_YAY_CEK"
Option Explicit
' ============================================================================
'  TEMEL_YAY_CEK - pulls the pile-spring inputs of the foundation workbook (8'8_GEN_..._T_...) into the hidden sheet
'  TEMEL_YAY of the main workbook, for the pile-group gate of MIDAS_KOPRU (docs/global-input/bridge-py-gate-plan.md,
'  stage S2; the layout is the TEMEL_YAY contract of section 13.2, which this module follows to the letter).
' ----------------------------------------------------------------------------
'  Source: the 8'8 file, asked in a file dialog (default = the 8'8_GEN_*.xlsm next to this workbook), opened read-only
'  and hidden in this Excel without updating links (events and calculation off, so the saved values are read), closed
'  without saving (as DEGER_CAGIRMA OpenSource). A copy already open in this Excel is used as it is and left open; the
'  stamp then holds the time of its last save, and a warning says that its unsaved edits are included.
'  Target: sheet TEMEL_YAY of this workbook, made when missing, hidden (xlSheetHidden, not very hidden: the owner may
'  look), cleared and written again on every pull, values only (texts as texts, no formula). Workbook names, replaced on
'  every pull:
'    M_TY_PY    = TEMEL_YAY row 2 (the group-number header row of the PY bands, as M_PY_GRUP in 8'8)
'    M_TY_DAMGA = the stamp rows 1320-1321 (A 'TEMEL_YAY' / 'EK-2', B the 8'8 / EK-2 full path, C its saved time, D the
'               pull time, E this tool + version); row 1321 = EK-2 since 2026-12-11a (EK-2 p-y plan stage B2)
'    M_TY_GRUP  = the group rows written (A:AL), one per T_GRUP_TABLO row with a group number, at most 20
'    M_TY_AYAK  = the pier rows written (A:E), one per labelled row of the 8'8 pier table G_AYAK_TABLOSU
'  Part 1 (rows 1-1310), since 2026-12-11a from the EK-2 workbook (owner Q7, docs/plans/ek2-py-inputs-plan.md stage B2):
'    for the k-th group of T_GRUP_TABLO the EK-2 band of the KIN_GRUP_TABLO row with Kaynak 8'8 and Kaynak grup no =
'    the group (band key in the row of EK-2 M_PY_GRUP = its No), its 11 columns as values at columns 11(k-1)+1 .. 11k,
'    the header-row cell = the 8'8 group number (so MIDAS_KOPRU reads part 1 as before). A group without an EK-2 row or
'    band: band column 0, warned. The 8'8 PY sheet is not read. Geometry check (Q6): block A D / sX / sY of each band
'    must equal the 8'8 pile diameter (first pier of the group) and T_KAZIK_ARALIK_X / _Y, else the pull stops; a band
'    without a p-y curve is not checked, only warned (since 2026-12-21f; a p-y build stops on it in MIDAS_KOPRU).
'    EK-2 = the EK2_GEN_*.xlsm next to this workbook (a dialog in the window when there is none or more than one).
'  Part 3 columns: A group, B group name (T_GRUP_TABLO column 2), C:D T_KAZIK_ADET_X / _Y, E:F T_KAZIK_ARALIK_X / _Y,
'    G T_KAZIK_BOY, H T_KAZIK_ELEMAN, I pile tip kv, J T_AG_BOYU, K T_RIJITLIK_KAZIK, L T_DOLGU_YUKSEKLIK,
'    M T_BIRIM_AGIRLIK_DOLGU, N:Y the 6 kh layer pairs (bottom depth from the pile head, kh), Z:AE the EV row and AF:AK
'    the DC row of T_YUK_KATSAYI (Servis, STR Maks, STR-4 Maks, STR Min, TKDY, H-TKDY), AL the PY band column of the
'    group (0 = none). Each 8'8 value is the cell of its name on the group's sheet row, as MIDAS_TEMEL GrpVal / GrpCell
'    read it; values are copied as they are (an empty cell stays empty), the checks of the values belong to MIDAS_KOPRU.
'    Since 2026-12-14a (EK-2 spring groups, docs/plans/ek2-spring-groups-plan.md 3.7) I and N:Y come from EK-2, no
'    longer from 8'8 T_KAZIK_UC_KV / T_ZEMIN_TABAKA: the KIN_GRUP_TABLO row of the group (Kaynak 8'8, Kaynak grup no =
'    the group), its spring group in KIN_YAY_GRUBU (INPUT V), the YAY_GRUP block of that number (M_YAY_GRUP row 2):
'    kh layers rows 6-13 (Alt column g+1, kh g+2), tip kv row 6 column g+7. A missing row, map value or block stops the
'    pull (Turkish message naming the EK-2 row); a spring group with more than 6 filled kh rows stops it too (the
'    layout has 6 pairs). A numbered T_GRUP_TABLO row without a KIN_GRUP_TABLO row stops only when a pier uses that
'    group; else its springs stay empty (listed in the summary), as its PY band.
'  Part 4 columns: A pier label (column 1, trimmed text), B T_GRUP_NO on that row (empty if none), C Temel Tip
'    (column 7, text), D pile diameter (column 11), E the pier's own pile length T_KAZIK_BOY_AYAK on that row (8'8 INPUT
'    O20:O80, beside T_GRUP_NO; since 2026-12-18a, decisions/foundations.md 'Pile length per pier'): copied as it is, an
'    empty cell stays empty (= the group's T_KAZIK_BOY, MIDAS_KOPRU decides); an 8'8 file without the name = all empty.
'  The pull stops (and writes nothing) when a name is missing, a group-row name is not on the sheet of T_GRUP_TABLO or
'  does not cover a group's row, T_YUK_KATSAYI is not 2 x 6, the 8'8 file has no group or no pier, or the pier rows
'  would reach the reserved phase-2 block (row 1400).
'  Entries: TEMEL_YAY_CEK_AC (macro window), TEMEL_YAY_CEK_RUN srcPath [, silent [, ek2Path]] (scripted; silent = no
'  dialog; ek2Path "" = the EK-2 file next to this workbook; returns 'OK' + the summary or 'FAIL: ' + the reason).
'  Not in the manifest yet (tools/bridge_py/ until the owner releases it).
' ============================================================================

Private Const SCRIPT_ID As String = "bridge-pile-springs-pull"
Private Const SCRIPT_VERSION As String = "2026-12-21f"
Private Const SCRIPT_CHANGELOG As String = "A PY band without a p-y curve no longer stops the pull on D / sX / sY (bridges with linear springs only). 2026-12-21e: Up to 16 kh layers per EK-2 spring group. Run from the project input app, the app gives the file (the Excel file window stays for every other start). 2026-12-18a: Part 4 column E: the pier's own pile length (8'8 T_KAZIK_BOY_AYAK, empty = the group's T_KAZIK_BOY; an 8'8 file without the name gives all empty); M_TY_AYAK A:E. 2026-12-14a: Pile tip kv and the kh layers (part 3 I, N:Y) from the EK-2 spring group of each 8'8 group (KIN_YAY_GRUBU -> YAY_GRUP), no longer from 8'8 T_KAZIK_UC_KV / T_ZEMIN_TABAKA; missing map or block, more than 6 kh layers, or no EK-2 row for a group a pier uses, stops the pull. 2026-12-11a: PY bands from the EK-2 workbook next to this file (KIN_GRUP_TABLO Kaynak 8'8 rows, placed at the 8'8 group order), stop when a band's D / sX / sY differ from 8'8; EK-2 stamp in row 1321."
' macro-window row(s) of this module (PANEL reads them): order|group|title|macro|sheet|text|fields[|modules]
'@TOOL 59|MIDAS modelleri|Temel yaylar\u0131 (EK-2 ve 8'8'den \u00E7ek)|TEMEL_YAY_CEK_AC||Yaylar EK-2'den: her temel grubunun yay grubundan (EK-2 INPUT 'Yay grubu', YAY_GRUP sayfas\u0131) kh tabakalar\u0131 ve kaz\u0131k ucu kv, PY sayfas\u0131ndan PY bantlar\u0131. 8'8 temel dosyas\u0131ndan grup geometrisi ve y\u00FCk katsay\u0131lar\u0131 (T_ adlar\u0131) ve ayak tablosu. Hepsi gizli TEMEL_YAY sayfas\u0131na \u00E7ekilir (dosyalar salt okunur a\u00E7\u0131l\u0131r, kaydedilmeden kapat\u0131l\u0131r); K\u00F6pr\u00FC genel modelinin kaz\u0131k grubu se\u00E7ene\u011Fi bunlar\u0131 okur. Dosyalar sorulur, varsay\u0131lan bu dosyan\u0131n yan\u0131ndaki 8'8 ve EK-2.|

Private Const MSG_TITLE As String = "TEMEL_YAY_CEK"
Private Const SH_TY As String = "TEMEL_YAY"
Private Const SRC_PATTERN As String = "8'8_GEN_*.xlsm"
Private Const EK2_PATTERN As String = "EK2_GEN_*.xlsm"
Private Const N_EK2_TAB As String = "KIN_GRUP_TABLO"   ' EK-2: No, Grup adi, Not, Kaynak, Kaynak grup no, Kinematik
Private Const EK2_SRC As String = "8'8"
Private Const PY_BW As Long = 11               ' band width (PY_SAYFA BW)
Private Const PY_A0 As Long = 4                ' block A: D / sX / sY in row A0+1, band columns +1 / +3 / +5 (EK2_PY)
Private Const GEO_TOL As Double = 0.0000005
' ---- EK-2 spring groups (EK2_YAY 2026-12-14a, plan 3.7) ----
Private Const N_EK2_MAP As String = "KIN_YAY_GRUBU"    ' INPUT V20:V43, same rows as KIN_GRUP_TABLO
Private Const N_EK2_KEY As String = "M_YAY_GRUP"       ' YAY_GRUP row 2: spring group number at the block's first column
Private Const YG_R1 As Long = 6                ' kh layer rows 6 .. 13 (Alt in block column +1, kh in +2)
Private Const YG_NKH As Long = 16              ' layers 9 .. 16: same rows, Alt in block column +9, kh in +10
Private Const YG_KV_ROW As Long = 6            ' pile tip kv: row 6, block column +7
Private Const YG_KV_COL As Long = 7
Private Const FD_PICKER As Long = 3            ' msoFileDialogFilePicker
' ---- TEMEL_YAY layout: the rows of the contract (bridge-py-gate-plan.md 13.2); the sheet's own layout, not inputs ----
Private Const ROW_PY_LAST As Long = 1310       ' part 1 = rows 1 .. this
Private Const ROW_PY_HDR As Long = 2           ' group-number header row of the bands (PY_SAYFA R_HDR) = M_TY_PY
Private Const ROW_STAMP As Long = 1320         ' part 2 = M_TY_DAMGA (columns 1-5): 8'8 row, EK-2 the next (1321)
Private Const NCOL_STAMP As Long = 5
Private Const ROW_G_HDR As Long = 1322         ' part 3 header
Private Const ROW_G0 As Long = 1323            ' part 3 first data row
Private Const MAX_GROUPS As Long = 20
Private Const NCOL_G As Long = 58              ' part 3 columns A .. BF
Private Const ROW_A_HDR As Long = 1346         ' part 4 header
Private Const ROW_A0 As Long = 1347            ' part 4 first data row
Private Const NCOL_A As Long = 5               ' part 4 columns A .. E
Private Const ROW_PHASE2 As Long = 1400        ' reserved phase-2 block (section 12), not written
' ---- part 3 column numbers ----
Private Const GC_NAME As Long = 2
Private Const GC_ROW0 As Long = 3              ' C .. L = the names of GRP_NAMES in this order
Private Const GC_GAMMA As Long = 13            ' M
Private Const GC_LAY0 As Long = 14             ' N .. Y
Private Const N_PAIRS As Long = 6
Private Const GC_LAY7 As Long = 39             ' AM .. BF: layers 7 .. 16
Private Const GC_EV0 As Long = 26              ' Z .. AE
Private Const GC_DC0 As Long = 32              ' AF .. AK
Private Const GC_BAND As Long = 38             ' AL
Private Const N_CLASS As Long = 6
' ---- 8'8 names ----
Private Const N_PY As String = "M_PY_GRUP"
Private Const N_GTAB As String = "T_GRUP_TABLO"
Private Const N_GROUP As String = "T_GRUP_NO"
Private Const N_PLEN As String = "T_KAZIK_BOY_AYAK"   ' per-pier pile length beside T_GRUP_NO (optional name)
Private Const N_PIERS As String = "G_AYAK_TABLOSU"
Private Const N_FAC As String = "T_YUK_KATSAYI"
Private Const N_GAMMA As String = "T_BIRIM_AGIRLIK_DOLGU"
' "-" = column I, the pile tip kv, filled from EK-2 (8'8 T_KAZIK_UC_KV is no longer read since 2026-12-14a)
Private Const GRP_NAMES As String = "T_KAZIK_ADET_X,T_KAZIK_ADET_Y,T_KAZIK_ARALIK_X,T_KAZIK_ARALIK_Y,T_KAZIK_BOY,T_KAZIK_ELEMAN,-,T_AG_BOYU,T_RIJITLIK_KAZIK,T_DOLGU_YUKSEKLIK"
Private Const GC_KV As Long = 9                ' I
Private Const COL_LABEL As Long = 1
Private Const COL_TYPE As Long = 7
Private Const COL_PD As Long = 11
' ---- names written here ----
Private Const M_TY_PY As String = "M_TY_PY"
Private Const M_TY_DAMGA As String = "M_TY_DAMGA"
Private Const M_TY_GRUP As String = "M_TY_GRUP"
Private Const M_TY_AYAK As String = "M_TY_AYAK"
' ---- PY band layout (copies of tools/foundation_build/PY_SAYFA.bas), for the summary only ----
Private Const PY_B0 As Long = 15
Private Const PY_CR As Long = 28
Private Const PY_NC As Long = 40
Private Const PY_NPT As Long = 25
Private Const PY_C0 As Long = 1137
Private Const PY_LR As Long = 15
Private Const PY_NL As Long = 10
Private Const PY_NTZ As Long = 12
Private Const PY_D0 As Long = 1289
Private Const PY_NQZ As Long = 12

Private warnTxt As String

' ============================================================================
'  entries
' ============================================================================
' macro window (PANEL row above) or Alt+F8: asks the 8'8 file, pulls, reports in the window log / a message box
Public Sub TEMEL_YAY_CEK_AC()
    Dim p As String, e As String, rep As String, ok As Boolean
    p = PickSource()
    If p = "" Then Exit Sub
    e = PickEk2()
    If e = "" Then Exit Sub
    rep = Pull(p, e, False, ok)
    If ok Then
        UiMsg rep, IIf(warnTxt <> "", vbExclamation, vbInformation), MSG_TITLE
    Else
        UiMsg "Stopped: " & rep, vbCritical, MSG_TITLE
    End If
End Sub

' scripted (tests): srcPath = the 8'8 file (a copy); silent = no dialog of any kind. Returns "OK" + vbLf + the summary,
' or "FAIL: " + the reason (it says whether TEMEL_YAY was left unchanged or was being written)
Public Function TEMEL_YAY_CEK_RUN(ByVal srcPath As String, Optional ByVal silent As Boolean = True, Optional ByVal ek2Path As String = "") As String
    Dim rep As String, ok As Boolean
    If Len(Trim$(srcPath)) = 0 And Not silent Then srcPath = PickSource()
    If Len(Trim$(ek2Path)) = 0 Then
        If silent Then ek2Path = Ek2NextTo() Else ek2Path = PickEk2()
    End If
    rep = Pull(srcPath, ek2Path, silent, ok)
    If ok Then
        TEMEL_YAY_CEK_RUN = "OK" & vbLf & rep
    Else
        TEMEL_YAY_CEK_RUN = "FAIL: " & rep
    End If
    If Not silent Then
        If ok Then
            UiMsg rep, IIf(warnTxt <> "", vbExclamation, vbInformation), MSG_TITLE
        Else
            UiMsg "Stopped: " & rep, vbCritical, MSG_TITLE
        End If
    End If
End Function

' ============================================================================
'  the pull: read everything from the source first, close it, then write the sheet and the names
' ============================================================================
Private Function Pull(ByVal srcPath As String, ByVal ek2Path As String, ByVal silent As Boolean, ByRef ok As Boolean) As String
    Dim wbS As Workbook, opened As Boolean, busy As Boolean, srcName As String, srcFull As String
    Dim wbE As Workbook, openedE As Boolean, ek2Full As String, ek2Saved As Date, ek2Txt As String
    Dim calcMode As XlCalculation, scrUpd As Boolean, evts As Boolean, alerts As Boolean
    Dim prevWb As Workbook, prevSh As Object
    Dim savedT As Date, pullT As Date
    Dim pyV As Variant, pyCols As Long, pyShName As String
    Dim gOut() As Variant, nG As Long, bandTxt As String, sprTxt As String
    Dim aOut() As Variant, nA As Long, nAgrp As Long, nAlen As Long
    Dim ws As Worksheet, made As Boolean, st() As Variant, hdr As Variant, rep As String, writing As Boolean

    On Error GoTo Fail
    ok = False: warnTxt = ""
    srcPath = Trim$(srcPath)
    If srcPath = "" Then Err.Raise vbObjectError + 1, , "No 8'8 file given."
    If StrComp(srcPath, ThisWorkbook.FullName, vbTextCompare) = 0 Then Err.Raise vbObjectError + 2, , "That is this workbook itself; choose the 8'8 foundation workbook."
    ek2Path = Trim$(ek2Path)
    If ek2Path = "" Then Err.Raise vbObjectError + 3, , "No EK-2 file given (the springs are read from its YAY_GRUP sheet, the p-y bands from its PY sheet): put the one " & EK2_PATTERN & " next to this workbook or choose it."
    If StrComp(ek2Path, ThisWorkbook.FullName, vbTextCompare) = 0 Or StrComp(ek2Path, srcPath, vbTextCompare) = 0 Then Err.Raise vbObjectError + 3, , "The EK-2 file must be the EK-2 workbook, not this one or the 8'8 file."

    On Error Resume Next
    Set prevWb = ActiveWorkbook
    Set prevSh = ActiveSheet
    On Error GoTo Fail
    calcMode = Application.Calculation
    scrUpd = Application.ScreenUpdating
    evts = Application.EnableEvents
    alerts = Application.DisplayAlerts
    busy = True
    Application.ScreenUpdating = False
    Application.EnableEvents = False        ' no Workbook_Open of the source
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual   ' the source keeps its saved values

    If Not silent Then UiProgress 5, U("8'8 a\u00E7\u0131l\u0131yor")
    Set wbS = OpenSource(srcPath, opened)
    srcName = wbS.Name: srcFull = wbS.FullName
    savedT = SavedTime(srcFull)

    If Not silent Then UiProgress 20, U("EK-2 a\u00E7\u0131l\u0131yor")
    Set wbE = OpenSource(ek2Path, openedE)
    ek2Full = wbE.FullName
    ek2Saved = SavedTime(ek2Full)

    If Not silent Then UiProgress 30, "8'8 / EK-2 okunuyor"
    ReadPY wbE, wbS, pyV, pyCols, pyShName, ek2Txt
    ReadGroups wbS, pyV, pyCols, gOut, nG, bandTxt
    ReadPiers wbS, aOut, nA, nAgrp, nAlen
    ReadSprings wbE, gOut, nG, aOut, nA, sprTxt
    GeoCheck pyV, gOut, nG, aOut, nA, wbE.Name

    If opened Then opened = False: wbS.Close SaveChanges:=False
    Set wbS = Nothing
    If openedE Then openedE = False: wbE.Close SaveChanges:=False
    Set wbE = Nothing

    ' ---- write ----
    If Not silent Then UiProgress 60, U("TEMEL_YAY yaz\u0131l\u0131yor")
    pullT = Now
    writing = True
    Set ws = TargetSheet(made)
    ws.Cells.Clear
    ' part 1
    If pyCols > 0 Then
        ws.Range(ws.Cells(1, 1), ws.Cells(ROW_PY_LAST, pyCols)).Value = Textified(pyV)
    End If
    ' part 2
    ReDim st(1 To 2, 1 To NCOL_STAMP)
    st(1, 1) = SH_TY: st(1, 2) = srcFull: st(1, 3) = savedT: st(1, 4) = pullT: st(1, 5) = MSG_TITLE & " " & SCRIPT_VERSION
    st(2, 1) = "EK-2": st(2, 2) = ek2Full: st(2, 3) = ek2Saved: st(2, 4) = pullT: st(2, 5) = MSG_TITLE & " " & SCRIPT_VERSION
    ws.Range(ws.Cells(ROW_STAMP, 1), ws.Cells(ROW_STAMP + 1, NCOL_STAMP)).Value = Textified(st)
    ws.Range(ws.Cells(ROW_STAMP, 3), ws.Cells(ROW_STAMP + 1, 4)).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    ' part 3
    hdr = HeaderRow(U("Grup|Grup ad\u0131|nPx|nPy|sPx (m)|sPy (m)|Kaz\u0131k boyu (m)|Eleman boyu (m)|U\u00E7 kv|Temel a\u011F boyu (m)|Kaz\u0131k EQ katsay\u0131s\u0131|" & _
        "Dolgu y\u00FCksekli\u011Fi (m)|Dolgu birim a\u011F\u0131rl\u0131\u011F\u0131 (kN/m3)|" & _
        "Tabaka 1 alt (m)|Tabaka 1 kh|Tabaka 2 alt (m)|Tabaka 2 kh|Tabaka 3 alt (m)|Tabaka 3 kh|Tabaka 4 alt (m)|Tabaka 4 kh|Tabaka 5 alt (m)|Tabaka 5 kh|Tabaka 6 alt (m)|Tabaka 6 kh|" & _
        "EV Servis|EV STR Maks|EV STR-4 Maks|EV STR Min|EV TKDY|EV H-TKDY|DC Servis|DC STR Maks|DC STR-4 Maks|DC STR Min|DC TKDY|DC H-TKDY|PY bant s\u00FCtunu") & LayHdr(), NCOL_G)
    ws.Range(ws.Cells(ROW_G_HDR, 1), ws.Cells(ROW_G_HDR, NCOL_G)).Value = hdr
    ws.Range(ws.Cells(ROW_G_HDR, 1), ws.Cells(ROW_G_HDR, NCOL_G)).Font.Bold = True
    ws.Range(ws.Cells(ROW_G0, 1), ws.Cells(ROW_G0 + nG - 1, NCOL_G)).Value = Textified(gOut)
    ' part 4
    hdr = HeaderRow(U("Ayak|Temel grubu|Temel tipi|Kaz\u0131k \u00E7ap\u0131 D (m)|Ayak kaz\u0131k boyu (m)"), NCOL_A)
    ws.Range(ws.Cells(ROW_A_HDR, 1), ws.Cells(ROW_A_HDR, NCOL_A)).Value = hdr
    ws.Range(ws.Cells(ROW_A_HDR, 1), ws.Cells(ROW_A_HDR, NCOL_A)).Font.Bold = True
    ws.Range(ws.Cells(ROW_A0, 1), ws.Cells(ROW_A0 + nA - 1, NCOL_A)).Value = Textified(aOut)
    ' names (workbook level, replaced)
    SetName M_TY_PY, ws.Rows(ROW_PY_HDR)
    SetName M_TY_DAMGA, ws.Range(ws.Cells(ROW_STAMP, 1), ws.Cells(ROW_STAMP + 1, NCOL_STAMP))
    SetName M_TY_GRUP, ws.Range(ws.Cells(ROW_G0, 1), ws.Cells(ROW_G0 + nG - 1, NCOL_G))
    SetName M_TY_AYAK, ws.Range(ws.Cells(ROW_A0, 1), ws.Cells(ROW_A0 + nA - 1, NCOL_A))
    If ws.Visible <> xlSheetHidden Then ws.Visible = xlSheetHidden
    If Not silent Then UiProgress 100, "Tamam"

    rep = "TEMEL_YAY " & IIf(made, "made and written", "written again") & " from " & srcName & vbLf & _
        "  stamp: saved " & Format$(savedT, "yyyy-mm-dd hh:nn:ss") & ", pulled " & Format$(pullT, "yyyy-mm-dd hh:nn:ss") & ", " & MSG_TITLE & " " & SCRIPT_VERSION & vbLf & _
        "  EK-2: " & Mid$(ek2Full, InStrRev(ek2Full, "\") + 1) & ", saved " & Format$(ek2Saved, "yyyy-mm-dd hh:nn:ss") & ek2Txt & vbLf & _
        "  groups written: " & nG & " (rows " & ROW_G0 & "-" & ROW_G0 + nG - 1 & ")" & vbLf & _
        "  springs (tip kv, kh layers) from EK-2 YAY_GRUP:" & sprTxt & vbLf & _
        "  PY bands" & IIf(pyCols > 0, " (EK-2 sheet " & pyShName & ", written at columns 1-" & pyCols & ")", " (none)") & ":" & bandTxt & vbLf & _
        "  piers written: " & nA & " (rows " & ROW_A0 & "-" & ROW_A0 + nA - 1 & "), " & nAgrp & " with a foundation group, " & nAlen & " with their own pile length (" & N_PLEN & ")"
    If warnTxt <> "" Then rep = rep & vbLf & "Warnings:" & warnTxt
    Pull = rep
    ok = True
CleanUp:
    On Error Resume Next
    If opened Then opened = False: wbS.Close SaveChanges:=False
    If openedE Then openedE = False: wbE.Close SaveChanges:=False
    If busy Then
        Application.Calculation = calcMode
        Application.EnableEvents = evts
        Application.DisplayAlerts = alerts
        Application.ScreenUpdating = scrUpd
    End If
    If Not prevWb Is Nothing Then prevWb.Activate
    If Not prevSh Is Nothing Then prevSh.Activate
    Err.Clear
    On Error GoTo 0
    Exit Function
Fail:
    Pull = Err.Description
    If Len(Pull) = 0 Then Pull = "error " & Err.Number
    If writing Then
        Pull = Pull & " (TEMEL_YAY was being written and may be incomplete: pull again.)"
    Else
        Pull = Pull & " (TEMEL_YAY not changed.)"
    End If
    ok = False
    Resume CleanUp
End Function

' ============================================================================
'  reading the source
' ============================================================================
' part 1 from EK-2 (stage B2): the band of each 8'8 group (T_GRUP_TABLO order, at most MAX_GROUPS) at columns
' 11(k-1)+1 .., header cell = the 8'8 group number; a group without an EK-2 row or band stays empty (band column 0)
Private Sub ReadPY(wbE As Workbook, wbS As Workbook, ByRef pyV As Variant, ByRef pyCols As Long, ByRef pyShName As String, ByRef ek2Txt As String)
    Dim nm As Name, hdr As Range, ws As Worksheet, eV As Variant, eCols As Long, tb As Variant, gv As Variant
    Dim out() As Variant, gList() As Double, nG As Long, i As Long, k As Long, j As Long, r As Long, c As Long, c0 As Long, eNo As Long, nHit As Long, v As Variant
    pyCols = 0: pyShName = "": pyV = Empty: ek2Txt = ""
    Set nm = WbName(wbE, N_PY)
    If nm Is Nothing Then Err.Raise vbObjectError + 10, , wbE.Name & " has no PY sheet (workbook name " & N_PY & "): choose the EK-2 workbook with the p-y bands."
    On Error Resume Next
    Set hdr = nm.RefersToRange
    On Error GoTo 0
    If hdr Is Nothing Then Err.Raise vbObjectError + 10, , "The name " & N_PY & " of " & wbE.Name & " does not point at cells (#REF?)."
    If hdr.Row <> ROW_PY_HDR Then Err.Raise vbObjectError + 11, , N_PY & " of " & wbE.Name & " points at row " & hdr.Row & "; the PY layout (PY_SAYFA) has the group numbers in row " & ROW_PY_HDR & "."
    Set ws = hdr.Worksheet
    pyShName = ws.Name
    eCols = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If eCols < 1 Then eCols = 1
    eCols = eCols + PY_BW                    ' the last band's spacer column is empty, so read past the used range
    eV = ws.Range(ws.Cells(1, 1), ws.Cells(ROW_PY_LAST, eCols)).Value
    tb = Arr2(SrcRange(wbE, N_EK2_TAB))
    If UBound(tb, 2) < 5 Then Err.Raise vbObjectError + 12, , N_EK2_TAB & " of " & wbE.Name & " has no Kaynak / Kaynak grup no columns: install the EK-2 PY stage first."
    gv = Arr2(SrcRange(wbS, N_GTAB))
    ReDim gList(1 To MAX_GROUPS)
    For i = 1 To UBound(gv, 1)
        If IsNum(gv(i, 1)) And nG < MAX_GROUPS Then nG = nG + 1: gList(nG) = CDbl(gv(i, 1))
    Next i
    If nG = 0 Then Exit Sub
    pyCols = PY_BW * nG
    ReDim out(1 To ROW_PY_LAST, 1 To pyCols)
    For k = 1 To nG
        c0 = 1 + PY_BW * (k - 1)
        nHit = 0: eNo = 0
        For i = 1 To UBound(tb, 1)
            If StrComp(CellTxt(tb(i, 4)), EK2_SRC, vbTextCompare) = 0 And IsNum(tb(i, 5)) And IsNum(tb(i, 1)) Then
                If CDbl(tb(i, 5)) = gList(k) Then nHit = nHit + 1: eNo = CLng(tb(i, 1))
            End If
        Next i
        If nHit > 1 Then Err.Raise vbObjectError + 13, , N_EK2_TAB & " of " & wbE.Name & " holds Kaynak " & EK2_SRC & " group " & JNum(gList(k)) & " in more than one row."
        c = 0
        If nHit = 1 Then
            For j = 1 To eCols
                v = eV(ROW_PY_HDR, j)
                If IsNum(v) Then
                    If CDbl(v) = eNo Then c = j: Exit For
                End If
            Next j
        End If
        If nHit = 0 Then
            ek2Txt = ek2Txt & vbLf & "    group " & JNum(gList(k)) & ": no EK-2 row"
        ElseIf c = 0 Then
            AddWarn "EK-2 No " & eNo & " (8'8 group " & JNum(gList(k)) & ") has no band in " & pyShName & " row " & ROW_PY_HDR & ": no PY band."
            ek2Txt = ek2Txt & vbLf & "    group " & JNum(gList(k)) & ": EK-2 No " & eNo & ", no band"
        Else
            If c + PY_BW - 1 > eCols Then Err.Raise vbObjectError + 14, , "The EK-2 band of No " & eNo & " (column " & c & ") is cut off at column " & eCols & "."
            For r = 1 To ROW_PY_LAST
                For j = 0 To PY_BW - 1
                    out(r, c0 + j) = eV(r, c + j)
                Next j
            Next r
            out(ROW_PY_HDR, c0) = gList(k)
            ek2Txt = ek2Txt & vbLf & "    group " & JNum(gList(k)) & " <- EK-2 No " & eNo & " (column " & c & ")"
        End If
    Next k
    pyV = out
End Sub

' owner Q6: block A D / sX / sY of every band = the 8'8 pile diameter (first pier of the group) and T_KAZIK_ARALIK_X / _Y
Private Sub GeoCheck(pyV As Variant, gOut() As Variant, ByVal nG As Long, aOut() As Variant, ByVal nA As Long, ByVal ek2Name As String)
    Dim k As Long, i As Long, bc As Long, m As Long, mine(0 To 2) As Double, x As Double, v As Variant, lab As Variant, diff As String, one As String, skipped As String
    lab = Array("D", "sX", "sY")
    For k = 1 To nG
        bc = CLng(gOut(k, GC_BAND))
        If bc > 0 Then
            mine(0) = 0
            For i = 1 To nA
                If IsNum(aOut(i, 2)) Then
                    If CDbl(aOut(i, 2)) = CDbl(gOut(k, 1)) Then
                        If IsNum(aOut(i, 4)) Then mine(0) = CDbl(aOut(i, 4))
                        Exit For
                    End If
                End If
            Next i
            mine(1) = 0: mine(2) = 0
            If IsNum(gOut(k, GC_ROW0 + 2)) Then mine(1) = CDbl(gOut(k, GC_ROW0 + 2))
            If IsNum(gOut(k, GC_ROW0 + 3)) Then mine(2) = CDbl(gOut(k, GC_ROW0 + 3))
            one = ""
            For m = 0 To 2
                v = pyV(PY_A0 + 1, bc + 1 + 2 * m)
                If IsNum(v) Then x = CDbl(v) Else If CellTxt(v) = "" And Not IsError(v) Then x = 0 Else x = -1
                If x < 0 Or Abs(x - mine(m)) > GEO_TOL Then one = one & IIf(one = "", "", ", ") & lab(m) & " " & IIf(x < 0, "'" & CellTxt(v) & "'", JNum(x)) & " (8'8 " & JNum(mine(m)) & ")"
            Next m
            If one <> "" And Not BandHasPy(pyV, bc) Then
                skipped = skipped & IIf(skipped = "", "", ", ") & JNum(CDbl(gOut(k, 1))): one = ""
            End If
            If one <> "" Then diff = diff & IIf(diff = "", "", "; ") & "group " & JNum(CDbl(gOut(k, 1))) & ": " & one
        End If
    Next k
    If skipped <> "" Then AddWarn "PY band without a p-y curve, its D / sX / sY not checked: group(s) " & skipped & ". Lineer kh does not need the band; Yay tipi p-y will stop on it."
    If diff <> "" Then Err.Raise vbObjectError + 15, , "EK-2 (" & ek2Name & ") band geometry differs from 8'8: " & diff & ". Run 'Geometriyi kaynaktan cek' in EK-2, save it and pull again."
End Sub

' part 3: one row per T_GRUP_TABLO row with a group number (at most 20); bandTxt = one summary line per group
Private Sub ReadGroups(wb As Workbook, pyV As Variant, ByVal pyCols As Long, ByRef gOut() As Variant, ByRef nG As Long, ByRef bandTxt As String)
    Dim g As Range, gv As Variant, i As Long, k As Long, j As Long, v As Variant, nms As Variant
    Dim gRow() As Long, gNo() As Double, fac As Range, gam As Variant, bc As Long
    Set g = SrcRange(wb, N_GTAB)
    gv = Arr2(g)
    ReDim gRow(1 To MAX_GROUPS): ReDim gNo(1 To MAX_GROUPS)
    nG = 0
    For i = 1 To UBound(gv, 1)
        v = gv(i, 1)
        If IsNum(v) Then
            If nG = MAX_GROUPS Then
                AddWarn N_GTAB & " holds more than " & MAX_GROUPS & " groups: only the first " & MAX_GROUPS & " are written."
                Exit For
            End If
            nG = nG + 1
            gRow(nG) = i: gNo(nG) = CDbl(v)
        End If
    Next i
    If nG = 0 Then Err.Raise vbObjectError + 20, , N_GTAB & " of " & wb.Name & " holds no group number (column 1)."
    ' names read once; single-cell and table names (tip kv and kh layers: ReadSprings, from EK-2)
    Set fac = SrcRange(wb, N_FAC)
    If fac.Rows.Count <> 2 Or fac.Columns.Count <> N_CLASS Then Err.Raise vbObjectError + 21, , N_FAC & " of " & wb.Name & " must be 2 rows (DC, EV) x 6 columns (Servis, STR Maks, STR-4 Maks, STR Min, TKDY, H-TKDY)."
    gam = SrcRange(wb, N_GAMMA).Cells(1, 1).Value
    nms = Split(GRP_NAMES, ",")
    ReDim gOut(1 To nG, 1 To NCOL_G)
    bandTxt = ""
    For k = 1 To nG
        gOut(k, 1) = gNo(k)
        If UBound(gv, 2) >= GC_NAME Then gOut(k, GC_NAME) = CellTxt(gv(gRow(k), GC_NAME)) Else gOut(k, GC_NAME) = ""
        For j = 0 To UBound(nms)
            If CStr(nms(j)) = "-" Then
                gOut(k, GC_ROW0 + j) = Empty          ' from EK-2 (ReadSprings)
            Else
                gOut(k, GC_ROW0 + j) = GrpCellV(wb, g, gRow(k), gNo(k), CStr(nms(j)), 1)
            End If
        Next j
        gOut(k, GC_GAMMA) = gam
        For j = 1 To 2 * N_PAIRS
            gOut(k, GC_LAY0 + j - 1) = Empty          ' from EK-2 (ReadSprings)
        Next j
        For j = 1 To N_CLASS
            gOut(k, GC_EV0 + j - 1) = fac.Cells(2, j).Value
            gOut(k, GC_DC0 + j - 1) = fac.Cells(1, j).Value
        Next j
        bc = BandColumn(pyV, pyCols, gNo(k))
        gOut(k, GC_BAND) = bc
        bandTxt = bandTxt & vbLf & "    group " & JNum(gNo(k)) & ": " & BandInfo(pyV, pyCols, bc)
    Next k
End Sub

' part 3 I and N:Y from EK-2 (2026-12-14a, plan 3.7): the spring group of each 8'8 group; layers 7 .. 16 in AM:BF.
' A group without a KIN_GRUP_TABLO row stops only when a pier of the 8'8 pier table uses it; else its springs stay
' empty (the numbered spare rows of T_GRUP_TABLO, as the PY band of such a group)
Private Sub ReadSprings(wbE As Workbook, gOut() As Variant, ByVal nG As Long, aOut() As Variant, ByVal nA As Long, ByRef sprTxt As String)
    Dim k As Long, n As Long, i As Long, kh As Variant, kv As Variant, nLay As Long, txt As String, who As String, used As Boolean
    sprTxt = ""
    For k = 1 To nG
        who = "8'8 " & U("grup ") & JNum(CDbl(gOut(k, 1)))
        used = False
        For i = 1 To nA
            If IsNum(aOut(i, 2)) Then
                If CDbl(aOut(i, 2)) = CDbl(gOut(k, 1)) Then used = True: Exit For
            End If
        Next i
        Ek2Spring wbE, EK2_SRC, CDbl(gOut(k, 1)), who, kh, kv, nLay, txt, Not used
        If nLay < 0 Then
            sprTxt = sprTxt & vbLf & "    group " & JNum(CDbl(gOut(k, 1))) & ": no EK-2 row, no pier uses it: springs empty"
            GoTo NextK
        End If
        gOut(k, GC_KV) = kv
        For n = 1 To N_PAIRS
            gOut(k, GC_LAY0 + 2 * (n - 1)) = kh(n, 1)
            gOut(k, GC_LAY0 + 2 * (n - 1) + 1) = kh(n, 2)
        Next n
        For n = N_PAIRS + 1 To YG_NKH
            gOut(k, GC_LAY7 + 2 * (n - N_PAIRS - 1)) = kh(n, 1)
            gOut(k, GC_LAY7 + 2 * (n - N_PAIRS - 1) + 1) = kh(n, 2)
        Next n
        sprTxt = sprTxt & vbLf & "    group " & JNum(CDbl(gOut(k, 1))) & " <- " & txt & ", " & nLay & " kh layer(s)"
NextK:
    Next k
End Sub

' the EK-2 springs of one foundation (plan 3.7): the KIN_GRUP_TABLO row with Kaynak src (and Kaynak grup no grp when
' grp > 0), its spring group in KIN_YAY_GRUBU, the YAY_GRUP block of that number (M_YAY_GRUP row 2). kh(1..8, 1..2) =
' Alt / kh of rows 6-13, kv = the tip kv, nLay = the last filled kh row, txt = 'EK-2 No n, yay grubu g (YAY_GRUP column c)'.
' A missing row, map value or block stops with a Turkish message naming the EK-2 row; missingOk = no row gives nLay -1
' (kh / kv empty) instead of a stop.
Private Sub Ek2Spring(wbE As Workbook, ByVal src As String, ByVal grp As Double, ByVal who As String, ByRef kh As Variant, ByRef kv As Variant, ByRef nLay As Long, ByRef txt As String, Optional ByVal missingOk As Boolean = False)
    Dim tR As Range, tb As Variant, mR As Range, kR As Range, ws As Worksheet, nm As Name
    Dim i As Long, hit As Long, nHit As Long, rowE As Long, mi As Long, mv As Variant, sg As Double, c As Long, lastC As Long, j As Long, n As Long
    Dim v As Variant, blk As Variant, a() As Variant, rowTxt As String
    Set tR = SrcRange(wbE, N_EK2_TAB)
    tb = Arr2(tR)
    For i = 1 To UBound(tb, 1)
        If StrComp(CellTxt(tb(i, 4)), src, vbTextCompare) = 0 And IsNum(tb(i, 1)) Then
            If grp <= 0 Then
                nHit = nHit + 1: hit = i
            ElseIf IsNum(tb(i, 5)) Then
                If CDbl(tb(i, 5)) = grp Then nHit = nHit + 1: hit = i
            End If
        End If
    Next i
    If nHit = 0 And missingOk Then
        nLay = -1: kh = Empty: kv = Empty: txt = "no EK-2 row"
        Exit Sub
    End If
    If nHit = 0 Then Err.Raise vbObjectError + 80, , who & ": EK-2 (" & wbE.Name & U(") ") & N_EK2_TAB & U("'da Kaynak ") & src & _
        IIf(grp > 0, U(", Kaynak grup no ") & JNum(grp), "") & U(" olan sat\u0131r yok: yaylar\u0131 EK-2'den okunamaz. EK-2 INPUT grup tablosuna bu sat\u0131r\u0131 ekleyin.")
    If nHit > 1 Then Err.Raise vbObjectError + 81, , who & ": EK-2 " & N_EK2_TAB & U("'da Kaynak ") & src & _
        IIf(grp > 0, U(", Kaynak grup no ") & JNum(grp), "") & U(" birden \u00E7ok sat\u0131rda var.")
    rowE = tR.Row + hit - 1
    rowTxt = "EK-2 INPUT " & U("sat\u0131r ") & rowE & " (No " & JNum(CDbl(tb(hit, 1))) & IIf(CellTxt(tb(hit, 2)) <> "", ", " & CellTxt(tb(hit, 2)), "") & ")"
    ' spring group of the row
    Set nm = WbName(wbE, N_EK2_MAP)
    If nm Is Nothing Then Err.Raise vbObjectError + 82, , who & ": EK-2 (" & wbE.Name & U(") 'Yay grubu' s\u00FCtunu yok (ad ") & N_EK2_MAP & _
        U("): EK-2'ye EK2_YAY kurulup 'Yay gruplar\u0131n\u0131 g\u00FCncelle' \u00E7al\u0131\u015Ft\u0131r\u0131lmal\u0131.")
    On Error Resume Next
    Set mR = nm.RefersToRange
    On Error GoTo 0
    If mR Is Nothing Then Err.Raise vbObjectError + 82, , who & ": EK-2 " & U("ad\u0131 ") & N_EK2_MAP & U(" h\u00FCcre g\u00F6stermiyor (#REF?).")
    mi = rowE - mR.Row + 1
    If mi < 1 Or mi > mR.Rows.Count Then Err.Raise vbObjectError + 83, , who & ": " & rowTxt & U(" ") & N_EK2_MAP & U(" ad\u0131n\u0131n kapsad\u0131\u011F\u0131 sat\u0131rlar\u0131n d\u0131\u015F\u0131nda.")
    mv = mR.Cells(mi, 1).Value
    If Not IsNum(mv) Then
        sg = 0
    ElseIf CDbl(mv) <> Int(CDbl(mv)) Then
        sg = 0
    Else
        sg = CDbl(mv)
    End If
    If sg < 1 Then Err.Raise vbObjectError + 84, , who & ": " & rowTxt & U(": 'Yay grubu' (") & mR.Worksheet.Name & "!" & mR.Cells(mi, 1).Address(False, False) & _
        U(") bo\u015F ya da ge\u00E7ersiz ('") & CellTxt(mv) & U("'): 1 veya daha b\u00FCy\u00FCk bir tam say\u0131 girin.")
    ' block of the spring group
    Set nm = WbName(wbE, N_EK2_KEY)
    If nm Is Nothing Then Err.Raise vbObjectError + 85, , who & ": EK-2 (" & wbE.Name & U(") YAY_GRUP sayfas\u0131 yok (ad ") & N_EK2_KEY & _
        U("): EK-2'de 'Yay gruplar\u0131n\u0131 g\u00FCncelle' \u00E7al\u0131\u015Ft\u0131r\u0131n.")
    On Error Resume Next
    Set kR = nm.RefersToRange
    On Error GoTo 0
    If kR Is Nothing Then Err.Raise vbObjectError + 85, , who & ": EK-2 " & U("ad\u0131 ") & N_EK2_KEY & U(" h\u00FCcre g\u00F6stermiyor (#REF?).")
    Set ws = kR.Worksheet
    lastC = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If lastC < 1 Then lastC = 1
    blk = ws.Range(ws.Cells(kR.Row, 1), ws.Cells(kR.Row, lastC + 1)).Value
    c = 0
    For j = 1 To lastC + 1
        v = blk(1, j)
        If IsNum(v) Then
            If CDbl(v) = sg Then
                If c > 0 Then Err.Raise vbObjectError + 86, , who & ": EK-2 " & ws.Name & U(" sat\u0131r ") & kR.Row & U(" yay grubu ") & JNum(sg) & U("'i iki kez tutuyor (s\u00FCtun ") & c & U(" ve ") & j & ")."
                c = j
            End If
        End If
    Next j
    If c = 0 Then Err.Raise vbObjectError + 87, , who & ": " & rowTxt & U(" yay grubu ") & JNum(sg) & U(" diyor ama EK-2 ") & ws.Name & U(" sayfas\u0131nda bu grubun blo\u011Fu yok (sat\u0131r ") & kR.Row & _
        U("): EK-2'de 'Yay gruplar\u0131n\u0131 g\u00FCncelle' \u00E7al\u0131\u015Ft\u0131r\u0131n ya da yay grubunu d\u00FCzeltin.")
    blk = ws.Range(ws.Cells(1, c), ws.Cells(YG_R1 + 7, c + 10)).Value
    ReDim a(1 To YG_NKH, 1 To 2)
    nLay = 0
    For n = 1 To YG_NKH
        a(n, 1) = blk(YG_R1 + (n - 1) Mod 8, 2 + 8 * ((n - 1) \ 8))
        a(n, 2) = blk(YG_R1 + (n - 1) Mod 8, 3 + 8 * ((n - 1) \ 8))
        If Filled(a(n, 1)) Or Filled(a(n, 2)) Then nLay = n
    Next n
    kh = a
    kv = blk(YG_KV_ROW, 1 + YG_KV_COL)
    txt = "EK-2 No " & JNum(CDbl(tb(hit, 1))) & ", " & U("yay grubu ") & JNum(sg) & " (" & ws.Name & " column " & c & ")"
End Sub

' part 3 headers of layers 7 .. 16
Private Function LayHdr() As String
    Dim n As Long
    For n = N_PAIRS + 1 To YG_NKH
        LayHdr = LayHdr & "|Tabaka " & n & " alt (m)|Tabaka " & n & " kh"
    Next n
End Function

' part 4: one row per labelled row of the pier table
Private Sub ReadPiers(wb As Workbook, ByRef aOut() As Variant, ByRef nA As Long, ByRef nAgrp As Long, ByRef nAlen As Long)
    Dim t As Variant, gn As Variant, i As Long, lab As String, v As Variant, n As Long, pl As Variant, hasPl As Boolean
    t = Arr2(SrcRange(wb, N_PIERS))
    If UBound(t, 2) < COL_PD Then Err.Raise vbObjectError + 30, , N_PIERS & " of " & wb.Name & " must be " & COL_PD & " columns wide."
    gn = Arr2(SrcRange(wb, N_GROUP))
    ' per-pier pile length (optional name, rows of the pier table as T_GRUP_NO); missing = every pier takes its group's
    hasPl = Not WbName(wb, N_PLEN) Is Nothing
    If hasPl Then pl = Arr2(SrcRange(wb, N_PLEN))
    n = 0
    For i = 1 To UBound(t, 1)
        If CellTxt(t(i, COL_LABEL)) <> "" Then n = n + 1
    Next i
    If n = 0 Then Err.Raise vbObjectError + 31, , N_PIERS & " of " & wb.Name & " holds no pier label (column 1)."
    If ROW_A0 + n - 1 >= ROW_PHASE2 Then Err.Raise vbObjectError + 32, , n & " piers would reach row " & ROW_PHASE2 & ", the reserved phase-2 block of TEMEL_YAY (at most " & ROW_PHASE2 - ROW_A0 & " piers)."
    ReDim aOut(1 To n, 1 To NCOL_A)
    nA = 0: nAgrp = 0: nAlen = 0
    For i = 1 To UBound(t, 1)
        lab = CellTxt(t(i, COL_LABEL))
        If lab <> "" Then
            nA = nA + 1
            aOut(nA, 1) = lab
            aOut(nA, 2) = Empty
            If i <= UBound(gn, 1) Then
                v = gn(i, 1)
                If IsNum(v) Then aOut(nA, 2) = CDbl(v): nAgrp = nAgrp + 1
            End If
            aOut(nA, 3) = CellTxt(t(i, COL_TYPE))
            aOut(nA, 4) = t(i, COL_PD)
            aOut(nA, 5) = Empty
            If hasPl Then
                If i <= UBound(pl, 1) Then
                    aOut(nA, 5) = pl(i, 1)
                    If Filled(pl(i, 1)) Then nAlen = nAlen + 1
                End If
            End If
        End If
    Next i
End Sub

' value of the cell of name nm on the sheet row of group row gRowIx of T_GRUP_TABLO (as MIDAS_TEMEL GrpCell)
Private Function GrpCellV(wb As Workbook, g As Range, ByVal gRowIx As Long, ByVal gNo As Double, ByVal nm As String, ByVal col As Long) As Variant
    Dim r As Range, ix As Long
    Set r = SrcRange(wb, nm)
    If r.Worksheet.Name <> g.Worksheet.Name Then Err.Raise vbObjectError + 40, , "Name " & nm & " of " & wb.Name & " is not on the sheet of " & N_GTAB & " (" & g.Worksheet.Name & ")."
    ix = g.Row + gRowIx - 1 - r.Row + 1
    If ix < 1 Or ix > r.Rows.Count Then Err.Raise vbObjectError + 41, , "Name " & nm & " of " & wb.Name & " does not cover the row of group " & JNum(gNo) & " in " & N_GTAB & "."
    If col > r.Columns.Count Then Err.Raise vbObjectError + 42, , "Name " & nm & " of " & wb.Name & " must be at least " & col & " columns wide."
    GrpCellV = r.Cells(ix, col).Value
End Function

' column of part 1 whose header-row cell holds the group number as a number; 0 = no band
Private Function BandColumn(pyV As Variant, ByVal pyCols As Long, ByVal gNo As Double) As Long
    Dim c As Long, v As Variant
    For c = 1 To pyCols
        v = pyV(ROW_PY_HDR, c)
        Select Case VarType(v)
            Case vbDouble, vbLong, vbInteger, vbCurrency, vbSingle
                If CDbl(v) = gNo Then
                    If BandColumn = 0 Then
                        BandColumn = c
                    Else
                        AddWarn "PY row " & ROW_PY_HDR & " holds group " & JNum(gNo) & " twice (columns " & BandColumn & " and " & c & "): column " & BandColumn & " is written."
                        Exit Function
                    End If
                End If
        End Select
    Next c
End Function

' True = the band at column c holds a p-y curve (depth or a point, as BandInfo counts it)
Private Function BandHasPy(pyV As Variant, ByVal c As Long) As Boolean
    Dim n As Long, r As Long, i As Long
    For n = 1 To PY_NC
        r = PY_B0 + 1 + (n - 1) * PY_CR
        If Filled(pyV(r + 1, c + 1)) Then BandHasPy = True: Exit Function
        For i = 0 To PY_NPT - 1
            If Filled(pyV(r + 3 + i, c + 1)) Or Filled(pyV(r + 3 + i, c + 2)) Then BandHasPy = True: Exit Function
        Next i
    Next n
End Function

' summary of a band: curves / layers / tip curve filled (as MIDAS_TEMEL ReadPY counts a curve: depth or a point)
Private Function BandInfo(pyV As Variant, ByVal pyCols As Long, ByVal c As Long) As String
    Dim n As Long, r As Long, i As Long, nPy As Long, nTz As Long, qz As Boolean, used As Boolean
    If c = 0 Then BandInfo = "no band (column 0)": Exit Function
    If c + 2 > pyCols Then BandInfo = "column " & c & ", empty (band cut off)": Exit Function
    For n = 1 To PY_NC
        r = PY_B0 + 1 + (n - 1) * PY_CR
        used = Filled(pyV(r + 1, c + 1))
        For i = 0 To PY_NPT - 1
            If Filled(pyV(r + 3 + i, c + 1)) Or Filled(pyV(r + 3 + i, c + 2)) Then used = True
        Next i
        If used Then nPy = nPy + 1
    Next n
    For n = 1 To PY_NL
        r = PY_C0 + 1 + (n - 1) * PY_LR
        used = Filled(pyV(r + 1, c + 1)) Or Filled(pyV(r + 1, c + 2))
        For i = 0 To PY_NTZ - 1
            If Filled(pyV(r + 3 + i, c + 1)) Or Filled(pyV(r + 3 + i, c + 2)) Then used = True
        Next i
        If used Then nTz = nTz + 1
    Next n
    r = PY_D0 + 1
    For i = 0 To PY_NQZ - 1
        If Filled(pyV(r + 3 + i, c + 1)) Or Filled(pyV(r + 3 + i, c + 2)) Then qz = True
    Next i
    BandInfo = "column " & c & ", " & IIf(nPy = 0, "EMPTY (no p-y curve)", nPy & " p-y curve(s)") & ", " & nTz & " t-z layer(s), Q-z " & IIf(qz, "filled", "empty")
End Function

' ============================================================================
'  source file
' ============================================================================
' default = the 8'8_GEN_*.xlsm next to this workbook; "" = cancelled
Private Function PickSource() As String
    Dim fd As Object, def As String, f As String
    On Error Resume Next                    ' Dir$ fails on a web (OneDrive) path: no default then
    If ThisWorkbook.Path <> "" Then
        f = Dir$(ThisWorkbook.Path & "\" & SRC_PATTERN)
        If f <> "" Then def = ThisWorkbook.Path & "\" & f Else def = ThisWorkbook.Path & "\"
    End If
    If Err.Number <> 0 Then def = ""
    Err.Clear
    On Error GoTo 0
    PickSource = AppFile(U("8'8 temel dosyas\u0131n\u0131 se\u00E7in"), "*.xlsm;*.xlsx", def, SRC_PATTERN)
    If PickSource <> "?" Then Exit Function
    PickSource = ""
    Set fd = Application.FileDialog(FD_PICKER)
    With fd
        .Title = U("8'8 temel dosyas\u0131n\u0131 se\u00E7in (salt okunur a\u00E7\u0131l\u0131r, kaydedilmeden kapat\u0131l\u0131r)")
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel", "*.xlsm;*.xlsx"
        If def <> "" Then .InitialFileName = def
        If .Show = -1 Then PickSource = CStr(.SelectedItems(1))
    End With
End Function

' the one EK2_GEN_*.xlsm next to this workbook; "" when there is none or more than one
Private Function Ek2NextTo() As String
    Dim f As String, n As Long, hit As String
    On Error Resume Next
    If ThisWorkbook.Path <> "" Then
        f = Dir$(ThisWorkbook.Path & "\" & EK2_PATTERN)
        Do While f <> ""
            If Left$(f, 2) <> "~$" Then n = n + 1: hit = ThisWorkbook.Path & "\" & f
            f = Dir$()
        Loop
    End If
    Err.Clear
    On Error GoTo 0
    If n = 1 Then Ek2NextTo = hit
End Function

' EK-2 file dialog, default = the one next to this workbook; "" = cancelled
Private Function PickEk2() As String
    Dim fd As Object, def As String
    def = Ek2NextTo()
    If def = "" And ThisWorkbook.Path <> "" Then def = ThisWorkbook.Path & "\"
    PickEk2 = AppFile(U("EK-2 dosyas\u0131n\u0131 se\u00E7in"), "*.xlsm;*.xlsx", def, EK2_PATTERN)
    If PickEk2 <> "?" Then Exit Function
    PickEk2 = ""
    Set fd = Application.FileDialog(FD_PICKER)
    With fd
        .Title = U("EK-2 dosyas\u0131n\u0131 se\u00E7in (yay gruplar\u0131 ve p-y bantlar\u0131; salt okunur a\u00E7\u0131l\u0131r, kaydedilmeden kapat\u0131l\u0131r)")
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel", "*.xlsm;*.xlsx"
        If def <> "" Then .InitialFileName = def
        If .Show = -1 Then PickEk2 = CStr(.SelectedItems(1))
    End With
End Function

' the source workbook: an open copy is used as it is (opened = False, warned), else opened read-only and hidden
Private Function OpenSource(ByVal path As String, ByRef opened As Boolean) As Workbook
    Dim wb As Workbook, nm As String
    opened = False
    nm = Mid$(path, InStrRev(path, "\") + 1)
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, path, vbTextCompare) = 0 Then
            Set OpenSource = wb
            AddWarn wb.Name & " is open in this Excel: its open copy was read and left open. Unsaved edits in it are included" & _
                IIf(wb.Saved, " (it has none now)", " (it HAS unsaved changes)") & "; the stamp holds the time of its last save."
            Exit Function
        End If
        If StrComp(wb.Name, nm, vbTextCompare) = 0 Then Err.Raise vbObjectError + 50, , "Another file named " & nm & " is open (" & wb.FullName & "). Close it first."
    Next wb
    If Not CreateObject("Scripting.FileSystemObject").FileExists(path) Then Err.Raise vbObjectError + 51, , "File not found: " & path
    Set OpenSource = Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False, Notify:=False)
    opened = True
    On Error Resume Next
    OpenSource.Windows(1).Visible = False
    On Error GoTo 0
End Function

' LastWriteTime of the file (the open copy's last save); Now with a warning when the file is not on disk
Private Function SavedTime(ByVal path As String) As Date
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(path) Then
        SavedTime = fso.GetFile(path).DateLastModified
    Else
        SavedTime = Now
        AddWarn "The file is not on disk (" & path & "): the stamp holds the pull time as its saved time."
    End If
End Function

' ============================================================================
'  target
' ============================================================================
Private Function TargetSheet(ByRef made As Boolean) As Worksheet
    Dim ws As Worksheet, i As Long, lastVis As Object
    made = False
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SH_TY)
    On Error GoTo 0
    If ws Is Nothing Then
        For i = ThisWorkbook.Sheets.Count To 1 Step -1
            If ThisWorkbook.Sheets(i).Visible = xlSheetVisible Then Set lastVis = ThisWorkbook.Sheets(i): Exit For
        Next i
        If lastVis Is Nothing Then Err.Raise vbObjectError + 60, , "This workbook has no visible sheet to place " & SH_TY & " after."
        Set ws = ThisWorkbook.Worksheets.Add(After:=lastVis)
        ws.Name = SH_TY
        made = True
    End If
    Set TargetSheet = ws
End Function

' workbook-level name nm = r, replacing the old one
Private Sub SetName(ByVal nm As String, r As Range)
    Dim old As Name
    Set old = WbName(ThisWorkbook, nm)
    If Not old Is Nothing Then old.Delete
    ThisWorkbook.Names.Add Name:=nm, RefersTo:="='" & Replace(r.Worksheet.Name, "'", "''") & "'!" & r.Address(True, True)
End Sub

' 1 x n header array from a "|" separated text
Private Function HeaderRow(ByVal txt As String, ByVal n As Long) As Variant
    Dim p As Variant, a() As Variant, j As Long
    p = Split(txt, "|")
    If UBound(p) + 1 <> n Then Err.Raise vbObjectError + 61, , "Internal: header has " & UBound(p) + 1 & " fields, " & n & " expected."
    ReDim a(1 To 1, 1 To n)
    For j = 1 To n: a(1, j) = "'" & CStr(p(j - 1)): Next j
    HeaderRow = a
End Function

' copy of the 2-D array v with every text behind a leading apostrophe, so it is written as text (Excel would turn
' "1/2", "5%", "=x" into numbers, dates or formulas); an empty text stays empty
Private Function Textified(ByVal v As Variant) As Variant
    Dim i As Long, j As Long
    For i = LBound(v, 1) To UBound(v, 1)
        For j = LBound(v, 2) To UBound(v, 2)
            If VarType(v(i, j)) = vbString Then
                If Len(v(i, j)) > 0 Then v(i, j) = "'" & v(i, j)
            End If
        Next j
    Next i
    Textified = v
End Function

' ============================================================================
'  helpers
' ============================================================================
Private Function SrcRange(wb As Workbook, ByVal nm As String) As Range
    Dim n As Name
    Set n = WbName(wb, nm)
    If n Is Nothing Then Err.Raise vbObjectError + 70, , "Name " & nm & " missing in " & wb.Name & "."
    On Error Resume Next
    Set SrcRange = n.RefersToRange
    On Error GoTo 0
    If SrcRange Is Nothing Then Err.Raise vbObjectError + 71, , "Name " & nm & " of " & wb.Name & " does not point at cells (#REF?)."
End Function

' the values of r as a 1-based 2-D array, also for a single cell
Private Function Arr2(r As Range) As Variant
    Dim a() As Variant
    If r.Cells.Count = 1 Then
        ReDim a(1 To 1, 1 To 1)
        a(1, 1) = r.Value
        Arr2 = a
    Else
        Arr2 = r.Value
    End If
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

' a group number / T_GRUP_NO cell as MIDAS_TEMEL takes it: not an error, not empty, numeric
Private Function IsNum(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    IsNum = IsNumeric(v)
End Function

Private Function Filled(ByVal v As Variant) As Boolean
    If IsError(v) Then Filled = True: Exit Function
    Filled = (CellTxt(v) <> "")
End Function

Private Function CellTxt(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsNull(v) Then Exit Function
    CellTxt = Trim$(CStr(v))
End Function

' group number for messages (whole numbers without decimals)
Private Function JNum(ByVal x As Double) As String
    If x = Int(x) Then JNum = CStr(CLng(x)) Else JNum = Replace(CStr(x), ",", ".")
End Function

Private Sub AddWarn(ByVal s As String)
    warnTxt = warnTxt & vbLf & "  " & s
End Sub

' "\u00E7" escapes to characters (module stays ASCII)
Private Function U(ByVal s As String) As String
    Dim p As Long
    p = InStr(1, s, "\u", vbBinaryCompare)
    Do While p > 0
        s = Left$(s, p - 1) & ChrW(CLng("&H" & Mid$(s, p + 2, 4))) & Mid$(s, p + 6)
        p = InStr(p + 1, s, "\u", vbBinaryCompare)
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
