Attribute VB_Name = "KA_YAY_CEK"
Option Explicit
' ============================================================================
'  KA_YAY_CEK - abutment pull of the bridge model (owner 2026-12-04, docs/global-input/bridge-abutment-gate-plan.md,
'  decision Q4: the KA_ values are pulled from the closed KA workbooks into a hidden sheet of the main workbook with a
'  stamp; KA_ names stay local to the KA files). 2026-12-11a = EK-2 p-y plan stage B3 (docs/plans/ek2-py-inputs-plan.md):
'  the PY bands come from the EK-2 workbook, the KA files are picked by abutment type.
' ----------------------------------------------------------------------------
'  Abutment types (owner 2026-12-11): KA1-KA4 are abutment types, one KA workbook each (8'6*_KAn.xlsm). The main
'  workbook's end -> type table G_KA_TIPI (INPUT, rows A1 / A2) says which type each bridge end uses; the same type at
'  both ends is allowed. Without G_KA_TIPI (or with an empty cell) A1 = KA1 and A2 = KA2 are taken (warned).
'  Slots stay the two bridge ends: A1 = axis 0, A2 = the last axis. Each slot is filled from the file of its end's type;
'  a type used at both ends fills both slots from its one file (the same file twice).
'  Design end = the file's own KA_SECIM: a type used at one end only must be designed at that end (else stop); a type
'  used at both ends keeps one design end (KA_SECIM A1 or A2, the owner picks the governing end) and the other end gets
'  a copy of it, built by MIDAS_KOPRU on its own axis and skew (owner poll 2026-12-11 'Copy, warn': warned here).
'  Sources: the KA workbooks, asked in a file dialog per type (default = the one 8'6*_KAn.xlsm next to this workbook),
'  and the EK-2 workbook (default = the one EK2_GEN_*.xlsm next to this workbook), all opened read-only and hidden
'  without updating links (events and calculation off, so the saved values are read), closed without saving; a copy
'  already open in this Excel is used as it is and left open (warned).
'  Target: sheet KA_YAY of this workbook, made when missing, hidden (xlSheetHidden). Its own layout (not inputs):
'    part 1 rows 1-1310: the PY band of each end's type as values, A1 in columns 1-11, A2 in columns 12-22 (the 8'8 PY
'      band layout of tools/foundation_build/PY_SAYFA.bas, so MIDAS_KOPRU ReadBand reads it as it reads TEMEL_YAY);
'      since 2026-12-11a from EK-2: the band of the KIN_GRUP_TABLO row whose Kaynak is the type (KAn), found by its No in
'      the EK-2 M_PY_GRUP row; its block A D / sX / sY must equal the KA file's KA_KAZIK_CAP / KA_KAZIK_ARALIK_BOYUNA /
'      _ENINE (KAZIKLI only; else stop: run 'Geometriyi kaynaktan cek' in EK-2;
'      since 2026-12-21f a band without a p-y curve is not checked). The header-row cell of a band holds
'      the end number (1 = A1, 2 = A2), the next cell 'Kenar ayak A1 / A2'. No EK-2 row or band: the band stays empty.
'    part 2 rows 1320-1321 (M_KY_DAMGA): A end, B KA file full path, C its saved time, D pull time, E tool + version,
'      F state (KAZIKLI / YUZEYSEL = KA_TEMEL_TIPI, YOK = no file: that end stays fixed, Q4), G the band summary,
'      since 2026-12-11a H EK-2 full path, I EK-2 saved time, J the end's type (KAn).
'    part 3 from row 1324 (M_KY_KA): A key, B A1 value, C A2 value, D the main workbook's own value where one exists
'      (G_ names and the pier-table row of the end), for the difference warnings. Keys = the KA_ names of KA_LIST
'      (single cells), 'KA_ZEMIN_TABAKA r.c' (8 x 2), 'G_YATAY_GABARI 1..4' and the G_ names of G_LIST (the KA file's
'      copies, by DEGER CAGIR). The rows are fixed by the lists, so a pull of one end writes only its column.
'      Since 2026-12-14a (EK-2 spring groups, docs/plans/ek2-spring-groups-plan.md 3.7) the spring keys KA_KAZIK_UC_KV
'      and 'KA_ZEMIN_TABAKA r.c' come from EK-2, no longer from the KA file: the KIN_GRUP_TABLO row whose Kaynak is the
'      end's type (KAn), its spring group in KIN_YAY_GRUBU (INPUT V), the YAY_GRUP block of that number (M_YAY_GRUP row
'      2): kh layers rows 6-13 (Alt column g+1, kh g+2) and tip kv row 6 column g+7. A missing row, map value or block
'      stops the pull (Turkish message naming the EK-2 row). Shallow kv / kh (YAY_GRUP rows 7 / 8) have no key in
'      KA_YAY (layout unchanged) and are not pulled.
'  A pull writes only the ends it was given; the other block stays as it was. Values are copied as they are (an empty
'  cell stays empty); the checks of the values belong to MIDAS_KOPRU.
'  Warnings (no stop): a KA value that differs from the main workbook's pier-table row of that end (Yukseklik, Temel
'  Tip, footing Kalinlik / En / Boy, Kazik Capi; the non-design end of a shared type included) or a G_ copy that
'  differs from the main workbook's own value (the KA file was not refreshed by DEGER CAGIR); KAZIKLI without a PY
'  band; an optional KA_ name missing; a file name that does not end in _<type>.xlsm; no G_KA_TIPI.
'  Stops (nothing written): a required KA_ name missing, KA_SECIM not the end (type at one end) or not A1 / A2 (type at
'  both ends), the same file for two types, two files for one type, a G_KA_TIPI value other than KA1-KA4, no EK-2 file,
'  EK-2 band geometry not the KA file's, KA_YAY with a layout this module did not write.
'  Entries: KA_YAY_CEK_AC (macro window), KA_YAY_CEK_RUN a1Path, a2Path [, silent [, ek2Path]] (scripted): a path =
'  pull it, "" = leave that end as it is (a type at both ends: "" takes the other end's path), "-" = no file (state
'  YOK, block emptied); ek2Path "" = the EK-2 file next to this workbook. Returns 'OK' + the summary or 'FAIL: '.
' ============================================================================

Private Const SCRIPT_ID As String = "bridge-abutment-pull"
Private Const SCRIPT_VERSION As String = "2026-12-21f"
Private Const SCRIPT_CHANGELOG As String = "A PY band without a p-y curve no longer stops the pull on D / sX / sY (bridges with linear springs only). 2026-12-21e: Up to 16 kh layers per EK-2 spring group. Run from the project input app, the app gives the file (the Excel file window stays for every other start). 2026-12-17a: Earth pressures of the abutment walls (KA_P_EHA, KA_P_EQX, KA_P_EQY, KA_P_EQ_EGIM) pulled too, after the older keys, for the EH of MIDAS_KOPRU 2026-12-17a. 2026-12-14a: Pile tip kv and the kh layers (keys KA_KAZIK_UC_KV, KA_ZEMIN_TABAKA r.c) from the EK-2 spring group of each end's type (KIN_YAY_GRUBU -> YAY_GRUP), no longer from the KA file; missing map or block stops the pull. 2026-12-11a: Abutment types: each end takes the KA file of its type in G_KA_TIPI (KA1-KA4, a type at both ends fills both from one file, design end = KA_SECIM); PY bands from the EK-2 workbook (KIN_GRUP_TABLO Kaynak KAn), stop when their D / sX / sY differ from the KA file; EK-2 path, time and type in the stamp."
' macro-window row(s) of this module (PANEL reads them): order|group|title|macro|sheet|text|fields[|modules]
'@TOOL 58|MIDAS modelleri|Kenar ayak yaylar\u0131 (EK-2 ve KA'dan \u00E7ek)|KA_YAY_CEK_AC||Her k\u00F6pr\u00FC ucunun kenar ayak tipine g\u00F6re (G_KA_TIPI: KA1-KA4) kenar ayak dosyas\u0131ndan (salt okunur a\u00E7\u0131l\u0131r, kaydedilmeden kapat\u0131l\u0131r) kenar ayak geometrisini ve kaz\u0131k girdilerini (KA_ adlar\u0131), EK-2 dosyas\u0131ndan da tipin yay grubundaki (EK-2 INPUT 'Yay grubu', YAY_GRUP sayfas\u0131) kh tabakalar\u0131n\u0131 ve kaz\u0131k ucu kv'yi ve PY sayfas\u0131ndaki PY band\u0131n\u0131 gizli KA_YAY sayfas\u0131na \u00E7eker; K\u00F6pr\u00FC genel modelinin kenar ayak se\u00E7ene\u011Fi bunlar\u0131 okur. Her tip i\u00E7in dosya sorulur (iki u\u00E7ta ayn\u0131 tip = tek dosya); iptal = o u\u00E7 oldu\u011Fu gibi kal\u0131r.|

Private Const MSG_TITLE As String = "KA_YAY_CEK"
Private Const SH_KY As String = "KA_YAY"
Private Const FD_PICKER As Long = 3            ' msoFileDialogFilePicker
' ---- KA_YAY layout (this module's own) ----
Private Const ROW_PY_LAST As Long = 1310       ' part 1 = rows 1 .. this
Private Const ROW_PY_HDR As Long = 2           ' band header row (PY_SAYFA R_HDR) = M_KY_PY
Private Const PY_BW As Long = 11               ' band width (PY_SAYFA BW): A1 band columns 1-11, A2 band 12-22
Private Const ROW_STAMP As Long = 1320         ' part 2: A1 row, A2 the next
Private Const NCOL_STAMP As Long = 10           ' 8-10 since 2026-12-11a: EK-2 path, EK-2 saved time, type
Private Const ROW_K_HDR As Long = 1323         ' part 3 header
Private Const ROW_K0 As Long = 1324            ' part 3 first key row
Private Const NCOL_K As Long = 4
Private Const ROW_END As Long = 1450           ' part 3 must end before this row
' ---- KA file names ----
Private Const N_PY As String = "M_PY_GRUP"
Private Const N_SEL As String = "KA_SECIM"
Private Const N_TYPE As String = "KA_TEMEL_TIPI"
Private Const N_LAYERS As String = "KA_ZEMIN_TABAKA"
Private Const N_LAY_ROWS As Long = 8
Private Const N_LAY_COLS As Long = 2
Private Const N_GAB As String = "G_YATAY_GABARI"
Private Const N_GAB_N As Long = 4
Private Const N_PIERS As String = "G_AYAK_TABLOSU"
Private Const N_KATIP As String = "G_KA_TIPI"        ' main workbook: end -> abutment type (A1, A2 rows), KA1-KA4
' ---- EK-2 (stage B3) ----
Private Const EK2_PATTERN As String = "EK2_GEN_*.xlsm"
Private Const N_EK2_TAB As String = "KIN_GRUP_TABLO"   ' EK-2: No, Grup adi, Not, Kaynak, Kaynak grup no, Kinematik
Private Const PY_A0 As Long = 4                ' block A: D / sX / sY in row A0+1, band columns +1 / +3 / +5 (EK2_PY)
Private Const GEO_TOL As Double = 0.0000005
' ---- EK-2 spring groups (EK2_YAY 2026-12-14a, plan 3.7) ----
Private Const N_EK2_MAP As String = "KIN_YAY_GRUBU"    ' INPUT V20:V43, same rows as KIN_GRUP_TABLO
Private Const N_EK2_KEY As String = "M_YAY_GRUP"       ' YAY_GRUP row 2: spring group number at the block's first column
Private Const YG_R1 As Long = 6                ' kh layer rows 6 .. 13 (Alt in block column +1, kh in +2)
Private Const YG_NKH As Long = 16              ' layers 9 .. 16: same rows, Alt in block column +9, kh in +10
Private Const YG_KV_ROW As Long = 6            ' pile tip kv: row 6, block column +7
Private Const YG_KV_COL As Long = 7
Private Const N_TIPKV As String = "KA_KAZIK_UC_KV"     ' key filled from EK-2 ('!' in KA_LIST = not read from the KA file)
' single-cell KA_ names, in this order; '?' in front = optional (missing = empty + warning), '!' = key filled from EK-2
' (the KA file is not read for it, 2026-12-14a), else missing stops
Private Const KA_LIST As String = "KA_SECIM,KA_TEMEL_TIPI,KA_YUKSEKLIK,KA_TEMEL_KALINLIK,KA_TEMEL_EN,KA_TEMEL_BOY,KA_KAZIK_CAP," & _
    "KA_ALIN_KALINLIK,KA_PERDE_KALINLIK,KA_RICAT_KALINLIK,?KA_RICAT_IC_KALINLIK,KA_KULAK_KALINLIK,KA_ALIN_YUKSEKLIK,KA_PERDE_YUKSEKLIK," & _
    "KA_ON_GENISLIK,KA_ARKA_GENISLIK,?KA_DOLGU_BOYU,?KA_ON_DOLGU_YUKSEKLIK,KA_KULAK_BOYU,KA_KULAK_UC_YUKSEKLIK,KA_KULAK_KOK_YUKSEKLIK,KA_KULAK_KACIKLIK," & _
    "KA_KAZIK_ADET_ENINE,KA_KAZIK_ADET_BOYUNA,KA_KAZIK_ARALIK_ENINE,KA_KAZIK_ARALIK_BOYUNA,?KA_KAZIK_KENAR_ENINE,?KA_KAZIK_KENAR_BOYUNA," & _
    "KA_KAZIK_BOY,KA_KAZIK_ELEMAN,!KA_KAZIK_UC_KV,?KA_RIJITLIK_PLAK,?KA_RIJITLIK_KAZIK,KA_AG_BOYU,KA_VEREVLIK,?KA_DEPREM_DUZEYI,KA_P_EV,?KA_P_EV_ON"
' earth pressures of the walls for MIDAS_KOPRU (owner 2026-12-17, abutment-inertial-axial-plan.md E3 / E7), all optional;
' they come after every older key, so a KA_YAY of an older version keeps its rows and gets these below them
Private Const KA_LIST2 As String = "KA_P_EHA,KA_P_EQX,KA_P_EQY,KA_P_EQ_EGIM"
' G_ copies of the KA file compared with the main workbook's own (single cells)
Private Const G_LIST As String = "G_GRANULER_DOLGU,G_BIRIM_AGIRLIK_BETONARME"
' KA_ names compared with the main workbook's pier-table row of the abutment: name:column of G_AYAK_TABLOSU
Private Const PIER_CMP As String = "KA_YUKSEKLIK:2,KA_TEMEL_TIPI:7,KA_TEMEL_KALINLIK:8,KA_TEMEL_EN:9,KA_TEMEL_BOY:10,KA_KAZIK_CAP:11"
' ---- names written here ----
Private Const M_KY_PY As String = "M_KY_PY"
Private Const M_KY_DAMGA As String = "M_KY_DAMGA"
Private Const M_KY_KA As String = "M_KY_KA"
' ---- PY band layout (copy of tools/foundation_build/PY_SAYFA.bas), for the summary only ----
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
Private keys() As String          ' part 3 keys, 1..nKeys
Private nKeys As Long
Private nKeysOld As Long          ' keys up to 2026-12-14a (the KA_LIST2 keys follow them)

' ============================================================================
'  entries
' ============================================================================
' macro window (PANEL row above) or Alt+F8: asks the file of each end's type (once for a type at both ends) and EK-2,
' pulls, reports
Public Sub KA_YAY_CEK_AC()
    Dim p(1 To 2) As String, i As Long, rep As String, ok As Boolean, had As Boolean, kaT(1 To 2) As String, tt As String, bothEnds As Boolean, e As String
    warnTxt = ""
    On Error Resume Next
    EndTypes kaT, tt
    If Err.Number <> 0 Then
        rep = Err.Description
        On Error GoTo 0
        UiMsg "Stopped: " & rep, vbCritical, MSG_TITLE
        Exit Sub
    End If
    On Error GoTo 0
    bothEnds = (kaT(1) = kaT(2))
    For i = 1 To 2
        If bothEnds And i = 2 Then
            p(2) = p(1)
        Else
            p(i) = PickSource(i, kaT(i), bothEnds)
        End If
        If p(i) = "" Then
            had = SlotFilled(i)
            If had Then
                If Ask(U("A") & i & U(" i\u00E7in dosya se\u00E7ilmedi.") & vbLf & vbLf & U("Evet: KA_YAY'daki A") & i & U(" verisi oldu\u011Fu gibi kal\u0131r.") & vbLf & _
                    U("Hay\u0131r: A") & i & U(" verisi silinir (A") & i & U(" kenar aya\u011F\u0131 modele girmez, sabit kal\u0131r).")) <> vbYes Then p(i) = "-"
            End If
        End If
    Next i
    If p(1) = "" And p(2) = "" Then Exit Sub
    If (p(1) <> "" And p(1) <> "-") Or (p(2) <> "" And p(2) <> "-") Then
        e = PickEk2()
        If e = "" Then Exit Sub
    End If
    rep = Pull(p(1), p(2), False, ok, e)
    If ok Then
        UiMsg rep, IIf(warnTxt <> "", vbExclamation, vbInformation), MSG_TITLE
    Else
        UiMsg "Stopped: " & rep, vbCritical, MSG_TITLE
    End If
End Sub

' scripted (tests): a path = pull it, "" = leave that end as it is, "-" = no file; silent = no dialog of any kind;
' ek2Path "" = the one EK2_GEN_*.xlsm next to this workbook
Public Function KA_YAY_CEK_RUN(ByVal a1Path As String, ByVal a2Path As String, Optional ByVal silent As Boolean = True, Optional ByVal ek2Path As String = "") As String
    Dim rep As String, ok As Boolean
    rep = Pull(a1Path, a2Path, silent, ok, ek2Path)
    If ok Then
        KA_YAY_CEK_RUN = "OK" & vbLf & rep
    Else
        KA_YAY_CEK_RUN = "FAIL: " & rep
    End If
    If Not silent Then
        If ok Then
            UiMsg rep, IIf(warnTxt <> "", vbExclamation, vbInformation), MSG_TITLE
        Else
            UiMsg "Stopped: " & rep, vbCritical, MSG_TITLE
        End If
    End If
End Function

' scripted with a report file (UTF-8), for xl_run
Public Sub KA_YAY_CEK_REPORT(ByVal reportFile As String, ByVal a1Path As String, ByVal a2Path As String, Optional ByVal ek2Path As String = "")
    WriteReport reportFile, KA_YAY_CEK_RUN(a1Path, a2Path, True, ek2Path)
End Sub

' ============================================================================
'  the pull: read every given source first (closing each), then write the sheet and the names
' ============================================================================
Private Function Pull(ByVal a1Path As String, ByVal a2Path As String, ByVal silent As Boolean, ByRef ok As Boolean, Optional ByVal ek2Path As String = "") As String
    Dim pth(1 To 2) As String, act(1 To 2) As Long        ' act: 0 keep, 1 pull, 2 clear (no file)
    Dim pyV(1 To 2) As Variant, pyN(1 To 2) As Boolean, kv(1 To 2) As Variant, savedT(1 To 2) As Date, full(1 To 2) As String, typ(1 To 2) As String
    Dim mainV As Variant, i As Long, j As Long, opened As Boolean, wbS As Workbook, busy As Boolean, writing As Boolean
    Dim calcMode As XlCalculation, scrUpd As Boolean, evts As Boolean, alerts As Boolean, prevWb As Workbook, prevSh As Object
    Dim ws As Worksheet, made As Boolean, pullT As Date, st() As Variant, a() As Variant, rep As String, c0 As Long, bandTxt(1 To 2) As String
    Dim kaT(1 To 2) As String, typTxt As String, bothEnds As Boolean, sel(1 To 2) As String, mirrored As Boolean
    Dim wbE As Workbook, openedE As Boolean, ek2Full As String, ek2Saved As Date, eV As Variant, eCols As Long, tb As Variant, eSh As String, ek2Txt(1 To 2) As String
    Dim spKh(1 To 2) As Variant, spKv(1 To 2) As Variant, spN(1 To 2) As Long, spTxt(1 To 2) As String

    On Error GoTo Fail
    ok = False: warnTxt = ""
    BuildKeys
    EndTypes kaT, typTxt
    bothEnds = (kaT(1) = kaT(2))
    pth(1) = Trim$(a1Path): pth(2) = Trim$(a2Path)
    ' a type used at both ends: both ends come from its one file (owner 2026-12-11)
    If bothEnds Then
        If pth(1) = "" And pth(2) <> "" And pth(2) <> "-" Then pth(1) = pth(2): mirrored = True
        If pth(2) = "" And pth(1) <> "" And pth(1) <> "-" Then pth(2) = pth(1): mirrored = True
    End If
    For i = 1 To 2
        If pth(i) = "" Then
            act(i) = 0
        ElseIf pth(i) = "-" Then
            act(i) = 2
        Else
            act(i) = 1
            If StrComp(pth(i), ThisWorkbook.FullName, vbTextCompare) = 0 Then Err.Raise vbObjectError + 2, , "A" & i & ": that is this workbook itself; choose the KA workbook of type " & kaT(i) & "."
        End If
    Next i
    If act(1) = 0 And act(2) = 0 Then Err.Raise vbObjectError + 1, , "No KA file given for A1 or A2."
    If act(1) = 1 And act(2) = 1 Then
        If StrComp(pth(1), pth(2), vbTextCompare) = 0 Then
            If Not bothEnds Then Err.Raise vbObjectError + 3, , "The same file is given for A1 (type " & kaT(1) & ") and A2 (type " & kaT(2) & "): each end takes the file of its own type (" & N_KATIP & "): " & pth(1)
        ElseIf bothEnds Then
            Err.Raise vbObjectError + 3, , "A1 and A2 both use type " & kaT(1) & " (" & N_KATIP & "), so both come from its one KA file, but two files were given: " & pth(1) & " / " & pth(2)
        End If
    End If
    If act(1) = 1 Or act(2) = 1 Then
        ek2Path = Trim$(ek2Path)
        If ek2Path = "" Then ek2Path = Ek2NextTo()
        If ek2Path = "" Then Err.Raise vbObjectError + 4, , "No EK-2 file given (the abutment springs are read from its YAY_GRUP sheet, the p-y bands from its PY sheet): put the one " & EK2_PATTERN & " next to this workbook or choose it."
        If StrComp(ek2Path, ThisWorkbook.FullName, vbTextCompare) = 0 Or StrComp(ek2Path, pth(1), vbTextCompare) = 0 Or StrComp(ek2Path, pth(2), vbTextCompare) = 0 Then
                Err.Raise vbObjectError + 4, , "The EK-2 file must be the EK-2 workbook, not this one or a KA file."
        End If
    End If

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
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    mainV = MainValues()
    ' EK-2 first (stage B3): its PY sheet and KIN_GRUP_TABLO, read once
    If act(1) = 1 Or act(2) = 1 Then
        If Not silent Then UiProgress 5, U("EK-2 a\u00E7\u0131l\u0131yor")
        Set wbE = OpenSource(ek2Path, openedE)
        ek2Full = wbE.FullName
        ek2Saved = SavedTime(ek2Full)
        ReadEk2 wbE, eV, eCols, tb, eSh
        ' springs of each pulled end's type from its EK-2 spring group (2026-12-14a)
        For i = 1 To 2
            If act(i) = 1 Then Ek2Spring wbE, kaT(i), 0, "A" & i & " (" & kaT(i) & ")", spKh(i), spKv(i), spN(i), spTxt(i)
        Next i
        If openedE Then openedE = False: wbE.Close SaveChanges:=False
        Set wbE = Nothing
    End If
    For i = 1 To 2
        If act(i) = 1 Then
            If i = 2 And act(1) = 1 And StrComp(pth(1), pth(2), vbTextCompare) = 0 Then
                ' a type at both ends: the second end is a copy of what was read for the first
                full(2) = full(1): savedT(2) = savedT(1): kv(2) = kv(1): typ(2) = typ(1)
            Else
                If Not silent Then UiProgress 10 + 30 * (i - 1), "A" & i & U(" dosyas\u0131 okunuyor")
                Set wbS = OpenSource(pth(i), opened)
                full(i) = wbS.FullName
                savedT(i) = SavedTime(full(i))
                ReadKA wbS, i, kv(i), typ(i), spKh(i), spKv(i)
                If opened Then opened = False: wbS.Close SaveChanges:=False
                Set wbS = Nothing
                If Not FileIsType(full(i), kaT(i)) Then AddWarn "A" & i & ": the file name " & Mid$(full(i), InStrRev(full(i), "\") + 1) & " does not end in _" & kaT(i) & ".xlsm (type of A" & i & " in " & N_KATIP & "): check that it is the " & kaT(i) & " workbook."
            End If
            ' design end = the file's KA_SECIM (owner 2026-12-11)
            sel(i) = UCase$(CellTxt(kv(i)(KeyIx(N_SEL))))
            If bothEnds Then
                If sel(i) <> "A1" And sel(i) <> "A2" Then Err.Raise vbObjectError + 20, , Mid$(full(i), InStrRev(full(i), "\") + 1) & " (type " & kaT(i) & ") has " & N_SEL & " '" & sel(i) & "': its design end must be A1 or A2."
                If sel(i) <> "A" & i Then AddWarn "A" & i & " uses type " & kaT(i) & ", designed at " & sel(i) & " (" & N_SEL & "): A" & i & " gets a copy of that abutment, built on its own axis and skew (owner 2026-12-11)."
            ElseIf sel(i) <> "A" & i Then
                Err.Raise vbObjectError + 20, , Mid$(full(i), InStrRev(full(i), "\") + 1) & " is given for A" & i & " (type " & kaT(i) & ", used at A" & i & " only) but its " & N_SEL & " is '" & sel(i) & _
                    "': a type used at one end is designed at that end; choose the " & kaT(i) & " file of A" & i & " or set its " & N_SEL & " to A" & i & "."
            End If
            BandFromEk2 eV, eCols, tb, eSh, kaT(i), i, pyV(i), pyN(i), ek2Txt(i)
            If UCase$(typ(i)) = "KAZIKLI" And BandHasPy(pyV(i), pyN(i)) Then GeoCheck i, kaT(i), pyV(i), kv(i), Mid$(ek2Full, InStrRev(ek2Full, "\") + 1)
            bandTxt(i) = BandInfo(pyV(i), pyN(i))
            If UCase$(typ(i)) = "KAZIKLI" And Not BandHasPy(pyV(i), pyN(i)) Then AddWarn "A" & i & ": KA_TEMEL_TIPI is KAZIKLI but the EK-2 PY band of " & kaT(i) & " holds no p-y curve: Yay tipi p-y (initial / secant) will stop on it; Lineer kh does not need the band."
            Compare i, kv(i), mainV
        End If
    Next i

    ' ---- write ----
    If Not silent Then UiProgress 70, U("KA_YAY yaz\u0131l\u0131yor")
    pullT = Now
    writing = True
    Set ws = TargetSheet(made)
    If made Then WriteFrame ws Else CheckFrame ws
    ws.Range(ws.Cells(ROW_STAMP - 1, 1), ws.Cells(ROW_STAMP - 1, NCOL_STAMP)).Value = StampHeader()
    ws.Range(ws.Cells(ROW_STAMP - 1, 1), ws.Cells(ROW_STAMP - 1, NCOL_STAMP)).Font.Bold = True
    For i = 1 To 2
        If act(i) > 0 Then
            c0 = 1 + PY_BW * (i - 1)
            ws.Range(ws.Cells(1, c0), ws.Cells(ROW_PY_LAST, c0 + PY_BW - 1)).Clear
            If act(i) = 1 And pyN(i) Then ws.Range(ws.Cells(1, c0), ws.Cells(ROW_PY_LAST, c0 + PY_BW - 1)).Value = Textified(pyV(i))
            ws.Cells(ROW_PY_HDR, c0).Value = i
            ws.Cells(ROW_PY_HDR, c0 + 1).Value = "'Kenar ayak A" & i
            ReDim st(1 To 1, 1 To NCOL_STAMP)
            st(1, 1) = "A" & i
            If act(i) = 1 Then
                st(1, 2) = full(i): st(1, 3) = savedT(i): st(1, 4) = pullT: st(1, 5) = MSG_TITLE & " " & SCRIPT_VERSION
                st(1, 6) = UCase$(typ(i)): st(1, 7) = bandTxt(i)
                st(1, 8) = ek2Full: st(1, 9) = ek2Saved: st(1, 10) = kaT(i)
            Else
                st(1, 2) = "": st(1, 3) = Empty: st(1, 4) = pullT: st(1, 5) = MSG_TITLE & " " & SCRIPT_VERSION
                st(1, 6) = "YOK": st(1, 7) = "no KA file: A" & i & " stays fixed"
                st(1, 8) = "": st(1, 9) = Empty: st(1, 10) = kaT(i)
            End If
            ws.Range(ws.Cells(ROW_STAMP + i - 1, 1), ws.Cells(ROW_STAMP + i - 1, NCOL_STAMP)).Value = Textified(st)
            ReDim a(1 To nKeys, 1 To 1)
            If act(i) = 1 Then
                For j = 1 To nKeys
                    a(j, 1) = kv(i)(j)
                Next j
            End If
            ws.Range(ws.Cells(ROW_K0, 1 + i), ws.Cells(ROW_K0 + nKeys - 1, 1 + i)).Value = Textified(a)
        End If
    Next i
    ReDim a(1 To nKeys, 1 To 1)
    For j = 1 To nKeys
        a(j, 1) = mainV(j)
    Next j
    ws.Range(ws.Cells(ROW_K0, 4), ws.Cells(ROW_K0 + nKeys - 1, 4)).Value = Textified(a)
    ws.Range(ws.Cells(ROW_STAMP, 3), ws.Cells(ROW_STAMP + 1, 4)).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    ws.Range(ws.Cells(ROW_STAMP, 9), ws.Cells(ROW_STAMP + 1, 9)).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    SetName M_KY_PY, ws.Rows(ROW_PY_HDR)
    SetName M_KY_DAMGA, ws.Range(ws.Cells(ROW_STAMP, 1), ws.Cells(ROW_STAMP + 1, NCOL_STAMP))
    SetName M_KY_KA, ws.Range(ws.Cells(ROW_K0, 1), ws.Cells(ROW_K0 + nKeys - 1, NCOL_K))
    If ws.Visible <> xlSheetHidden Then ws.Visible = xlSheetHidden
    If Not silent Then UiProgress 100, "Tamam"

    rep = SH_KY & IIf(made, " made and written", " written") & " (" & nKeys & " keys, rows " & ROW_K0 & "-" & ROW_K0 + nKeys - 1 & ")"
    rep = rep & vbLf & "  types: " & typTxt & IIf(mirrored, "; both ends from the one file of " & kaT(1), "")
    If ek2Full <> "" Then rep = rep & vbLf & "  EK-2: " & Mid$(ek2Full, InStrRev(ek2Full, "\") + 1) & ", saved " & Format$(ek2Saved, "yyyy-mm-dd hh:nn:ss")
    For i = 1 To 2
        Select Case act(i)
            Case 0: rep = rep & vbLf & "  A" & i & ": left as it was (" & StampText(ws, i) & ")"
            Case 2: rep = rep & vbLf & "  A" & i & ": no file, block emptied (state YOK: stays fixed)"
            Case 1
                rep = rep & vbLf & "  A" & i & " (" & kaT(i) & ", design end " & sel(i) & "): from " & Mid$(full(i), InStrRev(full(i), "\") + 1) & ", saved " & Format$(savedT(i), "yyyy-mm-dd hh:nn:ss") & ", " & UCase$(typ(i)) & vbLf & _
                    "    PY band: " & ek2Txt(i) & ": " & bandTxt(i) & vbLf & _
                    "    springs (tip kv, kh layers): " & spTxt(i) & ", " & spN(i) & " kh layer(s)"
        End Select
    Next i
    rep = rep & vbLf & "  pulled " & Format$(pullT, "yyyy-mm-dd hh:nn:ss") & ", " & MSG_TITLE & " " & SCRIPT_VERSION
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
        Pull = Pull & " (" & SH_KY & " was being written and may be incomplete: pull again.)"
    Else
        Pull = Pull & " (" & SH_KY & " not changed.)"
    End If
    ok = False
    Resume CleanUp
End Function

' end -> abutment type from this workbook's G_KA_TIPI (A1, A2); no name or an empty cell = KA<end> (warned)
Private Sub EndTypes(ByRef kaT() As String, ByRef txt As String)
    Dim r As Range, i As Long, v As String
    Set r = SrcCell(ThisWorkbook, N_KATIP, True)
    For i = 1 To 2
        v = ""
        If Not r Is Nothing Then
            If i <= r.Cells.Count Then v = UCase$(Replace(CellTxt(r.Cells(i).Value), " ", ""))
        End If
        If v = "" Then
            v = "KA" & i
            If r Is Nothing Then
                If i = 1 Then AddWarn "This workbook has no " & N_KATIP & " (end -> abutment type table): A1 = KA1 and A2 = KA2 are taken."
            Else
                AddWarn N_KATIP & " of A" & i & " is empty: KA" & i & " is taken."
            End If
        ElseIf Not (v Like "KA[1-4]") Then
            Err.Raise vbObjectError + 5, , N_KATIP & " of A" & i & " is '" & v & "': pick KA1, KA2, KA3 or KA4."
        End If
        kaT(i) = v
    Next i
    txt = "A1 = " & kaT(1) & ", A2 = " & kaT(2) & IIf(r Is Nothing, " (no " & N_KATIP & ")", " (" & N_KATIP & ")")
End Sub

Private Function FileIsType(ByVal path As String, ByVal kaType As String) As Boolean
    Dim tail As String
    tail = "_" & kaType & ".xlsm"
    FileIsType = (StrComp(Right$(path, Len(tail)), tail, vbTextCompare) = 0)
End Function

' ============================================================================
'  keys of part 3
' ============================================================================
Private Sub BuildKeys()
    Dim p As Variant, i As Long, r As Long, c As Long
    nKeys = 0
    ReDim keys(1 To 200)
    p = Split(KA_LIST, ",")
    For i = 0 To UBound(p)
        nKeys = nKeys + 1: keys(nKeys) = Replace(Replace(CStr(p(i)), "?", ""), "!", "")
    Next i
    For r = 1 To N_LAY_ROWS
        For c = 1 To N_LAY_COLS
            nKeys = nKeys + 1: keys(nKeys) = N_LAYERS & " " & r & "." & c
        Next c
    Next r
    For i = 1 To N_GAB_N
        nKeys = nKeys + 1: keys(nKeys) = N_GAB & " " & i
    Next i
    p = Split(G_LIST, ",")
    For i = 0 To UBound(p)
        nKeys = nKeys + 1: keys(nKeys) = CStr(p(i))
    Next i
    nKeysOld = nKeys
    p = Split(KA_LIST2, ",")
    For i = 0 To UBound(p)
        nKeys = nKeys + 1: keys(nKeys) = CStr(p(i))
    Next i
    For r = N_LAY_ROWS + 1 To YG_NKH            ' layers 9 .. 16 last: the older key rows keep their place
        For c = 1 To N_LAY_COLS
            nKeys = nKeys + 1: keys(nKeys) = N_LAYERS & " " & r & "." & c
        Next c
    Next r
    ReDim Preserve keys(1 To nKeys)
    If ROW_K0 + nKeys - 1 >= ROW_END Then Err.Raise vbObjectError + 9, , "Internal: " & nKeys & " keys do not fit before row " & ROW_END & "."
End Sub

Private Function KeyIx(ByVal k As String) As Long
    Dim j As Long
    For j = 1 To nKeys
        If StrComp(keys(j), k, vbTextCompare) = 0 Then KeyIx = j: Exit Function
    Next j
End Function

' ============================================================================
'  reading
' ============================================================================
' values of every key in the KA file (1..nKeys); typ = KA_TEMEL_TIPI (the KA_SECIM rules are in Pull since 2026-12-11a)
' since 2026-12-14a the spring keys (KA_KAZIK_UC_KV, KA_ZEMIN_TABAKA r.c) take spKv / spKh (from EK-2, Ek2Spring), the
' KA file is not read for them
Private Sub ReadKA(wb As Workbook, ByVal slot As Long, ByRef kv As Variant, ByRef typ As String, spKh As Variant, spKv As Variant)
    Dim p As Variant, i As Long, j As Long, nm As String, opt As Boolean, r As Range, v() As Variant, rr As Long, cc As Long
    ReDim v(1 To nKeys)
    p = Split(KA_LIST, ",")
    j = 0
    For i = 0 To UBound(p)
        nm = CStr(p(i)): opt = (Left$(nm, 1) = "?"): nm = Replace(nm, "?", "")
        j = j + 1
        If Left$(nm, 1) = "!" Then
            nm = Mid$(nm, 2)
            If StrComp(nm, N_TIPKV, vbTextCompare) <> 0 Then Err.Raise vbObjectError + 9, , "Internal: key " & nm & " is marked EK-2 but has no EK-2 value."
            v(j) = spKv
        Else
            Set r = SrcCell(wb, nm, opt)
            If r Is Nothing Then
                v(j) = Empty
                AddWarn "A" & slot & ": " & wb.Name & " has no name " & nm & " (optional): left empty."
            Else
                v(j) = r.Cells(1, 1).Value
            End If
        End If
    Next i
    typ = CellTxt(v(KeyIx(N_TYPE)))
    For rr = 1 To N_LAY_ROWS
        For cc = 1 To N_LAY_COLS
            j = j + 1
            If rr <= UBound(spKh, 1) And cc <= UBound(spKh, 2) Then v(j) = spKh(rr, cc) Else v(j) = Empty
        Next cc
    Next rr
    For rr = N_LAY_ROWS + 1 To YG_NKH
        For cc = 1 To N_LAY_COLS
            v(KeyIx(N_LAYERS & " " & rr & "." & cc)) = spKh(rr, cc)
        Next cc
    Next rr
    Set r = SrcCell(wb, N_GAB, True)
    For i = 1 To N_GAB_N
        j = j + 1
        If r Is Nothing Then
            v(j) = Empty
        ElseIf i <= r.Cells.Count Then
            v(j) = r.Cells(i).Value
        Else
            v(j) = Empty
        End If
    Next i
    If r Is Nothing Then AddWarn "A" & slot & ": " & wb.Name & " has no name " & N_GAB & ": left empty."
    p = Split(G_LIST, ",")
    For i = 0 To UBound(p)
        j = j + 1
        Set r = SrcCell(wb, CStr(p(i)), True)
        If r Is Nothing Then v(j) = Empty Else v(j) = r.Cells(1, 1).Value
    Next i
    p = Split(KA_LIST2, ",")
    For i = 0 To UBound(p)
        j = j + 1
        Set r = SrcCell(wb, CStr(p(i)), True)
        If r Is Nothing Then
            v(j) = Empty
            AddWarn "A" & slot & ": " & wb.Name & " has no name " & p(i) & " (optional): left empty."
        Else
            v(j) = r.Cells(1, 1).Value
        End If
    Next i
    kv = v
End Sub

' EK-2 (stage B3): the values of its PY sheet (found by M_PY_GRUP, read past the used range: the last band's spacer
' column is empty) and its KIN_GRUP_TABLO
Private Sub ReadEk2(wbE As Workbook, ByRef eV As Variant, ByRef eCols As Long, ByRef tb As Variant, ByRef eSh As String)
    Dim nm As Name, hdr As Range, ws As Worksheet
    Set nm = WbName(wbE, N_PY)
    If nm Is Nothing Then Err.Raise vbObjectError + 30, , wbE.Name & " has no PY sheet (workbook name " & N_PY & "): choose the EK-2 workbook with the p-y bands."
    On Error Resume Next
    Set hdr = nm.RefersToRange
    On Error GoTo 0
    If hdr Is Nothing Then Err.Raise vbObjectError + 30, , "The name " & N_PY & " of " & wbE.Name & " does not point at cells (#REF?)."
    If hdr.Row <> ROW_PY_HDR Then Err.Raise vbObjectError + 31, , N_PY & " of " & wbE.Name & " points at row " & hdr.Row & "; the PY layout has the band numbers in row " & ROW_PY_HDR & "."
    Set ws = hdr.Worksheet
    eSh = ws.Name
    eCols = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If eCols < 1 Then eCols = 1
    eCols = eCols + PY_BW
    eV = ws.Range(ws.Cells(1, 1), ws.Cells(ROW_PY_LAST, eCols)).Value
    tb = Arr2(SrcCell(wbE, N_EK2_TAB, False))
    If UBound(tb, 2) < 5 Then Err.Raise vbObjectError + 32, , N_EK2_TAB & " of " & wbE.Name & " has no Kaynak / Kaynak grup no columns: install the EK-2 PY stage first."
End Sub

' the band of type kaType: the KIN_GRUP_TABLO row with Kaynak = kaType (one at most), its No in the M_PY_GRUP row;
' none = an empty band (warned)
Private Sub BandFromEk2(eV As Variant, ByVal eCols As Long, tb As Variant, ByVal eSh As String, ByVal kaType As String, ByVal slot As Long, ByRef pyV As Variant, ByRef has As Boolean, ByRef txt As String)
    Dim i As Long, nHit As Long, eNo As Long, c As Long, j As Long, r As Long, out() As Variant, v As Variant
    has = False: pyV = Empty: txt = ""
    For i = 1 To UBound(tb, 1)
        If StrComp(CellTxt(tb(i, 4)), kaType, vbTextCompare) = 0 And IsNumber(tb(i, 1)) Then nHit = nHit + 1: eNo = CLng(tb(i, 1))
    Next i
    If nHit > 1 Then Err.Raise vbObjectError + 33, , "EK-2 " & N_EK2_TAB & " holds Kaynak " & kaType & " in more than one row."
    If nHit = 0 Then
        AddWarn "A" & slot & ": EK-2 " & N_EK2_TAB & " has no row with Kaynak " & kaType & ": its band is empty."
        txt = "no EK-2 row for " & kaType
        Exit Sub
    End If
    For j = 1 To eCols
        v = eV(ROW_PY_HDR, j)
        If IsNumber(v) Then
            If CDbl(v) = eNo Then c = j: Exit For
        End If
    Next j
    If c = 0 Then
        AddWarn "A" & slot & ": EK-2 No " & eNo & " (" & kaType & ") has no band in " & eSh & " row " & ROW_PY_HDR & ": its band is empty."
        txt = "EK-2 No " & eNo & " (" & kaType & "), no band"
        Exit Sub
    End If
    If c + PY_BW - 1 > eCols Then Err.Raise vbObjectError + 34, , "The EK-2 band of No " & eNo & " (column " & c & ") is cut off at column " & eCols & "."
    ReDim out(1 To ROW_PY_LAST, 1 To PY_BW)
    For r = 1 To ROW_PY_LAST
        For j = 0 To PY_BW - 1
            out(r, j + 1) = eV(r, c + j)
        Next j
    Next r
    pyV = out
    has = True
    txt = "EK-2 No " & eNo & " (" & kaType & ", " & eSh & " column " & c & ")"
End Sub

' block A row A0+1 of the band: D / sX / sY (the EK2_PY geometry pull: KA_KAZIK_CAP, KA_KAZIK_ARALIK_BOYUNA, _ENINE) must
' be the KA file's own (the TEMEL_YAY_CEK 2026-12-11a rule); a difference stops the pull
Private Sub GeoCheck(ByVal slot As Long, ByVal kaType As String, pyV As Variant, kv As Variant, ByVal ek2Name As String)
    Dim m As Long, lab As Variant, nms As Variant, v As Variant, x As Double, mine As Double, one As String
    lab = Array("D", "sX", "sY")
    nms = Array("KA_KAZIK_CAP", "KA_KAZIK_ARALIK_BOYUNA", "KA_KAZIK_ARALIK_ENINE")
    For m = 0 To 2
        v = kv(KeyIx(CStr(nms(m))))
        If IsNumber(v) Then mine = CDbl(v) Else mine = 0
        v = pyV(PY_A0 + 1, 2 + 2 * m)
        If IsError(v) Then
            x = -1
        ElseIf IsNumber(v) Then
            x = CDbl(v)
        ElseIf CellTxt(v) = "" Then
            x = 0
        Else
            x = -1
        End If
        If x < 0 Or Abs(x - mine) > GEO_TOL Then one = one & IIf(one = "", "", ", ") & lab(m) & " " & IIf(x < 0, "'" & CellTxt(v) & "'", Trim$(Str$(x))) & " (KA " & nms(m) & " " & Trim$(Str$(mine)) & ")"
    Next m
    If one <> "" Then Err.Raise vbObjectError + 35, , "EK-2 (" & ek2Name & ") band of " & kaType & " differs from the KA file of A" & slot & ": " & one & ". Run 'Geometriyi kaynaktan cek' in EK-2, save it and pull again."
End Sub

' the EK-2 springs of one foundation (plan 3.7): the KIN_GRUP_TABLO row with Kaynak src (and Kaynak grup no grp when
' grp > 0), its spring group in KIN_YAY_GRUBU, the YAY_GRUP block of that number (M_YAY_GRUP row 2). kh(1..8, 1..2) =
' Alt / kh of rows 6-13, kv = the tip kv, nLay = the last filled kh row, txt = 'EK-2 No n, yay grubu g (YAY_GRUP column c)'.
' A missing row, map value or block stops with a Turkish message naming the EK-2 row.
Private Sub Ek2Spring(wbE As Workbook, ByVal src As String, ByVal grp As Double, ByVal who As String, ByRef kh As Variant, ByRef kv As Variant, ByRef nLay As Long, ByRef txt As String)
    Dim tR As Range, tb As Variant, mR As Range, kR As Range, ws As Worksheet, nm As Name
    Dim i As Long, hit As Long, nHit As Long, rowE As Long, mi As Long, mv As Variant, sg As Double, c As Long, lastC As Long, j As Long, n As Long
    Dim v As Variant, blk As Variant, a() As Variant, rowTxt As String
    Set tR = SrcCell(wbE, N_EK2_TAB, False)
    tb = Arr2(tR)
    For i = 1 To UBound(tb, 1)
        If StrComp(CellTxt(tb(i, 4)), src, vbTextCompare) = 0 And IsNumber(tb(i, 1)) Then
            If grp <= 0 Then
                nHit = nHit + 1: hit = i
            ElseIf IsNumber(tb(i, 5)) Then
                If CDbl(tb(i, 5)) = grp Then nHit = nHit + 1: hit = i
            End If
        End If
    Next i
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
    If Not IsNumber(mv) Then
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
        If IsNumber(v) Then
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

' number for messages (whole numbers without decimals)
Private Function JNum(ByVal x As Double) As String
    If x = Int(x) Then JNum = CStr(CLng(x)) Else JNum = Replace(CStr(x), ",", ".")
End Function

' this workbook's own value per key (part 3 column D): the G_ keys only, Empty elsewhere (the pier-table compare of the
' KA_ keys is a warning, see Compare)
Private Function MainValues() As Variant
    Dim v() As Variant, i As Long, r As Range, p As Variant, j As Long
    ReDim v(1 To nKeys)
    Set r = SrcCell(ThisWorkbook, N_GAB, True)
    If Not r Is Nothing Then
        For i = 1 To N_GAB_N
            j = KeyIx(N_GAB & " " & i)
            If i <= r.Cells.Count Then v(j) = r.Cells(i).Value
        Next i
    End If
    p = Split(G_LIST, ",")
    For i = 0 To UBound(p)
        Set r = SrcCell(ThisWorkbook, CStr(p(i)), True)
        If Not r Is Nothing Then v(KeyIx(CStr(p(i)))) = r.Cells(1, 1).Value
    Next i
    MainValues = v
End Function

' warnings: KA values against the main pier-table row of the abutment, G_ copies against the main G_ values
Private Sub Compare(ByVal slot As Long, kv As Variant, mainV As Variant)
    Dim t As Range, i As Long, rowIx As Long, p As Variant, nm As String, col As Long, j As Long, lab As String
    Set t = SrcCell(ThisWorkbook, N_PIERS, True)
    If t Is Nothing Then
        AddWarn "This workbook has no " & N_PIERS & ": the KA values of A" & slot & " were not compared with the pier table."
    Else
        For i = 1 To t.Rows.Count
            If UCase$(CellTxt(t.Cells(i, 1).Value)) = "A" & slot Then rowIx = i: Exit For
        Next i
        If rowIx = 0 Then
            AddWarn "The pier table " & N_PIERS & " of this workbook has no row A" & slot & ": the KA values were not compared with it."
        Else
            p = Split(PIER_CMP, ",")
            For i = 0 To UBound(p)
                nm = Split(CStr(p(i)), ":")(0): col = CLng(Split(CStr(p(i)), ":")(1))
                j = KeyIx(nm)
                If col <= t.Columns.Count Then
                    If Not SameVal(kv(j), t.Cells(rowIx, col).Value) Then AddWarn "A" & slot & ": " & nm & " = " & ShowV(kv(j)) & " in the KA file, " & ShowV(t.Cells(rowIx, col).Value) & " in this workbook's pier table (row A" & slot & ", column " & col & "): the KA file is pulled as it is."
                End If
            Next i
        End If
    End If
    For j = 1 To nKeys
        If Left$(keys(j), 2) = "G_" Then
            If Not SameVal(kv(j), mainV(j)) Then AddWarn "A" & slot & ": " & keys(j) & " = " & ShowV(kv(j)) & " in the KA file, " & ShowV(mainV(j)) & " here (DEGER CAGIR not run in the KA file since?)."
        End If
    Next j
End Sub

' ============================================================================
'  KA_YAY frame
' ============================================================================
Private Sub WriteFrame(ws As Worksheet)
    Dim a() As Variant, j As Long, h As Variant
    ws.Cells(1, 1).Value = "'" & SH_KY & U(": kenar ayak girdileri ve PY bantlar\u0131 (KA_YAY_CEK ile \u00E7ekilir, elle de\u011Fi\u015Ftirmeyin)")
    ws.Range(ws.Cells(ROW_STAMP - 1, 1), ws.Cells(ROW_STAMP - 1, NCOL_STAMP)).Value = StampHeader()
    ws.Range(ws.Cells(ROW_STAMP - 1, 1), ws.Cells(ROW_STAMP - 1, NCOL_STAMP)).Font.Bold = True
    ws.Cells(ROW_STAMP, 1).Value = "A1": ws.Cells(ROW_STAMP, 6).Value = "YOK"
    ws.Cells(ROW_STAMP + 1, 1).Value = "A2": ws.Cells(ROW_STAMP + 1, 6).Value = "YOK"
    h = HeaderRow(U("Ad|A1|A2|Bu dosya"), NCOL_K)
    ws.Range(ws.Cells(ROW_K_HDR, 1), ws.Cells(ROW_K_HDR, NCOL_K)).Value = h
    ws.Range(ws.Cells(ROW_K_HDR, 1), ws.Cells(ROW_K_HDR, NCOL_K)).Font.Bold = True
    ReDim a(1 To nKeys, 1 To 1)
    For j = 1 To nKeys
        a(j, 1) = "'" & keys(j)
    Next j
    ws.Range(ws.Cells(ROW_K0, 1), ws.Cells(ROW_K0 + nKeys - 1, 1)).Value = a
    ws.Cells(ROW_PY_HDR, 1).Value = 1: ws.Cells(ROW_PY_HDR, 2).Value = "'Kenar ayak A1"
    ws.Cells(ROW_PY_HDR, 1 + PY_BW).Value = 2: ws.Cells(ROW_PY_HDR, 2 + PY_BW).Value = "'Kenar ayak A2"
End Sub

' an existing KA_YAY must hold this module's frame: the part 3 header and the same keys in the same rows
Private Sub CheckFrame(ws As Worksheet)
    Dim j As Long
    If CellTxt(ws.Cells(ROW_K_HDR, 1).Value) <> "Ad" Then Err.Raise vbObjectError + 60, , SH_KY & " exists but row " & ROW_K_HDR & " is not this tool's key header: rename or delete that sheet, then pull again."
    ' the rows of the KA_LIST2 keys are empty in a sheet of an older version: name them
    For j = nKeysOld + 1 To nKeys
        If CellTxt(ws.Cells(ROW_K0 + j - 1, 1).Value) = "" Then ws.Cells(ROW_K0 + j - 1, 1).Value = "'" & keys(j)
    Next j
    For j = 1 To nKeys
        If StrComp(CellTxt(ws.Cells(ROW_K0 + j - 1, 1).Value), keys(j), vbTextCompare) <> 0 Then Err.Raise vbObjectError + 61, , SH_KY & " row " & ROW_K0 + j - 1 & " holds '" & CellTxt(ws.Cells(ROW_K0 + j - 1, 1).Value) & "', this version expects '" & keys(j) & "': delete the sheet " & SH_KY & " and pull both abutments again."
    Next j
End Sub

Private Function StampHeader() As Variant
    StampHeader = HeaderRow(U("Kenar ayak|KA dosyas\u0131|Kaydedilme|\u00C7ekilme|Ara\u00E7|Durum|PY band\u0131|EK-2 dosyas\u0131|EK-2 kaydedilme|Tip"), NCOL_STAMP)
End Function

Private Function SlotFilled(ByVal slot As Long) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SH_KY)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    SlotFilled = (CellTxt(ws.Cells(ROW_STAMP + slot - 1, 6).Value) <> "" And CellTxt(ws.Cells(ROW_STAMP + slot - 1, 6).Value) <> "YOK")
End Function

Private Function StampText(ws As Worksheet, ByVal slot As Long) As String
    Dim r As Long
    r = ROW_STAMP + slot - 1
    StampText = CellTxt(ws.Cells(r, 6).Value)
    If CellTxt(ws.Cells(r, 2).Value) <> "" Then StampText = StampText & ", " & Mid$(CellTxt(ws.Cells(r, 2).Value), InStrRev(CellTxt(ws.Cells(r, 2).Value), "\") + 1) & ", saved " & CellTxt(ws.Cells(r, 3).Text)
    If StampText = "" Then StampText = "empty"
End Function

' ============================================================================
'  band summary
' ============================================================================
Private Function BandInfo(pyV As Variant, ByVal has As Boolean) As String
    Dim n As Long, r As Long, i As Long, nPy As Long, nTz As Long, qz As Boolean, used As Boolean
    If Not has Then BandInfo = "no band": Exit Function
    For n = 1 To PY_NC
        r = PY_B0 + 1 + (n - 1) * PY_CR
        used = Filled(pyV(r + 1, 2))
        For i = 0 To PY_NPT - 1
            If Filled(pyV(r + 3 + i, 2)) Or Filled(pyV(r + 3 + i, 3)) Then used = True
        Next i
        If used Then nPy = nPy + 1
    Next n
    For n = 1 To PY_NL
        r = PY_C0 + 1 + (n - 1) * PY_LR
        used = Filled(pyV(r + 1, 2)) Or Filled(pyV(r + 1, 3))
        For i = 0 To PY_NTZ - 1
            If Filled(pyV(r + 3 + i, 2)) Or Filled(pyV(r + 3 + i, 3)) Then used = True
        Next i
        If used Then nTz = nTz + 1
    Next n
    r = PY_D0 + 1
    For i = 0 To PY_NQZ - 1
        If Filled(pyV(r + 3 + i, 2)) Or Filled(pyV(r + 3 + i, 3)) Then qz = True
    Next i
    BandInfo = IIf(nPy = 0, "EMPTY (no p-y curve)", nPy & " p-y curve(s)") & ", " & nTz & " t-z layer(s), Q-z " & IIf(qz, "filled", "empty")
End Function

Private Function BandHasPy(pyV As Variant, ByVal has As Boolean) As Boolean
    Dim n As Long, r As Long, i As Long
    If Not has Then Exit Function
    For n = 1 To PY_NC
        r = PY_B0 + 1 + (n - 1) * PY_CR
        If Filled(pyV(r + 1, 2)) Then BandHasPy = True: Exit Function
        For i = 0 To PY_NPT - 1
            If Filled(pyV(r + 3 + i, 2)) Or Filled(pyV(r + 3 + i, 3)) Then BandHasPy = True: Exit Function
        Next i
    Next n
End Function

' ============================================================================
'  source file
' ============================================================================
' default = the one 8'6*_<type>.xlsm next to this workbook; "" = cancelled
Private Function PickSource(ByVal slot As Long, ByVal kaType As String, ByVal bothEnds As Boolean) As String
    Dim fd As Object, def As String
    def = KaNextTo(kaType)
    If def = "" And ThisWorkbook.Path <> "" Then def = ThisWorkbook.Path & "\"
    PickSource = AppFile(IIf(bothEnds, "A1 ve A2", "A" & slot) & U(" kenar ayak dosyas\u0131 (tip ") & kaType & U("); iptal = oldu\u011Fu gibi kal\u0131r"), "*.xlsm;*.xlsx", def, "?8'6*_" & kaType & ".xlsm")
    If PickSource <> "?" Then Exit Function
    PickSource = ""
    Set fd = Application.FileDialog(FD_PICKER)
    With fd
        If bothEnds Then
            .Title = U("A1 ve A2 kenar ayak dosyas\u0131n\u0131 se\u00E7in (tip ") & kaType & U(", iki u\u00E7 da bu dosyadan; salt okunur a\u00E7\u0131l\u0131r; iptal = oldu\u011Fu gibi kal\u0131r)")
        Else
            .Title = U("A") & slot & U(" kenar ayak dosyas\u0131n\u0131 se\u00E7in (tip ") & kaType & U("; salt okunur a\u00E7\u0131l\u0131r; iptal = A") & slot & U(" oldu\u011Fu gibi kal\u0131r)")
        End If
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel", "*.xlsm;*.xlsx"
        If def <> "" Then .InitialFileName = def
        If .Show = -1 Then PickSource = CStr(.SelectedItems(1))
    End With
End Function

' the one 8'6*_<type>.xlsm next to this workbook (the EK2_PY rule); "" when there is none or more than one
Private Function KaNextTo(ByVal kaType As String) As String
    KaNextTo = OneNextTo("8'6*_" & kaType & ".xlsm")
End Function

' the one EK2_GEN_*.xlsm next to this workbook; "" when there is none or more than one
Private Function Ek2NextTo() As String
    Ek2NextTo = OneNextTo(EK2_PATTERN)
End Function

Private Function OneNextTo(ByVal pat As String) As String
    Dim f As String, n As Long, hit As String
    On Error Resume Next
    If ThisWorkbook.Path <> "" Then
        f = Dir$(ThisWorkbook.Path & "\" & pat)
        Do While f <> ""
            If Left$(f, 2) <> "~$" Then n = n + 1: hit = ThisWorkbook.Path & "\" & f
            f = Dir$()
        Loop
    End If
    Err.Clear
    On Error GoTo 0
    If n = 1 Then OneNextTo = hit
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
        .Title = U("EK-2 dosyas\u0131n\u0131 se\u00E7in (yay gruplar\u0131 ve kenar ayak p-y bantlar\u0131; salt okunur a\u00E7\u0131l\u0131r, kaydedilmeden kapat\u0131l\u0131r)")
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel", "*.xlsm;*.xlsx"
        If def <> "" Then .InitialFileName = def
        If .Show = -1 Then PickEk2 = CStr(.SelectedItems(1))
    End With
End Function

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
    Set ws = ThisWorkbook.Worksheets(SH_KY)
    On Error GoTo 0
    If ws Is Nothing Then
        For i = ThisWorkbook.Sheets.Count To 1 Step -1
            If ThisWorkbook.Sheets(i).Visible = xlSheetVisible Then Set lastVis = ThisWorkbook.Sheets(i): Exit For
        Next i
        If lastVis Is Nothing Then Err.Raise vbObjectError + 60, , "This workbook has no visible sheet to place " & SH_KY & " after."
        Set ws = ThisWorkbook.Worksheets.Add(After:=lastVis)
        ws.Name = SH_KY
        made = True
    End If
    Set TargetSheet = ws
End Function

Private Sub SetName(ByVal nm As String, r As Range)
    Dim old As Name
    Set old = WbName(ThisWorkbook, nm)
    If Not old Is Nothing Then old.Delete
    ThisWorkbook.Names.Add Name:=nm, RefersTo:="='" & Replace(r.Worksheet.Name, "'", "''") & "'!" & r.Address(True, True)
End Sub

Private Function HeaderRow(ByVal txt As String, ByVal n As Long) As Variant
    Dim p As Variant, a() As Variant, j As Long
    p = Split(txt, "|")
    If UBound(p) + 1 <> n Then Err.Raise vbObjectError + 62, , "Internal: header has " & UBound(p) + 1 & " fields, " & n & " expected."
    ReDim a(1 To 1, 1 To n)
    For j = 1 To n: a(1, j) = "'" & CStr(p(j - 1)): Next j
    HeaderRow = a
End Function

' copy of the 2-D array v with every text behind a leading apostrophe, so it is written as text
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
' the range of workbook name nm; optional = Nothing when missing, else raises
Private Function SrcCell(wb As Workbook, ByVal nm As String, ByVal optional_ As Boolean) As Range
    Dim n As Name
    Set n = WbName(wb, nm)
    If n Is Nothing Then
        If optional_ Then Exit Function
        Err.Raise vbObjectError + 70, , "Name " & nm & " missing in " & wb.Name & "."
    End If
    On Error Resume Next
    Set SrcCell = n.RefersToRange
    On Error GoTo 0
    If SrcCell Is Nothing Then Err.Raise vbObjectError + 71, , "Name " & nm & " of " & wb.Name & " does not point at cells (#REF?)."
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

' equal as numbers (1e-9 relative) or as trimmed texts (case ignored); two empties are equal
Private Function SameVal(ByVal a As Variant, ByVal b As Variant) As Boolean
    If IsError(a) Or IsError(b) Then Exit Function
    If IsNumber(a) And IsNumber(b) Then
        SameVal = (Abs(CDbl(a) - CDbl(b)) <= 0.000000001 * (1 + Abs(CDbl(b))))
    Else
        SameVal = (StrComp(CellTxt(a), CellTxt(b), vbTextCompare) = 0)
    End If
End Function

Private Function IsNumber(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbLong, vbInteger, vbCurrency, vbSingle: IsNumber = True
    End Select
End Function

Private Function ShowV(ByVal v As Variant) As String
    If IsError(v) Then ShowV = "(error)": Exit Function
    If IsEmpty(v) Then ShowV = "(empty)": Exit Function
    If IsNumber(v) Then ShowV = Trim$(Str$(CDbl(v))) Else ShowV = "'" & CellTxt(v) & "'"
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

Private Sub AddWarn(ByVal s As String)
    warnTxt = warnTxt & vbLf & "  " & s
End Sub

Private Function Ask(ByVal msg As String) As Long
    Dim r As Variant
    On Error Resume Next
    r = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PANEL.UiMsg", msg, vbYesNo + vbQuestion, MSG_TITLE)
    If Err.Number <> 0 Then
        Err.Clear
        r = MsgBox(msg, vbYesNo + vbQuestion, MSG_TITLE)
    End If
    Ask = CLng(r)
End Function

Private Sub WriteReport(ByVal path As String, ByVal s As String)
    Dim st As Object, f As Integer
    s = Replace(Replace(s, vbCrLf, vbLf), vbLf, vbCrLf)
    On Error Resume Next
    Set st = CreateObject("ADODB.Stream")
    If Not st Is Nothing Then
        st.Type = 2
        st.Charset = "utf-8"
        st.Open
        st.WriteText s
        st.SaveToFile path, 2
        st.Close
        If Err.Number = 0 Then Exit Sub
        Err.Clear
    End If
    On Error GoTo 0
    f = FreeFile
    Open path For Output As #f
    Print #f, s
    Close #f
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
