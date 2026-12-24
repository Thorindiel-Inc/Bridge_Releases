Attribute VB_Name = "GSD_OKU"
Option Explicit
' ============================================================================
'  GSD_OKU - results of MIDAS GSD (General Section Designer) into the data sheets of the 8'7 workbook (pier groups),
'  of the 8'8 workbook (foundation groups, see Foundation mode below) and of the 8'6 workbook (abutment piles).
'  Owner 2026-11-17. GSD has no API: the owner runs GSD for a pier group and exports its report to Excel
'  ('<pier runs>_Section<n>.xlsx', e.g. 'P2-P3,P16-P17_Section1.xlsx'); this macro copies the report into
'  the group's data sheet (MIDAS_<pier runs>, found by its group number in M_TESIR_NO) and replaces the
'  pictures. It writes nothing to the exports.
'
'  Macro window (MAKROLAR) > MIDAS sonuclari > GSD sonuclari, or GSD_OKU_AC.
'  Folder: asked on every run (folder picker; it starts at the folder of the last run of this session).
'  File of a group: the .xlsx whose name, spaces ignored, is the group's pier runs (OA_GRUP_TABLO, 2nd
'  column) followed by '_'. A group without a file is reported and skipped.
'  Groups: window field 'Gruplar' = Tumu (every group that has a file) or Secili gruplar (a tick list,
'  PANEL.UiTicks; with an older PANEL a typed list such as 1,3-5).
'  What is copied, export sheet -> area of the data sheet (sheet-level names, created at the default):
'     Property       -> M_GSD_OZELLIK  A1:X60     (rows 1-60 only: the rows below are the force rows)
'                       by block (2026-11-19, owner: P25 export with an extra '\u25A0 Rebar' material block moved
'                       every property 6 rows down): each block of the export ('1. Material', '\u25A0 Concrete',
'                       '2. Section', '\u25A0 Reinforcement', '\u25A0 General' ...) goes to the row of the same
'                       block on the template SABLON_MIDAS, the rows of a block past the next template block and
'                       blocks the template does not have are left out and named in the report (owner: the Rebar
'                       block stays out); the export is read down to '3. Design Load Combination'; the section
'                       picture moves with '2. Section'. Single-sheet mode has no template: see below.
'     P-M Curve      -> M_GSD_PM       Z1:AW33
'     My-Mz Curve    -> M_GSD_MM       AY1:BV29
'     P-My-Mz Curve  -> M_GSD_ORAN     BX1:CU3839 (the ratio table that Tablo 64 reads; it grows and shrinks)
'  Values only. A cell that holds a formula on the data sheet is never written. Old values of an area
'  that the export leaves empty are cleared. A value that would land inside a merged cell (not its first
'  cell) is counted and reported: the layout of the sheet differs from the export.
'  Pictures: the picture of each of the four export sheets replaces the picture(s) of its area on the data
'  sheet: at the export's own place in the area, or at the place of the old picture when that is close to it
'  (within 8 columns and 4 rows), and at the old width. Then the two figures of the group sheet (found by
'  M_AYAK_ZINCIR; areas M_GSD_SEKIL_PM and M_GSD_SEKIL_MM) are made again as pictures of the data sheet
'  cells (heading row + picture) and replace the old figures at their place and size.
'  Check: the design loads of the export (Property, '3. Design Load Combination') are compared with the
'  rows MIDAS_AYAK read (M_TESIR_BLOK) by name; differences are reported, nothing is stopped.
'  Stamp: M_GSD_DAMGA (file, its date, time of the read).
'  Test entry: GSD_OKU_RUN <folder>, <groups: empty = all, or 1,3-5>, <report file> (no questions).
'
'  Single-sheet mode (2026-11-17b, owner: abutment piles in the 8'6 workbook): a workbook without OA_GRUP_TABLO
'  and with a sheet MIDAS_CIKTISI_KAZIK reads one export into that sheet. The file is picked in a file dialog on
'  every run (pile exports are named e.g. A1_KAZIK_1AS.xlsx); the window field Gruplar is not used. Areas as above
'  except M_GSD_MM AY1:BV10086 and M_GSD_ORAN BX1:CU10086 (the pile export's My-Mz sheet has a long table; the
'  sheet's own ratio formulas read to row 10086). The loads are compared with M_TESIR_BLOK CW26:DE3839 (typed by
'  the owner until a pile-load reader exists); nothing is written there. No group-sheet figures: the P-M figure
'  of 2A_KAZIK is an Excel chart of the sheet's cells and follows by itself.
'  Property in this mode (2026-11-23a, owner: the sheet has the layout of the pier data sheets): the blocks of
'  the sheet itself are the template (its own headers with the square mark), so the Rebar block stays out and
'  the load table from row 62 is not touched. A sheet still in the layout before 2026-11 (no such headers) is
'  copied cell by cell as before; an export of that older layout is refused by a sheet of the new one.
'  The design-load check reads the export's header row, so both layouts are understood: one row per load
'  (No, Name, Pu, My, Mz, Vy, Vz, T) and two rows per load (Pu, My, Mz over Vy, Vz, T).
'  Test entry in this mode: GSD_OKU_RUN <export file>, "", <report file>.
'
'  Foundation mode (2026-11-27a, 8'8 foundation groups, docs/global-input/foundation-stage4-plan.md): a workbook with the
'  name T_GRUP_TABLO AND a sheet SABLON_MIDAS reads the GSD pile export of each foundation group into the group's data
'  sheet (MIDAS_<pier runs>, found by its group number in M_TESIR_NO). Modes are tried in this order: foundation, pier
'  groups (OA_GRUP_TABLO, 8'7), single sheet (8'6, and an 8'8 workbook still in the single-pier layout: it has
'  T_GRUP_TABLO but no SABLON_MIDAS).
'  Groups: T_GRUP_TABLO, row k = group k, 2nd column = pier runs. File of a group: '<pier runs>_KAZIK*.xlsx' in the
'  folder, spaces ignored (e.g. 'P2-P3,P16-P17_KAZIK_1AS.xlsx'); a picked group without one gets a file dialog whose
'  title names the group (Cancel skips the group, with a line), so its file may sit in any folder. A group whose Temel
'  Tip (column 7 of G_AYAK_TABLOSU, group from T_GRUP_NO beside it) is YUZEYSEL has no piles and is skipped with a line;
'  a group without a data sheet is skipped ('Temel grubu sayfalari' of TEMEL_GRUP makes it). Areas, Property blocks
'  (template SABLON_MIDAS) and pictures as in the 8'7 mode; no figures on the group sheet (its P-M chart reads the data
'  sheet); the loads are compared with the rows MIDAS_KAZIK wrote (M_TESIR_BLOK).
'  Test entry in this mode: GSD_OKU_RUN <folder or "">, <groups>, <report file>; groups = "" (every piled group, one
'  without a file in the folder is skipped with a line), "1,3-5", or "k=<file>" (group k reads that file; a name without
'  a folder is taken from <folder>); several items joined by '|', e.g. "2=C:\x\P2-P3,P16-P17_KAZIK_1AS.xlsx|5".
'  All modes: a sheet named SABLON_... (a template) is never taken for a group's data sheet.
' ============================================================================

Private Const SCRIPT_ID As String = "gsd-report-reader"
Private Const SCRIPT_VERSION As String = "2026-12-24a"
Private Const SCRIPT_CHANGELOG As String = "P-M and My-Mz pictures of a group sheet stay inside their rows: on a new sheet they could land lower and cover the next heading. 2026-12-19a: Run from the project input app, the app gives the file (the Excel file window stays for every other start)."
Private Const SCRIPT_NEEDS As String = "midas-core"   ' UPDATE adds this module when the workbook lacks it
' macro-window row(s) of this module (PANEL reads them): order|group|title|macro|sheet|text|fields[|modules]
'@TOOL 86|MIDAS sonu\u00E7lar\u0131|GSD sonu\u00E7lar\u0131|GSD_OKU_AC||GSD'nin Excel'e aktard\u0131\u011F\u0131 raporlar\u0131 grubun MIDAS_<grup> veri sayfas\u0131na okur: kesit \u00F6zellikleri, P-M ve My-Mz e\u011Frileri, oran tablosu ve resimler. Klas\u00F6r her \u00E7al\u0131\u015Ft\u0131rmada sorulur. Ayak dosyas\u0131 (8'7): <ayaklar>_Section1.xlsx, grup sayfas\u0131ndaki iki grafi\u011Fi de yeniler. Temel dosyas\u0131 (8'8): <ayaklar>_KAZIK*.xlsx, dosyas\u0131 bulunmayan grup i\u00E7in dosya sorulur, Y\u00DCZEYSEL gruplar atlan\u0131r. Kenar ayak dosyas\u0131: kaz\u0131k raporu (dosya sorulur) MIDAS_CIKTISI_KAZIK sayfas\u0131na, Gruplar alan\u0131 kullan\u0131lmaz. GSD dosyalar\u0131na bir \u015Fey yazmaz.|grup~Gruplar~c~T\u00FCm\u00FC/Se\u00E7ili gruplar

Private Const MSG_TITLE As String = "GSD_OKU"
Private Const N_GTAB As String = "OA_GRUP_TABLO"
Private Const M_DATA_NO As String = "M_TESIR_NO"
Private Const M_CHAIN As String = "M_AYAK_ZINCIR"
Private Const GROUP_TPL As String = "SABLON_AYAK"
Private Const SINGLE_SHEET As String = "MIDAS_CIKTISI_KAZIK"   ' data sheet of a workbook without pier groups (8'6 abutment piles)
Private Const SH_PROP As String = "Property"
Private Const SH_PM As String = "P-M Curve"
Private Const SH_MM As String = "My-Mz Curve"
Private Const SH_RATIO As String = "P-My-Mz Curve"
Private Const LOAD_TOL As Double = 0.02       ' kN, kN.m: design load of the export against the MIDAS_AYAK row
Private Const PIC_TYPE As Long = 13           ' msoPicture
Private Const PIC_LINKED As Long = 11         ' msoLinkedPicture
Private Const NEAR_COLS As Long = 8           ' an old picture this close to the export's place keeps its place
Private Const NEAR_ROWS As Long = 4
Private Const PIC_COLS As Long = 16           ' a curve picture spans the first 16 columns of its sheet (A:P), the table follows
Private Const DATA_TPL As String = "SABLON_MIDAS"   ' data-sheet template: the rows of the Property blocks
Private Const TPL_PFX As String = "SABLON_"         ' template sheets: never a group's data sheet
Private Const N_TTAB As String = "T_GRUP_TABLO"     ' 8'8 foundation groups (with a sheet DATA_TPL: foundation mode)
Private Const N_TGRP As String = "T_GRUP_NO"        ' 8'8: group number of each row of the pier table
Private Const N_PIERS As String = "G_AYAK_TABLOSU"
Private Const COL_TYPE As Long = 7                  ' pier table: Temel Tip (KAZIKLI / YUZEYSEL)
Private Const TYPE_SHALLOW As String = "YUZEYSEL"
Private Const PILE_TAG As String = "_KAZIK"         ' foundation mode: file of a group = <pier runs>_KAZIK*.xlsx

Private mScripted As Boolean
Private mLog As String
Private mLastFolder As String
Private mLastW As Double                      ' width of the last picture that took an old picture's width
Private mSingle As Boolean                    ' single-sheet mode (no pier groups)
Private mPile As Boolean                      ' foundation mode (8'8 foundation groups)

' ============================================================================
Public Sub GSD_OKU_AC()
    Dim s As String
    mScripted = False
    s = RunPull("", "")
    UiMsg s, IIf(Left$(s, 8) = "STOPPED:", vbExclamation, vbInformation), MSG_TITLE
End Sub

Public Sub GSD_OKU_RUN(ByVal folder As String, ByVal groups As String, ByVal reportFile As String)
    mScripted = True
    WriteText reportFile, RunPull(folder, groups)
End Sub

' ============================================================================
Private Function RunPull(ByVal folder As String, ByVal groups As String) As String
    Dim wb As Workbook, gt As Variant, nG As Long, k As Long, files() As String, pick() As Boolean, nFile As Long, nPick As Long
    Dim s As String, sumTxt As String, cm As Long, act As Object, nOk As Long, one As String
    On Error GoTo Fail
    mLog = ""
    Set wb = ThisWorkbook
    ' modes in this order: foundation groups (8'8), pier groups (8'7), single sheet (8'6; an 8'8 in the single-pier layout)
    mPile = HasName(wb, N_TTAB) And HasSheet(wb, DATA_TPL)
    If mPile Then mSingle = False: RunPull = RunPile(wb, folder, groups): Exit Function
    mSingle = Not HasName(wb, N_GTAB)
    If mSingle Then RunPull = RunSingle(wb, folder): Exit Function
    gt = NmRange(wb, N_GTAB).Value
    nG = UBound(gt, 1)

    ' ---- folder ----
    If Not mScripted Then
        folder = AskFolder(wb)
        If Len(folder) = 0 Then RunPull = "STOPPED: no folder chosen: nothing was read.": Exit Function
    End If
    If Right$(folder, 1) = "\" Then folder = Left$(folder, Len(folder) - 1)
    If Len(Dir$(folder, vbDirectory)) = 0 Then RunPull = "STOPPED: folder not found: " & folder: Exit Function
    mLastFolder = folder

    ' ---- file of each group ----
    ReDim files(1 To nG): ReDim pick(1 To nG)
    nFile = MatchFiles(folder, gt, nG, files)
    If nFile = 0 Then RunPull = "STOPPED: no GSD export of a pier group in " & folder & " (expected '<pier runs>_Section1.xlsx', e.g. '" & FirstGroupName(gt, nG) & "_Section1.xlsx').": Exit Function

    ' ---- groups to read ----
    If mScripted Then
        If Len(Trim$(groups)) = 0 Then
            For k = 1 To nG: pick(k) = (Len(files(k)) > 0): Next k
        Else
            ParseList groups, nG, pick
        End If
        For k = 1 To nG
            If Len(CellTxt(gt(k, 2))) = 0 Then pick(k) = False
        Next k
    Else
        If UiIdx("grup", 1) = 2 Then
            If Not AskGroups(wb, gt, nG, files, pick) Then RunPull = "STOPPED: nothing was read.": Exit Function
        Else
            For k = 1 To nG: pick(k) = (Len(files(k)) > 0): Next k
        End If
    End If
    For k = 1 To nG
        If pick(k) Then
            If Len(files(k)) = 0 Then
                mLog = mLog & "Group " & k & " (" & CellTxt(gt(k, 2)) & "): no export file in the folder, skipped." & vbCrLf
                pick(k) = False
            Else
                nPick = nPick + 1
            End If
        End If
    Next k
    If nPick = 0 Then RunPull = "STOPPED: no picked group has an export file." & vbCrLf & mLog: Exit Function

    If Not mScripted Then
        s = "Folder: " & folder & vbCrLf & "Groups:"
        For k = 1 To nG
            If pick(k) Then s = s & vbCrLf & "  " & k & "  " & CellTxt(gt(k, 2)) & "  <-  " & files(k)
        Next k
        s = s & vbCrLf & vbCrLf & "The GSD values and pictures of these groups are replaced on their data sheets. Continue?"
        If UiMsg(s, vbOKCancel + vbQuestion, MSG_TITLE) <> vbOK Then RunPull = "STOPPED: nothing was read.": Exit Function
    End If

    ' ---- read ----
    Set act = ActiveSheet
    cm = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    For k = 1 To nG
        If pick(k) Then
            If UiStopped() Then mLog = mLog & "Stopped by the user before group " & k & "." & vbCrLf: Exit For
            Logp "GSD: group " & k & " (" & CellTxt(gt(k, 2)) & ")"
            one = PullGroup(wb, k, CellTxt(gt(k, 2)), folder & "\" & files(k))
            If Left$(one, 5) <> "FAIL:" Then nOk = nOk + 1
            sumTxt = sumTxt & one & vbCrLf
        End If
    Next k
    Application.Calculation = cm
    Application.Calculate
    On Error Resume Next
    act.Parent.Activate
    act.Activate
    On Error GoTo Fail
    Application.ScreenUpdating = True
    RunPull = "Done. Folder: " & folder & vbCrLf & nOk & " of " & nPick & " groups read." & vbCrLf & sumTxt & mLog
    Exit Function
Fail:
    s = Err.Description
    On Error Resume Next
    If cm <> 0 Then Application.Calculation = cm
    Application.ScreenUpdating = True
    RunPull = "STOPPED: " & s & IIf(Len(sumTxt) > 0, vbCrLf & sumTxt, "") & IIf(Len(mLog) > 0, vbCrLf & mLog, "")
End Function

' one group: its export into its data sheet; returns the summary line ("FAIL: ..." when it could not be read)
Private Function PullGroup(wb As Workbook, ByVal k As Long, ByVal gName As String, ByVal path As String) As String
    Dim ds As Worksheet
    Set ds = DataSheetOf(wb, k)
    If ds Is Nothing Then PullGroup = "FAIL: group " & k & " (" & gName & "): no data sheet: run 'Ayak grubu sayfalari' (ORTA_AYAK) first": Exit Function
    PullGroup = PullSheet(wb, ds, k, path, "group " & k & " (" & gName & ")")
End Function

' one export into one data sheet; k > 0: the two figures of group k's sheet are made again
Private Function PullSheet(wb As Workbook, ds As Worksheet, ByVal k As Long, ByVal path As String, ByVal tag As String) As String
    Dim gs As Worksheet, xb As Workbook, s As String, note As String, ev As Boolean
    Dim pPM As Object, pMM As Object, st As Range, w As Object, pMap As Variant, pShift As Long
    On Error GoTo Fail
    mLastW = 0
    ev = Application.EnableEvents
    Application.EnableEvents = False
    Set xb = Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    Application.EnableEvents = ev
    For Each w In xb.Windows: w.Visible = False: Next w
    If Not HasSheet(xb, SH_PROP) Or Not HasSheet(xb, SH_PM) Or Not HasSheet(xb, SH_MM) Or Not HasSheet(xb, SH_RATIO) Then
        Err.Raise vbObjectError + 22, , "not a GSD report export (sheets " & SH_PROP & ", " & SH_PM & ", " & SH_MM & ", " & SH_RATIO & " expected)"
    End If

    ' ---- values ----
    pMap = PropMap(wb, xb.Worksheets(SH_PROP), McAnchor(ds, "M_GSD_OZELLIK", "A1:X60", True), pShift, note)
    s = "prop " & CopyBlock(xb.Worksheets(SH_PROP), McAnchor(ds, "M_GSD_OZELLIK", "A1:X60", True), False, note, pMap)
    s = s & ", P-M " & CopyBlock(xb.Worksheets(SH_PM), McAnchor(ds, "M_GSD_PM", "Z1:AW33", True), True, note)
    s = s & ", My-Mz " & CopyBlock(xb.Worksheets(SH_MM), AreaMM(ds), True, note)
    s = s & ", ratios " & CopyBlock(xb.Worksheets(SH_RATIO), AreaOran(ds), True, note)

    ' ---- pictures of the data sheet ----
    SwapPicture xb.Worksheets(SH_PROP), ds, McAnchor(ds, "M_GSD_OZELLIK", "A1:X60", True), "GSD_KESIT", note, 0, pShift
    Set pPM = SwapPicture(xb.Worksheets(SH_PM), ds, McAnchor(ds, "M_GSD_PM", "Z1:AW33", True), "GSD_PM", note, PIC_COLS)
    Set pMM = SwapPicture(xb.Worksheets(SH_MM), ds, AreaMM(ds), "GSD_MM", note, PIC_COLS)
    SwapPicture xb.Worksheets(SH_RATIO), ds, AreaOran(ds), "GSD_PMM", note

    ' ---- design loads against the force block ----
    note = note & CheckLoads(xb.Worksheets(SH_PROP), ds)

    ' ---- stamp ----
    Set st = McAnchor(ds, "M_GSD_DAMGA", "DG5", True)
    If Len(CellTxt(st.Offset(0, -1).Value)) = 0 Then st.Offset(0, -1).Value = "GSD"
    st.Value = Mid$(path, InStrRev(path, "\") + 1) & " | " & Format$(FileDateTime(path), "yyyy-mm-dd hh:nn") & " | " & Format$(Now, "yyyy-mm-dd hh:nn")
    xb.Close SaveChanges:=False
    Set xb = Nothing

    ' ---- the two figures of the group sheet ----
    If k > 0 Then
        Set gs = GroupSheetOf(wb, k)
        If gs Is Nothing Then
            note = note & "  no group sheet: figures not renewed." & vbCrLf
        Else
            ds.Calculate
            GroupFigure ds, pPM, McAnchor(ds, "M_GSD_PM", "Z1:AW33", True), gs, "M_GSD_SEKIL_PM", "B216:L230", "GSD_PM", note
            GroupFigure ds, pMM, AreaMM(ds), gs, "M_GSD_SEKIL_MM", "M216:X230", "GSD_MM", note
        End If
    End If
    PullSheet = ds.Name & ": " & s & IIf(Len(note) > 0, vbCrLf & note, "")
    If Right$(PullSheet, 2) = vbCrLf Then PullSheet = Left$(PullSheet, Len(PullSheet) - 2)
    Exit Function
Fail:
    s = Err.Description
    On Error Resume Next
    Application.EnableEvents = True
    If Not xb Is Nothing Then xb.Close SaveChanges:=False
    PullSheet = "FAIL: " & tag & ": " & s
End Function

' single-sheet mode: one export (picked in a file dialog; the test entry passes it) into SINGLE_SHEET
Private Function RunSingle(wb As Workbook, ByVal path As String) As String
    Dim ds As Worksheet, s As String, cm As Long, act As Object
    On Error GoTo Fail
    If Not HasSheet(wb, SINGLE_SHEET) Then RunSingle = "STOPPED: this workbook has no pier groups (" & N_GTAB & ") and no sheet " & SINGLE_SHEET & ": nothing to read into.": Exit Function
    Set ds = wb.Worksheets(SINGLE_SHEET)
    If Not mScripted Then
        path = AskFile(wb)
        If Len(path) = 0 Then RunSingle = "STOPPED: no file chosen: nothing was read.": Exit Function
    End If
    If Len(path) = 0 Then RunSingle = "STOPPED: no export file given.": Exit Function
    If Len(Dir$(path)) = 0 Then RunSingle = "STOPPED: file not found: " & path: Exit Function
    mLastFolder = Left$(path, InStrRev(path, "\") - 1)
    If Not mScripted Then
        s = "File: " & path & vbCrLf & vbCrLf & "The GSD values and pictures of sheet " & ds.Name & " are replaced. Continue?"
        If UiMsg(s, vbOKCancel + vbQuestion, MSG_TITLE) <> vbOK Then RunSingle = "STOPPED: nothing was read.": Exit Function
    End If
    Set act = ActiveSheet
    cm = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Logp "GSD: " & ds.Name
    s = PullSheet(wb, ds, 0, path, ds.Name)
    Application.Calculation = cm
    Application.Calculate
    On Error Resume Next
    act.Parent.Activate
    act.Activate
    On Error GoTo Fail
    Application.ScreenUpdating = True
    RunSingle = IIf(Left$(s, 5) = "FAIL:", "STOPPED: ", "Done. ") & "File: " & path & vbCrLf & s & IIf(Len(mLog) > 0, vbCrLf & mLog, "")
    Exit Function
Fail:
    s = Err.Description
    On Error Resume Next
    If cm <> 0 Then Application.Calculation = cm
    Application.ScreenUpdating = True
    RunSingle = "STOPPED: " & s
End Function

' foundation mode (8'8): the pile export of each picked foundation group into its data sheet; files(k) = full path
Private Function RunPile(wb As Workbook, ByVal folder As String, ByVal groups As String) As String
    Dim gt As Variant, nG As Long, k As Long, files() As String, pick() As Boolean, tps() As String, ds() As Worksheet
    Dim nPick As Long, s As String, sumTxt As String, cm As Long, act As Object, nOk As Long, one As String, gNm As String
    On Error GoTo Fail
    gt = NmRange(wb, N_TTAB).Value
    nG = UBound(gt, 1)
    ReDim files(1 To nG): ReDim pick(1 To nG): ReDim ds(1 To nG)
    tps = GroupTypes(wb, nG)

    ' ---- folder (scripted: may be empty when every group is given with its file) ----
    If Not mScripted Then
        folder = AskFolder(wb, U("GSD kaz\u0131k raporlar\u0131n\u0131n klas\u00F6r\u00FC (<ayaklar>_KAZIK*.xlsx)"))
        If Len(folder) = 0 Then RunPile = "STOPPED: no folder chosen: nothing was read.": Exit Function
    End If
    If Right$(folder, 1) = "\" Then folder = Left$(folder, Len(folder) - 1)
    If Len(folder) > 0 Then
        If Len(Dir$(folder, vbDirectory)) = 0 Then RunPile = "STOPPED: folder not found: " & folder: Exit Function
        mLastFolder = folder
        MatchFiles folder, gt, nG, files, PILE_TAG
    End If

    ' ---- groups to read ----
    If mScripted Then
        If Len(Trim$(groups)) = 0 Then
            For k = 1 To nG: pick(k) = True: Next k
        Else
            ParsePileList groups, folder, nG, pick, files
        End If
    Else
        If UiIdx("grup", 1) = 2 Then
            If Not AskGroups(wb, gt, nG, files, pick, tps) Then RunPile = "STOPPED: nothing was read.": Exit Function
        Else
            For k = 1 To nG: pick(k) = True: Next k
        End If
    End If
    For k = 1 To nG
        If pick(k) Then
            gNm = CellTxt(gt(k, 2))
            If Len(gNm) = 0 Then
                pick(k) = False
            ElseIf tps(k) = TYPE_SHALLOW Then
                mLog = mLog & "Group " & k & " (" & gNm & "): YUZEYSEL foundation, no piles: skipped." & vbCrLf
                pick(k) = False
            Else
                Set ds(k) = DataSheetOf(wb, k)
                If ds(k) Is Nothing Then
                    mLog = mLog & "Group " & k & " (" & gNm & "): no data sheet: run 'Temel grubu sayfalari' (TEMEL_GRUP) first; skipped." & vbCrLf
                    pick(k) = False
                Else
                    If Len(files(k)) > 0 Then
                        If Len(Dir$(files(k))) = 0 Then
                            mLog = mLog & "Group " & k & " (" & gNm & "): file not found: " & files(k) & ", skipped." & vbCrLf
                            files(k) = ""
                            pick(k) = False
                        End If
                    ElseIf Not mScripted Then
                        files(k) = AskFile(wb, U("GSD kaz\u0131k raporu: grup ") & k & " (" & gNm & ")")
                        If Len(files(k)) = 0 Then mLog = mLog & "Group " & k & " (" & gNm & "): no file chosen, skipped." & vbCrLf: pick(k) = False
                    Else
                        mLog = mLog & "Group " & k & " (" & gNm & "): no export file in the folder, skipped." & vbCrLf
                        pick(k) = False
                    End If
                End If
            End If
            If pick(k) Then nPick = nPick + 1
        End If
    Next k
    If nPick = 0 Then RunPile = "STOPPED: no picked foundation group has an export file." & vbCrLf & mLog: Exit Function

    If Not mScripted Then
        s = "Folder: " & folder & vbCrLf & "Groups:"
        For k = 1 To nG
            If pick(k) Then s = s & vbCrLf & "  " & k & "  " & CellTxt(gt(k, 2)) & "  <-  " & ShownPath(files(k), folder)
        Next k
        If Len(mLog) > 0 Then s = s & vbCrLf & vbCrLf & mLog
        s = s & vbCrLf & vbCrLf & "The GSD values and pictures of these groups are replaced on their data sheets. Continue?"
        If UiMsg(s, vbOKCancel + vbQuestion, MSG_TITLE) <> vbOK Then RunPile = "STOPPED: nothing was read.": Exit Function
    End If

    ' ---- read (no group-sheet figures: k = 0) ----
    Set act = ActiveSheet
    cm = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    For k = 1 To nG
        If pick(k) Then
            If UiStopped() Then mLog = mLog & "Stopped by the user before group " & k & "." & vbCrLf: Exit For
            Logp "GSD: group " & k & " (" & CellTxt(gt(k, 2)) & ")"
            one = PullSheet(wb, ds(k), 0, files(k), "group " & k & " (" & CellTxt(gt(k, 2)) & ")")
            If Left$(one, 5) <> "FAIL:" Then nOk = nOk + 1
            sumTxt = sumTxt & one & vbCrLf
        End If
    Next k
    Application.Calculation = cm
    Application.Calculate
    On Error Resume Next
    act.Parent.Activate
    act.Activate
    On Error GoTo Fail
    Application.ScreenUpdating = True
    RunPile = "Done. " & IIf(Len(folder) > 0, "Folder: " & folder, "Files as given") & vbCrLf & nOk & " of " & nPick & " foundation groups read." & vbCrLf & sumTxt & mLog
    Exit Function
Fail:
    s = Err.Description
    On Error Resume Next
    If cm <> 0 Then Application.Calculation = cm
    Application.ScreenUpdating = True
    RunPile = "STOPPED: " & s & IIf(Len(sumTxt) > 0, vbCrLf & sumTxt, "") & IIf(Len(mLog) > 0, vbCrLf & mLog, "")
End Function

' a file inside the folder by its name, any other by its full path
Private Function ShownPath(ByVal path As String, ByVal folder As String) As String
    ShownPath = path
    If Len(folder) > 0 Then
        If StrComp(Left$(path, Len(folder) + 1), folder & "\", vbTextCompare) = 0 Then ShownPath = Mid$(path, Len(folder) + 2)
    End If
End Function

' areas whose default differs in single-sheet mode (the default is used only when the sheet lacks the name)
Private Function AreaMM(ds As Worksheet) As Range
    If mSingle Then
        Set AreaMM = McAnchor(ds, "M_GSD_MM", "AY1:BV10086", True)
    ElseIf mPile Then
        Set AreaMM = McAnchor(ds, "M_GSD_MM", "AY1:BV3839", True)
    Else
        Set AreaMM = McAnchor(ds, "M_GSD_MM", "AY1:BV29", True)
    End If
End Function

Private Function AreaOran(ds As Worksheet) As Range
    If mSingle Then
        Set AreaOran = McAnchor(ds, "M_GSD_ORAN", "BX1:CU10086", True)
    Else
        Set AreaOran = McAnchor(ds, "M_GSD_ORAN", "BX1:CU3839", True)
    End If
End Function

' values of the export sheet into the area (same cell positions). fit True: the export must fit the area;
' False: rows of the export below the area are not read (Property: the design loads). Returns 'n cells'.
' rowMap (Property, PropMap): row r of the area takes export row rowMap(r) (0 = none, the row is cleared).
Private Function CopyBlock(src As Worksheet, area As Range, ByVal fit As Boolean, ByRef note As String, Optional ByVal rowMap As Variant) As String
    Dim nR As Long, nC As Long, nAll As Long, lastT As Long, sv As Variant, tf As Variant, f As Range
    Dim r As Long, c As Long, v As Variant, cur As String, tgt As Range, nW As Long, nClr As Long, nKeep As Long, nLay As Long, isF As Boolean
    Dim ex As Variant, nE As Long
    nC = area.Columns.Count
    With src.UsedRange
        nR = .Row + .Rows.Count - 1
        If .Column + .Columns.Count - 1 > nC Then note = note & "  " & src.Name & ": columns right of " & nC & " not read." & vbCrLf
    End With
    If IsArray(rowMap) Then
        nE = nR
        nR = area.Rows.Count
        ex = src.Range(src.Cells(1, 1), src.Cells(nE, nC)).Value
        ReDim sv(1 To nR, 1 To nC)
        For r = 1 To nR
            If rowMap(r) > 0 And rowMap(r) <= nE Then
                For c = 1 To nC: sv(r, c) = ex(rowMap(r), c): Next c
            End If
        Next r
    Else
        If nR > area.Rows.Count Then
            If fit Then Err.Raise vbObjectError + 23, , src.Name & ": " & nR & " rows, the area " & area.Address(False, False) & " holds " & area.Rows.Count
            nR = area.Rows.Count
        End If
        sv = src.Range(src.Cells(1, 1), src.Cells(nR, nC)).Value
    End If
    Set f = area.Find(What:="*", LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If Not f Is Nothing Then lastT = f.Row - area.Row + 1
    nAll = IIf(lastT > nR, lastT, nR)
    tf = area.Resize(nAll).Formula
    For r = 1 To nAll
        For c = 1 To nC
            If r <= nR Then v = sv(r, c) Else v = Empty
            If IsError(v) Then v = Empty
            If IsError(tf(r, c)) Then cur = "" Else cur = CStr(tf(r, c))
            If Not IsEmpty(v) Then
                If VarType(v) = vbString Then
                    If Len(v) = 0 Then v = Empty
                End If
            End If
            If IsEmpty(v) And Len(cur) = 0 Then
                ' nothing on either side
            Else
                Set tgt = area.Cells(r, c)
                isF = False
                If Left$(cur, 1) = "=" And Len(cur) > 1 Then isF = tgt.HasFormula
                If isF Then
                    If Not IsEmpty(v) Then nKeep = nKeep + 1
                ElseIf tgt.MergeCells And tgt.Address <> tgt.MergeArea.Cells(1, 1).Address Then
                    If Not IsEmpty(v) Then nLay = nLay + 1
                ElseIf IsEmpty(v) Then
                    tgt.MergeArea.ClearContents
                    nClr = nClr + 1
                Else
                    If VarType(v) = vbString Then
                        If Left$(v, 1) = "=" Or Left$(v, 1) = "'" Then v = "'" & v
                    End If
                    tgt.Value = v
                    nW = nW + 1
                End If
            End If
        Next c
    Next r
    If nKeep > 0 Then note = note & "  " & src.Name & ": " & nKeep & " cells hold a formula on the data sheet and were kept." & vbCrLf
    If nLay > 0 Then note = note & "  " & src.Name & ": " & nLay & " values fall inside merged cells of the data sheet and were not written (its layout differs from the export)." & vbCrLf
    CopyBlock = nW & IIf(nClr > 0, " (-" & nClr & ")", "")
End Function

' Property rows by block: returns rowMap(1 To area rows) = export row for each row of the area (0 = none), or
' Empty when there is no template (single-sheet mode on a sheet in the older layout: cell by cell as before). rowShift = export row of
' '2. Section' minus its template row (the section picture moves with it).
Private Function PropMap(wb As Workbook, src As Worksheet, area As Range, ByRef rowShift As Long, ByRef note As String) As Variant
    Dim tpl As Worksheet, ta As Range, th As Object, eh As Object, tKeys() As String, tRows() As Long, nT As Long
    Dim m() As Long, nA As Long, lastE As Long, e As Long, k As Variant, cur As String, d As Long, nxt As Long, i As Long
    Dim leftOut As String, cut As Long
    rowShift = 0
    If mSingle Then
        Set tpl = area.Worksheet
        Set ta = area
    Else
        If Not HasSheet(wb, DATA_TPL) Then Exit Function
        Set tpl = wb.Worksheets(DATA_TPL)
        On Error Resume Next
        Set ta = tpl.Names("M_GSD_OZELLIK").RefersToRange
        On Error GoTo 0
        If ta Is Nothing Then Set ta = tpl.Range(area.Address)
    End If
    nA = area.Rows.Count
    Set th = BlockRows(tpl, ta.Row, ta.Row + nA - 1, ta.Column, ta.Columns.Count, ta.Row - 1)
    If th.Count = 0 Then Exit Function
    If mSingle Then If Not HasMarkBlock(th) Then Exit Function      ' sheet in the layout before 2026-11
    With src.UsedRange
        lastE = .Row + .Rows.Count - 1
    End With
    Set eh = BlockRows(src, 1, lastE, 1, area.Columns.Count, 0)
    If mSingle Then If Not HasMarkBlock(eh) Then Err.Raise vbObjectError + 24, , "the export has the older GSD layout (no block headers with the square mark), the sheet " & tpl.Name & " the newer one"
    ' the export's property part ends above '3. Design Load Combination'
    For Each k In eh.keys
        If Left$(k, 2) = "3." Then
            If eh(k) - 1 < lastE Then lastE = eh(k) - 1
        End If
    Next k
    ' template blocks in row order
    nT = th.Count
    ReDim tKeys(1 To nT): ReDim tRows(1 To nT)
    i = 0
    For Each k In th.keys
        i = i + 1: tKeys(i) = k: tRows(i) = th(k)
    Next k
    ReDim m(1 To nA)
    cur = ""
    For e = 1 To lastE
        For Each k In eh.keys
            If eh(k) = e Then cur = k
        Next k
        If cur = "" Then
            d = e
            nxt = nA + 1
            If nT > 0 Then nxt = tRows(1)
        ElseIf th.Exists(cur) Then
            d = th(cur) + (e - eh(cur))
            nxt = nA + 1
            For i = 1 To nT
                If tRows(i) > th(cur) And tRows(i) < nxt Then nxt = tRows(i)
            Next i
        Else
            d = 0
            If InStr(1, leftOut & "|", "|" & cur & "|") = 0 Then leftOut = leftOut & "|" & cur
        End If
        If d >= 1 And d < nxt And d <= nA Then
            m(d) = e
        ElseIf d <> 0 Then
            If RowHasValue(src, e, area.Columns.Count) Then cut = cut + 1
        End If
    Next e
    If eh.Exists("2. Section") And th.Exists("2. Section") Then rowShift = eh("2. Section") - th("2. Section")
    If Len(leftOut) > 0 Then note = note & "  " & src.Name & ": block(s) not on the data-sheet template, not copied: " & Replace(Mid$(leftOut, 2), "|", ", ") & "." & vbCrLf
    If cut > 0 Then note = note & "  " & src.Name & ": " & cut & " row(s) longer than the template's block, not copied." & vbCrLf
    PropMap = m
End Function

' True when a block header starts with the square mark (GSD layout since 2026-11)
Private Function HasMarkBlock(d As Object) As Boolean
    Dim k As Variant
    For Each k In d.keys
        If Left$(CStr(k), 1) = ChrW(&H25A0) Then HasMarkBlock = True: Exit Function
    Next k
End Function

' block headers ('1. Material', a cell starting with the square mark ...) of rows r1..r2, columns c1.., keyed by
' text (a repeated text gets ' #2' ...), value = row - rowBase
Private Function BlockRows(ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long, ByVal c1 As Long, ByVal nC As Long, ByVal rowBase As Long) As Object
    Dim d As Object, v As Variant, r As Long, c As Long, s As String, key As String, n As Long
    Set d = CreateObject("Scripting.Dictionary")
    v = ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c1 + nC - 1)).Value
    For r = 1 To r2 - r1 + 1
        For c = 1 To nC
            If VarType(v(r, c)) = vbString Then
                s = Trim$(v(r, c))
                If Left$(s, 1) = ChrW(&H25A0) Or s Like "#. *" Then
                    key = s: n = 1
                    Do While d.Exists(key)
                        n = n + 1: key = s & " #" & n
                    Loop
                    d(key) = r1 + r - 1 - rowBase
                    Exit For
                End If
            End If
        Next c
    Next r
    Set BlockRows = d
End Function

Private Function RowHasValue(ws As Worksheet, ByVal r As Long, ByVal nC As Long) As Boolean
    RowHasValue = (Application.WorksheetFunction.CountA(ws.Range(ws.Cells(r, 1), ws.Cells(r, nC))) > 0)
End Function

' the picture of the export sheet replaces the picture(s) whose top left cell is in the area; returns it.
' rowShift: the export's rows lie this many rows below the data sheet's (Property, PropMap)
Private Function SwapPicture(src As Worksheet, ds As Worksheet, area As Range, ByVal nm As String, ByRef note As String, Optional ByVal capCols As Long = 0, Optional ByVal rowShift As Long = 0) As Object
    Dim sh As Object, pic As Object, i As Long, o As Object, had As Boolean, l As Double, t As Double, w As Double, plc As Long, n As Object, dst As Range
    Dim dist As Long, best As Long, near As Boolean, dc As Long, dr As Long, maxW As Double
    For Each sh In src.Shapes
        If sh.Type = PIC_TYPE Or sh.Type = PIC_LINKED Then Set pic = sh: Exit For
    Next sh
    If pic Is Nothing Then note = note & "  " & src.Name & ": no picture in the export, the old one stays." & vbCrLf: Exit Function
    ' the place of the export's picture inside the area; of the old pictures of the area the one nearest to it
    ' gives the width, and the place too when it is close (the owner moved it a little); the others are leftovers
    ' of an older layout
    Set dst = area.Cells(IIf(pic.TopLeftCell.Row - rowShift >= 1, pic.TopLeftCell.Row - rowShift, 1), pic.TopLeftCell.Column)
    best = -1
    For i = ds.Shapes.Count To 1 Step -1
        Set o = ds.Shapes(i)
        If o.Type = PIC_TYPE Or o.Type = PIC_LINKED Then
            If Not Intersect(o.TopLeftCell, area) Is Nothing Then
                dc = Abs(o.TopLeftCell.Column - dst.Column): dr = Abs(o.TopLeftCell.Row - dst.Row)
                dist = dc + dr
                If best < 0 Or dist < best Then
                    best = dist
                    l = o.Left: t = o.Top: w = o.Width: plc = o.Placement: had = True
                    near = (dc <= NEAR_COLS And dr <= NEAR_ROWS)
                End If
                o.Delete
            End If
        End If
    Next i
    Set n = PasteShape(pic, Nothing, ds, dst)
    If n Is Nothing Then note = note & "  " & src.Name & ": the picture could not be pasted." & vbCrLf: Exit Function
    n.LockAspectRatio = True
    If had Then
        If near Then n.Left = l: n.Top = t
        n.Width = w
        n.Placement = plc
        mLastW = w
    ElseIf mLastW > 0 Then
        n.Width = mLastW
    End If
    ' capCols: the picture may not run over the table right of it (its width is cut to the first capCols columns)
    If capCols > 0 And capCols < area.Columns.Count Then
        maxW = area.Cells(1, capCols + 1).Left - n.Left - 1
        If maxW > 20 And n.Width > maxW Then n.Width = maxW
    End If
    On Error Resume Next
    n.Name = nm
    On Error GoTo 0
    Set SwapPicture = n
End Function

' figure of the group sheet: a picture of the data sheet cells from the heading row (3rd row of the area)
' down to the GSD picture, at the place and size of the old figure (or fitted into the named area)
Private Sub GroupFigure(ds As Worksheet, pic As Object, area As Range, gs As Worksheet, ByVal nmArea As String, ByVal defAddr As String, ByVal nm As String, ByRef note As String)
    Dim fa As Range, rg As Range, c1 As Long, c2 As Long, r2 As Long, i As Long, o As Object, had As Boolean
    Dim l As Double, t As Double, w As Double, h As Double, plc As Long, n As Object
    If pic Is Nothing Then Exit Sub
    On Error GoTo Fail
    Set fa = McAnchor(gs, nmArea, defAddr, True)
    If fa.Rows(1).EntireRow.Hidden Then note = note & "  " & gs.Name & ": figure rows are hidden, " & nm & " not renewed." & vbCrLf: Exit Sub
    c1 = area.Column + 1
    If pic.TopLeftCell.Column < c1 Then c1 = pic.TopLeftCell.Column
    c2 = pic.BottomRightCell.Column
    r2 = pic.BottomRightCell.Row
    If c2 > c1 And ds.Cells(1, c2).Left >= pic.Left + pic.Width - 2 Then c2 = c2 - 1
    If r2 > area.Row + 2 And ds.Cells(r2, 1).Top >= pic.Top + pic.Height - 2 Then r2 = r2 - 1
    If c2 > area.Column + PIC_COLS - 1 Then c2 = area.Column + PIC_COLS - 1
    Set rg = ds.Range(ds.Cells(area.Row + 2, c1), ds.Cells(r2, c2))
    For i = gs.Shapes.Count To 1 Step -1
        Set o = gs.Shapes(i)
        If o.Type = PIC_TYPE Or o.Type = PIC_LINKED Then
            If Not Intersect(o.TopLeftCell, fa) Is Nothing Then
                l = o.Left: t = o.Top: w = o.Width: h = o.Height: plc = o.Placement: had = True
                o.Delete
            End If
        End If
    Next i
    Set n = PasteShape(Nothing, rg, gs, fa.Cells(1, 1))
    If n Is Nothing Then note = note & "  " & gs.Name & ": figure " & nm & " could not be pasted." & vbCrLf: Exit Sub
    n.LockAspectRatio = True
    If had Then
        n.Left = l: n.Top = t: n.Width = w
        If n.Height > h * 1.02 Then n.Height = h
        n.Placement = plc
    Else
        n.Left = fa.Left: n.Top = fa.Top: n.Width = fa.Width
        If n.Height > fa.Height Then n.Height = fa.Height
    End If
    KeepInRows n, fa
    On Error Resume Next
    n.Name = nm
    Exit Sub
Fail:
    note = note & "  " & gs.Name & ": figure " & nm & " not renewed (" & Err.Description & ")." & vbCrLf
End Sub

' moves a picture back into the rows of its area. On a sheet whose rows were just shown Shape.Top and Range.Top can
' disagree by several rows, so the cells under the picture are read, not the points. Smaller only when it does not fit.
Private Sub KeepInRows(n As Object, fa As Range)
    Dim k As Long, r1 As Long, r2 As Long
    r1 = fa.Row
    r2 = fa.Row + fa.Rows.Count - 1
    For k = 1 To 100
        If n.TopLeftCell.Row >= r1 Then Exit For
        n.Top = n.Top + 6
    Next k
    For k = 1 To 100
        If n.BottomRightCell.Row <= r2 Then Exit For
        If n.TopLeftCell.Row > r1 Then n.Top = n.Top - 6 Else n.Height = n.Height * 0.97
    Next k
End Sub

' copies a shape (or a range as a picture) and pastes it on ws at dst; returns the new picture. The clipboard
' can be busy for a moment, so it tries a few times; the second try activates the sheet first.
Private Function PasteShape(pic As Object, rg As Range, ws As Worksheet, dst As Range) As Object
    Dim ids As Object, o As Object, tries As Long
    Set ids = CreateObject("Scripting.Dictionary")
    For Each o In ws.Shapes: ids(CStr(o.ID)) = True: Next o
    For tries = 1 To 4
        On Error Resume Next
        Err.Clear
        If tries >= 2 Then
            ws.Parent.Activate
            ws.Activate
            DoEvents
        End If
        If pic Is Nothing Then
            rg.CopyPicture Appearance:=xlPrinter, Format:=xlPicture
        Else
            pic.Copy
        End If
        If Err.Number = 0 Then ws.Paste dst
        On Error GoTo 0
        ' the pasted shape = the one whose ID is new (cell comments are shapes too and come last in Shapes)
        For Each o In ws.Shapes
            If Not ids.Exists(CStr(o.ID)) Then
                If o.Type = PIC_TYPE Or o.Type = PIC_LINKED Then
                    Set PasteShape = o
                    Application.CutCopyMode = False
                    Exit Function
                End If
            End If
        Next o
        Pause 0.3
    Next tries
    Application.CutCopyMode = False
End Function

' design loads of the export (name; Pu, My, Mz / Vy, Vz, T on two rows) against the rows of M_TESIR_BLOK
Private Function CheckLoads(src As Worksheet, ds As Worksheet) As String
    Dim blk As Range, bv As Variant, d As Object, i As Long, j As Long, r As Long, r0 As Long, nR As Long, sv As Variant
    Dim nm As String, nGsd As Long, nMiss As Long, nDif As Long, firstMiss As String, firstDif As String, g(1 To 6) As Double, rowB As Long, bad As Boolean, used As Long, nVz As Long
    Dim c As Long, c2 As Long, cNm As Long, hRow As Long, stp As Long, col(1 To 6) As Long, rOff(1 To 6) As Long, t As String, ro As Long, srcB As String
    On Error GoTo Quit
    srcB = IIf(mSingle, "force block (M_TESIR_BLOK)", IIf(mPile, "MIDAS_KAZIK", "MIDAS_AYAK"))
    Set blk = McAnchor(ds, "M_TESIR_BLOK", "CW26:DE3839", True)
    bv = blk.Value
    Set d = CreateObject("Scripting.Dictionary")
    For i = 1 To UBound(bv, 1)
        nm = CellTxt(bv(i, 3))
        If Len(nm) > 0 Then d(nm) = i: used = i
    Next i
    If used = 0 Then CheckLoads = "  loads: the data sheet has no " & srcB & " rows to compare with." & vbCrLf: Exit Function
    With src.UsedRange
        nR = .Row + .Rows.Count - 1
    End With
    sv = src.Range(src.Cells(1, 1), src.Cells(nR, 24)).Value
    ' header row: a cell 'No' whose next filled cell to the right is 'Name'
    For r = 1 To nR - 1
        For c = 1 To 23
            If CellTxt(sv(r, c)) = "No" Then
                For c2 = c + 1 To 24
                    If Len(CellTxt(sv(r, c2))) > 0 Then Exit For
                Next c2
                If c2 <= 24 Then
                    If CellTxt(sv(r, c2)) = "Name" Then hRow = r: cNm = c2: Exit For
                End If
            End If
        Next c
        If hRow > 0 Then Exit For
    Next r
    If hRow = 0 Then CheckLoads = "  loads: no 'Design Load Combination' table in the export." & vbCrLf: Exit Function
    ' columns by their heading (Pu(kN), My(kN.m), ...) on the header row or the row below it:
    ' one row per load (all six on the header row) or two rows per load (Vy, Vz, T on the second row)
    For ro = 0 To 1
        For c = 1 To 24
            t = CellTxt(sv(hRow + ro, c))
            If InStr(t, "(") > 1 Then t = Trim$(Left$(t, InStr(t, "(") - 1))
            j = 0
            Select Case t
                Case "Pu": j = 1
                Case "My": j = 2
                Case "Mz": j = 3
                Case "Vy": j = 4
                Case "Vz": j = 5
                Case "T": j = 6
            End Select
            If j > 0 Then
                If col(j) = 0 Then col(j) = c: rOff(j) = ro
            End If
        Next c
    Next ro
    For j = 1 To 6
        If col(j) = 0 Then CheckLoads = "  loads: not compared (the export's load table has no " & Choose(j, "Pu", "My", "Mz", "Vy", "Vz", "T") & " column)." & vbCrLf: Exit Function
    Next j
    stp = 1
    For j = 1 To 6
        If rOff(j) = 1 Then stp = 2
    Next j
    r0 = hRow + stp
    For r = r0 To nR - stp + 1 Step stp
        nm = CellTxt(sv(r, cNm))
        If Len(nm) = 0 Then Exit For
        nGsd = nGsd + 1
        If Not d.Exists(nm) Then
            nMiss = nMiss + 1
            If nMiss = 1 Then firstMiss = nm
        Else
            rowB = d(nm)
            For j = 1 To 6
                g(j) = NumOr0(sv(r + rOff(j), col(j)))
            Next j
            bad = False
            ' Vz apart: the GSD export of 2026-11 prints Vy in its Vz column too (measured on two exports)
            For j = 1 To 6
                If Abs(g(j) - NumOr0(bv(rowB, 3 + j))) > LOAD_TOL Then
                    If j = 5 Then nVz = nVz + 1 Else bad = True
                End If
            Next j
            If bad Then
                nDif = nDif + 1
                If nDif = 1 Then firstDif = nm
            End If
            d.Remove nm
        End If
    Next r
    CheckLoads = "  loads: " & nGsd & " in the export, " & (nGsd - nMiss - nDif) & " equal to the " & srcB & " rows"
    If nDif > 0 Then CheckLoads = CheckLoads & "; " & nDif & " DIFFER (first: " & firstDif & ")"
    If nMiss > 0 Then CheckLoads = CheckLoads & "; " & nMiss & " NOT on the data sheet (first: " & firstMiss & ")"
    If nVz > 0 Then CheckLoads = CheckLoads & "; Vz differs in " & nVz & " (Pu, My, Mz, Vy, T compared; the export repeats Vy as Vz)"
    If d.Count > 0 Then CheckLoads = CheckLoads & "; " & d.Count & " rows of the data sheet are not in the export"
    CheckLoads = CheckLoads & "." & vbCrLf
    Exit Function
Quit:
    CheckLoads = "  loads: not compared (" & Err.Description & ")." & vbCrLf
End Function

' ---- folder, files, groups ----
Private Function AskFolder(wb As Workbook, Optional ByVal ttl As String = "") As String
    Dim fd As Object, start As String
    start = mLastFolder
    If Len(start) = 0 Then start = wb.path
    If Len(ttl) = 0 Then ttl = U("GSD Excel raporlar\u0131n\u0131n klas\u00F6r\u00FC (<ayaklar>_Section1.xlsx)")
    AskFolder = AppFile(ttl, "", start, "", True)
    If AskFolder <> "?" Then Exit Function
    AskFolder = ""
    Set fd = Application.FileDialog(4)          ' msoFileDialogFolderPicker
    With fd
        .title = ttl
        .AllowMultiSelect = False
        If Len(start) > 0 Then .InitialFileName = start & "\"
        If .Show <> -1 Then Exit Function
        AskFolder = CStr(.SelectedItems(1))
    End With
End Function

' single-sheet mode: the export file; foundation mode: the file of a group without one in the folder (title names it)
Private Function AskFile(wb As Workbook, Optional ByVal ttl As String = "") As String
    Dim fd As Object, start As String
    start = mLastFolder
    If Len(start) = 0 Then start = wb.path
    If Len(ttl) = 0 Then ttl = U("GSD Excel raporu (kaz\u0131k)")
    AskFile = AppFile(ttl, "*.xlsx", start)
    If AskFile <> "?" Then Exit Function
    AskFile = ""
    Set fd = Application.FileDialog(3)          ' msoFileDialogFilePicker
    With fd
        .title = ttl
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel", "*.xlsx"
        If Len(start) > 0 Then .InitialFileName = start & "\"
        If .Show <> -1 Then Exit Function
        AskFile = CStr(.SelectedItems(1))
    End With
End Function

' files(k) = export of group k (its name, spaces ignored, starts with the group's pier runs and '_');
' tag (foundation mode, '_KAZIK'): the name starts with the pier runs and tag, files(k) = full path.
' returns how many groups have one
Private Function MatchFiles(ByVal folder As String, gt As Variant, ByVal nG As Long, files() As String, Optional ByVal tag As String = "") As Long
    Dim f As String, base As String, k As Long, key As String, hit As Boolean
    f = Dir$(folder & "\*.xlsx")
    Do While Len(f) > 0
        If Left$(f, 2) <> "~$" Then
            base = Norm(Left$(f, InStrRev(f, ".") - 1))
            For k = 1 To nG
                key = Norm(CellTxt(gt(k, 2)))
                If Len(key) > 0 Then
                    If Len(tag) > 0 Then
                        hit = (Left$(base, Len(key) + Len(tag)) = key & Norm(tag))
                    Else
                        hit = (base = key Or Left$(base, Len(key) + 1) = key & "_")
                    End If
                    If hit Then
                        If Len(files(k)) = 0 Then
                            files(k) = IIf(Len(tag) > 0, folder & "\" & f, f)
                            MatchFiles = MatchFiles + 1
                        Else
                            mLog = mLog & "Group " & k & ": more than one export (" & Mid$(files(k), InStrRev(files(k), "\") + 1) & " is read, " & f & " is not)." & vbCrLf
                        End If
                    End If
                End If
            Next k
        End If
        f = Dir$()
    Loop
End Function

Private Function Norm(ByVal s As String) As String
    Norm = UCase$(Replace(Replace(s, " ", ""), ChrW(160), ""))
End Function

Private Function FirstGroupName(gt As Variant, ByVal nG As Long) As String
    Dim k As Long
    For k = 1 To nG
        If Len(CellTxt(gt(k, 2))) > 0 Then FirstGroupName = Replace(CellTxt(gt(k, 2)), " ", ""): Exit Function
    Next k
End Function

' tick list of the groups (PANEL.UiTicks); with an older PANEL a typed list. False on Cancel.
' tps (foundation mode): Temel Tip of each group, YUZEYSEL groups are not listed
Private Function AskGroups(wb As Workbook, gt As Variant, ByVal nG As Long, files() As String, pick() As Boolean, Optional ByVal tps As Variant) As Boolean
    Dim items() As String, idx() As Long, n As Long, k As Long, def As String, ans As Variant, s As String, i As Long, skip As Boolean
    ReDim items(1 To nG): ReDim idx(1 To nG)
    For k = 1 To nG
        skip = False
        If Not IsMissing(tps) Then skip = (CStr(tps(k)) = TYPE_SHALLOW)
        If Len(CellTxt(gt(k, 2))) > 0 And Not skip Then
            n = n + 1: idx(n) = k
            items(n) = k & "   " & CellTxt(gt(k, 2)) & IIf(Len(files(k)) > 0, "", U("   (dosya yok)"))
            def = def & IIf(Len(files(k)) > 0, "1", "0")
        End If
    Next k
    If n = 0 Then Exit Function
    ReDim Preserve items(1 To n)
    On Error Resume Next
    ans = Application.Run("'" & Replace(wb.Name, "'", "''") & "'!PANEL.UiTicks", U("GSD sonu\u00E7lar\u0131 okunacak ayak gruplar\u0131n\u0131 i\u015Faretleyin."), items, MSG_TITLE, def)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        s = UiInputS(U("Okunacak grup numaralar\u0131 (\u00F6rnek: 1,3-5):"), MSG_TITLE, "")
        If Len(Trim$(s)) = 0 Then Exit Function
        ParseList s, nG, pick
        AskGroups = True
        Exit Function
    End If
    On Error GoTo 0
    s = CStr(ans)
    If Len(s) = 0 Then Exit Function
    For i = 1 To n
        If i <= Len(s) Then pick(idx(i)) = (Mid$(s, i, 1) = "1")
    Next i
    AskGroups = True
End Function

' "1,3-5" -> pick(1), pick(3), pick(4), pick(5)
Private Sub ParseList(ByVal s As String, ByVal nG As Long, pick() As Boolean)
    Dim part As Variant, a As Long, b As Long, p As Long, k As Long, t As String
    For Each part In Split(Replace(Replace(s, ";", ","), " ", ""), ",")
        t = CStr(part)
        If Len(t) > 0 Then
            p = InStr(2, t, "-")
            If p > 0 Then
                a = CLng(Val(Left$(t, p - 1))): b = CLng(Val(Mid$(t, p + 1)))
            Else
                a = CLng(Val(t)): b = a
            End If
            For k = a To b
                If k >= 1 And k <= nG Then pick(k) = True
            Next k
        End If
    Next part
End Sub

' foundation mode, test entry: items joined by '|'; "1,3-5" picks groups (ParseList), "k=<file>" picks group k with that
' file (a name without a folder is taken from folder). '|' cannot be in a file name, ',' can.
Private Sub ParsePileList(ByVal s As String, ByVal folder As String, ByVal nG As Long, pick() As Boolean, files() As String)
    Dim part As Variant, t As String, p As Long, k As Long, f As String
    For Each part In Split(s, "|")
        t = Trim$(CStr(part))
        p = InStr(t, "=")
        If p > 0 Then
            k = CLng(Val(Left$(t, p - 1)))
            f = Trim$(Mid$(t, p + 1))
            If k >= 1 And k <= nG And Len(f) > 0 Then
                If InStr(f, "\") = 0 And Len(folder) > 0 Then f = folder & "\" & f
                pick(k) = True
                files(k) = f
            Else
                mLog = mLog & "Groups: '" & t & "' not understood, ignored." & vbCrLf
            End If
        ElseIf Len(t) > 0 Then
            ParseList t, nG, pick
        End If
    Next part
End Sub

' ---- sheets ----
' the data sheet of group k: sheet-level name M_TESIR_NO = k (ORTA_AYAK, TEMEL_GRUP), else an older sheet MIDAS_<k>;
' never a template sheet SABLON_... (8'8's SABLON_MIDAS carries M_TESIR_NO = 1)
Private Function DataSheetOf(wb As Workbook, ByVal k As Long) As Worksheet
    Dim ws As Worksheet, nm As Name, old As Worksheet
    For Each ws In wb.Worksheets
        If StrComp(Left$(ws.Name, Len(TPL_PFX)), TPL_PFX, vbTextCompare) <> 0 Then
            Set nm = Nothing
            On Error Resume Next
            Set nm = ws.Names(M_DATA_NO)
            On Error GoTo 0
            If Not nm Is Nothing Then
                If nm.RefersTo = "=" & k Then Set DataSheetOf = ws: Exit Function
            ElseIf StrComp(ws.Name, "MIDAS_" & k, vbTextCompare) = 0 Then
                Set old = ws
            End If
        End If
    Next ws
    Set DataSheetOf = old
End Function

' the group sheet of group k: the group number in the first cell of its sheet-level M_AYAK_ZINCIR
Private Function GroupSheetOf(wb As Workbook, ByVal k As Long) As Worksheet
    Dim ws As Worksheet, r As Range, v As Variant
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, GROUP_TPL, vbTextCompare) <> 0 Then
            Set r = Nothing
            On Error Resume Next
            Set r = ws.Names(M_CHAIN).RefersToRange
            On Error GoTo 0
            If Not r Is Nothing Then
                If r.Worksheet.Name = ws.Name Then
                    v = r.Cells(1, 1).Value
                    If Not IsError(v) Then
                        If IsNumeric(v) And Not IsEmpty(v) Then
                            If CDbl(v) = k Then Set GroupSheetOf = ws: Exit Function
                        End If
                    End If
                End If
            End If
        End If
    Next ws
End Function

' foundation mode: Temel Tip of each group = column COL_TYPE of its first pier in the pier table (T_GRUP_NO beside
' G_AYAK_TABLOSU), ASCII upper case; "" when a name is missing or the group has no pier
Private Function GroupTypes(wb As Workbook, ByVal nG As Long) As String()
    Dim t As Variant, g As Variant, i As Long, k As Long, v As Variant, r() As String
    ReDim r(1 To nG)
    On Error GoTo Done
    t = NmRange(wb, N_PIERS).Value
    g = NmRange(wb, N_TGRP).Value
    If UBound(t, 2) >= COL_TYPE Then
        For i = 1 To UBound(g, 1)
            If i > UBound(t, 1) Then Exit For
            v = g(i, 1)
            If Not IsError(v) Then
                If IsNumeric(v) And Not IsEmpty(v) Then
                    If CDbl(v) = Int(CDbl(v)) And CDbl(v) >= 1 And CDbl(v) <= nG Then
                        k = CLng(v)
                        If Len(r(k)) = 0 Then r(k) = NormType(t(i, COL_TYPE))
                    End If
                End If
            End If
        Next i
    End If
Done:
    GroupTypes = r
End Function

' upper case without Turkish letters (YUZEYSEL, KAZIKLI)
Private Function NormType(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Then Exit Function
    s = UCase$(Trim$(CStr(v)))
    s = Replace(s, ChrW(304), "I"): s = Replace(s, ChrW(305), "I")
    s = Replace(s, ChrW(214), "O"): s = Replace(s, ChrW(246), "O")
    s = Replace(s, ChrW(220), "U"): s = Replace(s, ChrW(252), "U")
    s = Replace(s, ChrW(286), "G"): s = Replace(s, ChrW(287), "G")
    s = Replace(s, ChrW(350), "S"): s = Replace(s, ChrW(351), "S")
    s = Replace(s, ChrW(199), "C"): s = Replace(s, ChrW(231), "C")
    NormType = s
End Function

Private Function HasName(wb As Workbook, ByVal nm As String) As Boolean
    Dim r As Range
    On Error Resume Next
    Set r = wb.Names(nm).RefersToRange
    HasName = Not r Is Nothing
End Function

Private Function HasSheet(xb As Workbook, ByVal nm As String) As Boolean
    Dim ws As Object
    On Error Resume Next
    Set ws = xb.Worksheets(nm)
    HasSheet = Not ws Is Nothing
End Function

' ---- helpers ----
Private Function CellTxt(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsNull(v) Then Exit Function
    CellTxt = Trim$(CStr(v))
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

Private Sub Logp(ByVal msgLine As String)
    If mScripted Then Exit Sub
    On Error Resume Next
    UiLog msgLine
End Sub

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
