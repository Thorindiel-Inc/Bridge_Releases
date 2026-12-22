Attribute VB_Name = "EK2_YAY"
Option Explicit
' ============================================================================
'  EK2_YAY - EK-2 = the springs workbook: spring groups (owner 2026-12-14, docs/plans/ek2-spring-groups-plan.md).
'  INPUT 'Yay grubu' (column right of KIN_GRUP_TABLO) (name KIN_YAY_GRUBU) maps each row of KIN_GRUP_TABLO to a spring group. Sheet YAY_GRUP:
'  one block per spring group in the PY band layout (11 columns, key in row 2, name M_YAY_GRUP = YAY_GRUP!$2:$2);
'  rows 4-13 the linear springs (8 kh layers: Alt m from the pile head, kh kN/m3; tip kv kN/m; shallow kv / kh kN/m3),
'  rows 15 on the soil cells of a PY band (curve depth + points, t-z Ust / Alt + points, Q-z points).
'  EK2_YAY_GUNCELLE (window): column V header + name, the sheet, a block per used spring group, then for every PY band
'  of a mapped row: when its group block holds no soil cell yet, the band's typed soil cells are moved into it; then the
'  band's soil cells are linked to the block (a filled block cell -> link, an empty one -> the band cell emptied). A band
'  whose typed soil cells differ from the block is listed and left as it is. Pm, D / sX / sY, y / z stay typed in PY.
'  A point added in YAY_GRUP later needs this run again (links are made only for filled cells).
'  EK2_YAY_TABLODAN (window 'Tablodan guncelle', owner 2026-12-14): EK2_PY bands -> geometry pull (field geo, default
'  Hayir) -> this update -> KKZE_GRUP sheets (late-bound, skipped when the module is absent), stops at the first
'  FAIL / STOPPED; questions as in the single runs. EK2_YAY_GUNCELLE / EK2_YAY_RUN stay for scripts, without a row.
'  EK2_YAY_TABLODAN_RUN reportFile [, geo, folder, clearWithData]: the same, no question (as the _RUN entries: kept bands, removed groups' KKZE sheets deleted).
'  EK2_YAY_NL_TEMIZLE (window, owner 2026-12-21: bridges with linear springs only) / EK2_YAY_NL_TEMIZLE_RUN reportFile (no
'  question): KKZE sheets of HAYIR rows deleted (KKZE_GRUP_TXT), PY bands cleared, p-y / t-z / Q-z points of YAY_GRUP emptied.
'  A filled row whose Kinematik is not HAYIR stops it. kh layers, tip kv, shallow kv / kh and the map are not touched.
'  Sheet YAY_INPUT (owner 2026-12-22, docs/plans/ek2-linear-table-plan.md): the linear springs are typed there, soils 1-24 side
'  by side; every run makes the sheet when it is missing, moves the typed linear cells of a YAY_GRUP block into an empty soil
'  column and links the block to it (empty = empty text). A typed block cell that differs from the table is listed and kept.
'  EK2_YAY_TOHUM_RUN reportFile, folder: one-off seed. Empty column V filled by equal soil: 8'8 rows first in No
'  order, then KA rows; spring group numbers in that order; kh layers / tip kv from 8'8 T_ZEMIN_TABAKA /
'  T_KAZIK_UC_KV, KA_ZEMIN_TABAKA / KA_KAZIK_UC_KV; shallow kv / kh from KA_TEMEL_KV / _KH; then the update.
' ============================================================================
Private Const SCRIPT_ID As String = "ek2-yay"
Private Const SCRIPT_VERSION As String = "2026-12-22a"
Private Const SCRIPT_CHANGELOG As String = "New sheet YAY_INPUT: the linear springs of up to 24 spring groups side by side (name, tip kv, shallow kv / kh, 16 layers, check line, kh by depth); the linear cells of YAY_GRUP are links to it, their place is unchanged (owner 2026-12-22). 2026-12-21f: New row: clear the nonlinear springs (p-y / t-z / Q-z points, PY bands, KKZE sheets of groups with Kinematik HAYIR); kh layers and tip kv stay (owner 2026-12-21). 2026-12-21e: Up to 16 kh layers per EK-2 spring group. One window row 'Tablodan guncelle' runs PY bands, the optional geometry pull, the spring groups and the KKZE sheets in turn and stops at the first stop (owner 2026-12-14; the single rows of EK2_PY, EK2_YAY and KKZE_GRUP removed). 2026-12-14b: Labels rewritten on every run (ASCII-safe text), map column found next to KIN_GRUP_TABLO. 2026-12-14a: New: spring groups in EK-2 (sheet YAY_GRUP, map INPUT V 'Yay grubu', PY soil cells linked to their spring group)"
Private Const MSG_TITLE As String = "EK2_YAY"
'@TOOL 38|Girdiler|Tablodan g\u00FCncelle|EK2_YAY.EK2_YAY_TABLODAN||INPUT'taki KKZE Gruplar\u0131 tablosu ve 'Yay grubu' s\u00FCtunu de\u011Fi\u015Ftikten sonra \u00E7al\u0131\u015Ft\u0131r\u0131n. S\u0131rayla: PY bantlar\u0131n\u0131 g\u00FCnceller (tablodan \u00E7\u0131kan bir No'nun band\u0131nda yaz\u0131lm\u0131\u015F de\u011Fer varsa \u00F6nce sorar), istenirse bantlar\u0131n kaz\u0131k \u00E7ap\u0131 D ve aral\u0131klar\u0131n\u0131 sX / sY 8'8 / KA dosyalar\u0131ndan \u00E7eker, yay gruplar\u0131n\u0131 kurup bantlar\u0131 ba\u011Flar, KKZE veri ve EK-2 rapor sayfalar\u0131n\u0131 kurar (kald\u0131r\u0131lan grubun sayfalar\u0131n\u0131 sorup siler) ve rapor sayfalar\u0131n\u0131 g\u00FCnceller. Bir ad\u0131m durursa sonrakiler \u00E7al\u0131\u015Fmaz.|geo~Geometriyi de \u00E7ek (8'8 / KA)~c~Hay\u0131r/Evet
'@TOOL 46|Girdiler|Do\u011Frusal olmayan yaylar\u0131 temizle|EK2_YAY.EK2_YAY_NL_TEMIZLE||Yaln\u0131z do\u011Frusal yay kullan\u0131lan k\u00F6pr\u00FCler i\u00E7in. Yay gruplar\u0131n\u0131n p-y, t-z ve Q-z noktalar\u0131n\u0131 bo\u015Falt\u0131r, PY sayfas\u0131ndaki bantlar\u0131 temizler, Kinematik'i HAYIR olan gruplar\u0131n KKZE ve EK-2 rapor sayfalar\u0131n\u0131 siler. Silmeden \u00F6nce sorar. kh tabakalar\u0131, kaz\u0131k ucu kv ve 'Yay grubu' s\u00FCtunu de\u011Fi\u015Fmez. Kinematik'i HAYIR olmayan bir grup varsa durur.
' ---- PY band layout: copy of tools/foundation_build/PY_SAYFA.bas (THE ONE PLACE); change them together ----
Private Const BW As Long = 11
Private Const R_HDR As Long = 2
Private Const NCURVE As Long = 40
Private Const CR As Long = 28
Private Const NPT As Long = 25
Private Const B0 As Long = 15
Private Const NLAY As Long = 10
Private Const LR As Long = 15
Private Const NTZ As Long = 12
Private Const C0 As Long = B0 + 1 + NCURVE * CR + 1
Private Const D0 As Long = C0 + 1 + NLAY * LR + 1
Private Const NQZ As Long = 12
' ---- linear block in YAY_GRUP ----
Private Const L_HDR As Long = 5
Private Const L_R1 As Long = 6
Private Const NKH As Long = 8                  ' layer rows; layers 9 .. 16 in the same rows, columns +8 .. +10
Private Const R_KV As Long = 6
Private Const R_SKV As Long = 7
Private Const R_SKH As Long = 8
Private Const SH_PY As String = "PY"
Private Const SH_YG As String = "YAY_GRUP"
Private Const SH_IN As String = "INPUT"
Private Const N_TABLE As String = "KIN_GRUP_TABLO"
Private Const N_MAP As String = "KIN_YAY_GRUBU"
Private Const N_KEY As String = "M_YAY_GRUP"
' ---- YAY_INPUT: soil n in columns 2n, 2n+1 (tools/project_input/reader.py reads the same cells)
Private Const SH_YI As String = "YAY_INPUT"
Private Const YI_NG As Long = 24
Private Const YI_NO As Long = 4
Private Const YI_AD As Long = 5
Private Const YI_USE As Long = 6
Private Const YI_KV As Long = 7                 ' tip kv, shallow kv, shallow kh = rows 7, 8, 9
Private Const YI_CHK As Long = 10
Private Const YI_HDR As Long = 11
Private Const YI_L1 As Long = 12
Private Const YI_NL As Long = 16
Private Const YI_D1 As Long = 31                ' kh by depth, 1 m per row
Private Const YI_ND As Long = 60

Private lg As String
Private askUser As Boolean

' ---------------------------------------------------------------- entries
Public Sub EK2_YAY_GUNCELLE()
    askUser = True
    ShowMsg RunTop(False, "")
End Sub

Public Sub EK2_YAY_RUN(ByVal reportFile As String)
    askUser = False
    WriteReport reportFile, RunTop(False, "")
End Sub

Public Sub EK2_YAY_TOHUM_RUN(ByVal reportFile As String, ByVal folder As String)
    askUser = False
    WriteReport reportFile, RunTop(True, folder)
End Sub

' ---------------------------------------------------------------- chain (owner 2026-12-14)
Public Sub EK2_YAY_TABLODAN()
    askUser = True
    ShowMsg ChainTop(UiIdx("geo", 1) = 2, "", False)
End Sub

Public Sub EK2_YAY_TABLODAN_RUN(ByVal reportFile As String, Optional ByVal geo As Boolean = False, _
        Optional ByVal folder As String = "", Optional ByVal clearWithData As Boolean = False)
    askUser = False
    WriteReport reportFile, ChainTop(geo, folder, clearWithData)
End Sub

Private Function ChainTop(ByVal geo As Boolean, ByVal folder As String, ByVal clearWithData As Boolean) As String
    Dim q As String, s As String, r As String, ask As Boolean, nStep As Long, k As Long
    ask = askUser
    q = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!"
    nStep = IIf(geo, 4, 3)
    k = 1
    Prog 0, U("PY bantlar\u0131")
    If Not CallStep(q & "EK2_PY.EK2_PY_BANT_TXT", ask, clearWithData, r) Then ChainTop = s & "STOPPED: EK2_PY missing (" & r & ")": Exit Function
    s = s & "== 1 PY bands" & vbLf & r & vbLf
    If IsStop(r) Then ChainTop = s & "STOPPED at step 1, later steps not run.": Exit Function
    If geo Then
        k = k + 1
        Prog (k - 1) / nStep, U("Geometri (8'8 / KA)")
        If Not CallStep(q & "EK2_PY.EK2_PY_GEO_TXT", ask, folder, r) Then ChainTop = s & "STOPPED: EK2_PY geometry missing (" & r & ")": Exit Function
        s = s & "== " & k & " geometry pull" & vbLf & r & vbLf
        If IsStop(r) Then ChainTop = s & "STOPPED at step " & k & ", later steps not run.": Exit Function
    End If
    k = k + 1
    Prog (k - 1) / nStep, U("Yay gruplar\u0131")
    askUser = ask
    r = RunTop(False, "")
    s = s & "== " & k & " spring groups" & vbLf & r & vbLf
    If IsStop(r) Then ChainTop = s & "STOPPED at step " & k & ", later steps not run.": Exit Function
    k = k + 1
    Prog (k - 1) / nStep, U("KKZE sayfalar\u0131")
    If CallStep(q & "KKZE_GRUP.KKZE_GRUP_TXT", ask, Empty, r) Then
        s = s & "== " & k & " KKZE sheets" & vbLf & r & vbLf
        If IsStop(r) Then ChainTop = s & "STOPPED at step " & k & ".": Exit Function
    Else
        s = s & "== " & k & " KKZE sheets: skipped (KKZE_GRUP 2026-12-14a or later not in this workbook)" & vbLf
    End If
    Prog 1, "OK"
    ChainTop = s & "OK"
End Function

' one late-bound step; False = the macro could not be called (r = the error)
Private Function CallStep(ByVal macro As String, ByVal ask As Boolean, ByVal arg2 As Variant, ByRef r As String) As Boolean
    Dim v As Variant
    On Error GoTo NoMacro
    If IsEmpty(arg2) Then v = Application.Run(macro, ask) Else v = Application.Run(macro, ask, arg2)
    r = CStr(v)
    CallStep = True
    Exit Function
NoMacro:
    r = Err.Description
    Err.Clear
End Function

Private Function IsStop(ByVal r As String) As Boolean
    IsStop = (Left$(r, 7) = "STOPPED") Or (InStr(1, r, "FAIL", vbBinaryCompare) > 0)
End Function

Private Sub Prog(ByVal pct As Double, ByVal txt As String)
    On Error Resume Next
    Application.Run "UiProgress", pct, txt
    Err.Clear
End Sub

Private Function RunTop(ByVal seed As Boolean, ByVal folder As String) As String
    Dim calc As Long
    lg = ""
    calc = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo Fail
    EnsureMap
    If seed Then SeedTop folder
    UpdateTop
    Application.Calculation = calc
    Application.ScreenUpdating = True
    RunTop = "OK" & vbLf & lg
    Exit Function
Fail:
    Application.Calculation = calc
    Application.ScreenUpdating = True
    RunTop = "STOPPED: " & Err.Description & vbLf & lg
End Function

' ---------------------------------------------------------------- clear the nonlinear springs (owner 2026-12-21)
Public Sub EK2_YAY_NL_TEMIZLE()
    askUser = True
    ShowMsg ClearTop()
End Sub

Public Sub EK2_YAY_NL_TEMIZLE_RUN(ByVal reportFile As String)
    askUser = False
    WriteReport reportFile, ClearTop()
End Sub

Private Function ClearTop() As String
    Dim tb As Range, py As Worksheet, yg As Worksheet, ws As Worksheet, cells As Collection, p As Variant, v As Variant, x As Variant
    Dim i As Long, c As Long, n As Long, nPt As Long, nBand As Long, last As Long, lastR As Long, calc As Long
    Dim bad As String, shs As String, q As String, r As String, rg As Range, bands As Collection
    lg = ""
    calc = Application.Calculation
    On Error GoTo Fail
    Set tb = ThisWorkbook.Names(N_TABLE).RefersToRange
    Set py = ThisWorkbook.Worksheets(SH_PY)
    Set yg = ThisWorkbook.Worksheets(SH_YG)
    ' a group with a kinematic run needs its springs
    For i = 1 To tb.Rows.Count
        If Len(Trim$(CStr(tb.Cells(i, 2).Value))) > 0 Then
            If UCase$(Trim$(CStr(tb.Cells(i, 6).Value))) <> "HAYIR" Then bad = bad & IIf(bad = "", "", ", ") & CStr(tb.Cells(i, 2).Value)
        End If
    Next i
    If bad <> "" Then Err.Raise vbObjectError + 20, , U("Kinematik s\u00FCtunu HAYIR olmayan grup var: ") & bad & U(". Bu gruplar\u0131n KKZE hesab\u0131 bu yaylar\u0131 kullan\u0131r. \u00D6nce HAYIR yaz\u0131n. Hi\u00E7bir \u015Fey silinmedi.")
    ' what is there
    Set cells = SoilCells()
    last = LastCol(yg)
    v = yg.Range(yg.Cells(1, 1), yg.Cells(D0 + 3 + NQZ, last + BW)).Value
    For c = 1 To last Step BW
        If IsNum(v(R_HDR, c)) Then
            n = 0
            For Each p In cells
                If Not IsEmptyCell(v(p(0), c + p(1))) Then n = n + 1
            Next p
            nPt = nPt + n
            If n > 0 Then Note "spring group " & v(R_HDR, c) & ": " & n & " p-y / t-z / Q-z cells"
        End If
    Next c
    Set bands = New Collection
    For c = 1 To LastCol(py) Step BW
        If IsNum(py.Cells(R_HDR, c).Value) Then bands.Add c: nBand = nBand + 1
    Next c
    For Each ws In ThisWorkbook.Worksheets
        If KinSheet(ws) Then shs = shs & IIf(shs = "", "", ", ") & ws.Name
    Next ws
    If nPt = 0 And nBand = 0 And shs = "" Then ClearTop = "OK" & vbLf & "No nonlinear spring in this workbook, nothing changed.": Exit Function
    If askUser Then
        If AskYes(U("Do\u011Frusal olmayan yaylar silinecek:") & vbLf & "  p-y / t-z / Q-z: " & nPt & U(" h\u00FCcre (YAY_GRUP)") & vbLf & "  PY: " & nBand & " bant" & vbLf & _
            U("  Sayfalar: ") & IIf(shs = "", "-", shs) & vbLf & U("kh tabakalar\u0131 ve kaz\u0131k ucu kv kal\u0131r. Geri al\u0131namaz; dosyay\u0131 kaydetmeden kapat\u0131rsan\u0131z eski hali kal\u0131r. Silinsin mi?")) <> vbYes Then
            ClearTop = "STOPPED: not confirmed, nothing changed.": Exit Function
        End If
    End If
    ' sheets first: they read the PY bands
    If shs <> "" Then
        q = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!"
        If Not CallStep(q & "KKZE_GRUP.KKZE_GRUP_TXT", False, Empty, r) Then Err.Raise vbObjectError + 21, , "KKZE_GRUP missing (" & r & "), nothing changed."
        If IsStop(r) Then Err.Raise vbObjectError + 22, , "KKZE sheets: " & r
        bad = ""
        For Each ws In ThisWorkbook.Worksheets
            If KinSheet(ws) Then bad = bad & IIf(bad = "", "", ", ") & ws.Name
        Next ws
        If bad <> "" Then Err.Raise vbObjectError + 23, , "sheets still there: " & bad & ". Springs not cleared."
        Note "sheets deleted: " & shs
    End If
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    With py.UsedRange
        lastR = .Row + .Rows.Count - 1
    End With
    If lastR < D0 + 3 + NQZ Then lastR = D0 + 3 + NQZ
    For Each x In bands
        Set rg = py.Range(py.Cells(R_HDR, CLng(x)), py.Cells(lastR, CLng(x) + BW - 1))
        rg.Clear
        rg.Font.Name = py.Cells(R_HDR + 1, py.Columns.Count).Font.Name
        rg.Font.Size = py.Cells(R_HDR + 1, py.Columns.Count).Font.Size
        rg.VerticalAlignment = xlCenter
    Next x
    For c = 1 To last Step BW
        If IsNum(yg.Cells(R_HDR, c).Value) Then ClearPoints yg, c
    Next c
    Application.Calculation = calc
    Application.ScreenUpdating = True
    ClearTop = "OK" & vbLf & lg & nPt & " cells emptied, " & nBand & " PY bands cleared; kh layers and tip kv kept. Save the workbook, then pull again (TEMEL_YAY_CEK, KA_YAY_CEK)."
    Exit Function
Fail:
    ClearTop = "STOPPED: " & Err.Description & vbLf & lg
    On Error Resume Next
    Application.Calculation = calc
    Application.ScreenUpdating = True
End Function

' the soil cells of SoilCells() in one block, as ranges
Private Sub ClearPoints(ws As Worksheet, ByVal c As Long)
    Dim n As Long, r As Long
    For n = 1 To NCURVE
        r = B0 + 1 + (n - 1) * CR
        ws.Cells(r + 1, c + 1).ClearContents
        ws.Range(ws.Cells(r + 3, c + 1), ws.Cells(r + 2 + NPT, c + 2)).ClearContents
    Next n
    For n = 1 To NLAY
        r = C0 + 1 + (n - 1) * LR
        ws.Range(ws.Cells(r + 1, c + 1), ws.Cells(r + 1, c + 2)).ClearContents
        ws.Range(ws.Cells(r + 3, c + 1), ws.Cells(r + 2 + NTZ, c + 2)).ClearContents
    Next n
    r = D0 + 1
    ws.Range(ws.Cells(r + 3, c + 1), ws.Cells(r + 2 + NQZ, c + 2)).ClearContents
End Sub

' a KKZE data / EK-2 report sheet of a group (sheet-level name M_KIN_NO / M_EK2_NO); the templates have none
Private Function KinSheet(ws As Worksheet) As Boolean
    Dim x As Name
    For Each x In ws.Names
        If Right$(x.Name, 9) = "!M_KIN_NO" Or Right$(x.Name, 9) = "!M_EK2_NO" Then KinSheet = True: Exit Function
    Next x
End Function

' window question (PANEL.UiMsg, else MsgBox)
Private Function AskYes(ByVal msg As String) As Long
    Dim r As Variant
    On Error Resume Next
    r = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PANEL.UiMsg", msg, vbYesNo + vbExclamation + vbDefaultButton2, MSG_TITLE)
    If Err.Number <> 0 Then
        Err.Clear
        r = MsgBox(msg, vbYesNo + vbExclamation + vbDefaultButton2, MSG_TITLE)
    End If
    AskYes = CLng(r)
End Function

' ---------------------------------------------------------------- map column
Private Sub EnsureMap()
    Dim tb As Range, hdr As Range
    Set tb = ThisWorkbook.Names(N_TABLE).RefersToRange
    If tb.Row <> 20 Or tb.Column <> 16 Or tb.Rows.Count <> 24 Then Err.Raise vbObjectError + 1, , N_TABLE & " is not INPUT!P20:U43 (" & tb.Address & ")."
    Set hdr = tb.Cells(0, tb.Columns.Count + 1)
    If Len(CStr(hdr.Value)) = 0 Then
        hdr.Value = "Yay grubu"
        tb.Cells(0, tb.Columns.Count).Copy
        hdr.PasteSpecial xlPasteFormats
        tb.Columns(tb.Columns.Count).Copy
        tb.Columns(tb.Columns.Count).Offset(0, 1).PasteSpecial xlPasteFormats
        Application.CutCopyMode = False
        Note "INPUT " & hdr.Address(False, False) & " 'Yay grubu' added"
    End If
    If Not HasName(N_MAP) Then
        ThisWorkbook.Names.Add Name:=N_MAP, RefersTo:="='" & SH_IN & "'!" & tb.Columns(tb.Columns.Count).Offset(0, 1).Address
        Note "name " & N_MAP & " added (column right of " & N_TABLE & ")"
    End If
End Sub

' ---------------------------------------------------------------- update
Private Sub UpdateTop()
    Dim tb As Range, mp As Range, py As Worksheet, yg As Worksheet, i As Long, no As Long, s As Variant
    Dim used As Object, c As Long, g As Long, k As Variant
    Set tb = ThisWorkbook.Names(N_TABLE).RefersToRange
    Set mp = ThisWorkbook.Names(N_MAP).RefersToRange
    Set py = ThisWorkbook.Worksheets(SH_PY)
    Set yg = EnsureSheet()
    LinearTable yg
    Set used = CreateObject("Scripting.Dictionary")
    For i = 1 To tb.Rows.Count
        If IsNum(tb.Cells(i, 1).Value) And Len(Trim$(CStr(tb.Cells(i, 2).Value))) > 0 Then
            no = CLng(tb.Cells(i, 1).Value)
            s = mp.Cells(i, 1).Value
            If Not IsNum(s) Then
                Note "! No " & no & " (" & tb.Cells(i, 2).Value & "): Yay grubu empty, band not linked"
            ElseIf CDbl(s) < 1 Or CDbl(s) <> Int(CDbl(s)) Then
                Note "! No " & no & ": Yay grubu '" & s & "' is not a whole number >= 1"
            Else
                used(CLng(s)) = used(CLng(s)) & IIf(Len(used(CLng(s))) > 0, ", ", "") & CStr(tb.Cells(i, 2).Value)
                g = BlockCol(yg, CLng(s), True)
                If CLng(s) > YI_NG Then
                    yg.Cells(R_HDR, g + 1).Value = "Yay grubu " & CLng(s) & ": " & used(CLng(s))
                    Note "! No " & no & ": Yay grubu " & CLng(s) & " is above " & YI_NG & ", it has no column in " & SH_YI & " (its linear springs stay in " & SH_YG & ")"
                End If
                c = BandCol(py, no)
                If c = 0 Then
                    Note "No " & no & ": no PY band (run 'PY bantlarini guncelle'); spring group " & CLng(s) & " kept"
                Else
                    LinkBand py, c, yg, g, no, CLng(s)
                End If
            End If
        End If
    Next i
    For c = 1 To LastCol(yg) Step BW
        If IsNum(yg.Cells(R_HDR, c).Value) Then
            If used.Exists(CLng(yg.Cells(R_HDR, c).Value)) Then
                WriteLabels yg, c
            ElseIf Not IsEmptyCell(yg.Cells(L_R1, c + 1).Value) Then
                Note "Spring group " & yg.Cells(R_HDR, c).Value & " is used by no row (kept)"
            End If
        End If
    Next c
End Sub

' soil cells of a band at column c as (row, column offset) pairs
Private Function SoilCells() As Collection
    Dim n As Long, r As Long, j As Long
    Set SoilCells = New Collection
    For n = 1 To NCURVE
        r = B0 + 1 + (n - 1) * CR
        SoilCells.Add Array(r + 1, 1)
        For j = r + 3 To r + 2 + NPT
            SoilCells.Add Array(j, 1): SoilCells.Add Array(j, 2)
        Next j
    Next n
    For n = 1 To NLAY
        r = C0 + 1 + (n - 1) * LR
        SoilCells.Add Array(r + 1, 1): SoilCells.Add Array(r + 1, 2)
        For j = r + 3 To r + 2 + NTZ
            SoilCells.Add Array(j, 1): SoilCells.Add Array(j, 2)
        Next j
    Next n
    r = D0 + 1
    For j = r + 3 To r + 2 + NQZ
        SoilCells.Add Array(j, 1): SoilCells.Add Array(j, 2)
    Next j
End Function

Private Sub LinkBand(py As Worksheet, ByVal c As Long, yg As Worksheet, ByVal g As Long, ByVal no As Long, ByVal s As Long)
    Dim cells As Collection, p As Variant, b As Range, y As Range, nB As Long, nY As Long, nDiff As Long, nLink As Long
    Dim f As String
    Set cells = SoilCells()
    For Each p In cells
        Set b = py.Cells(p(0), c + p(1)): Set y = yg.Cells(p(0), g + p(1))
        If Not y.HasFormula And Not IsEmptyCell(y.Value) Then nY = nY + 1
        If Not b.HasFormula And Not IsEmptyCell(b.Value) Then nB = nB + 1
    Next p
    If nY = 0 And nB > 0 Then
        For Each p In cells
            Set b = py.Cells(p(0), c + p(1))
            If Not b.HasFormula Then yg.Cells(p(0), g + p(1)).Value = b.Value
        Next p
        Note "No " & no & ": " & nB & " soil cells moved from its PY band into spring group " & s
    ElseIf nB > 0 Then
        For Each p In cells
            Set b = py.Cells(p(0), c + p(1)): Set y = yg.Cells(p(0), g + p(1))
            If Not b.HasFormula Then
                If Not SameVal(b.Value, y.Value) Then nDiff = nDiff + 1
            End If
        Next p
        If nDiff > 0 Then
            Note "! No " & no & ": " & nDiff & " typed soil cells of its PY band differ from spring group " & s & ": band NOT linked (empty the band's soil cells or change the map, then run again)"
            Exit Sub
        End If
    End If
    For Each p In cells
        Set b = py.Cells(p(0), c + p(1)): Set y = yg.Cells(p(0), g + p(1))
        If IsEmptyCell(y.Value) Then
            If Not IsEmpty(b.Formula) Then b.ClearContents
        Else
            f = "='" & SH_YG & "'!" & y.Address(False, False)
            If b.Formula <> f Then b.Formula = f
            nLink = nLink + 1
        End If
    Next p
    Note "No " & no & " -> spring group " & s & ": " & nLink & " soil cells linked"
End Sub

' ---------------------------------------------------------------- YAY_GRUP sheet / blocks
Private Function EnsureSheet() As Worksheet
    On Error Resume Next
    Set EnsureSheet = ThisWorkbook.Worksheets(SH_YG)
    On Error GoTo 0
    If EnsureSheet Is Nothing Then
        Set EnsureSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(SH_PY))
        EnsureSheet.Name = SH_YG
        EnsureSheet.Cells(1, 1).Value = U("Yay gruplar\u0131 (EK-2). Do\u011Frusal yaylar YAY_INPUT sayfas\u0131nda, p-y / t-z / Q-z burada yaz\u0131l\u0131r; PY bantlar\u0131 kendi yay grubuna ba\u011Fl\u0131d\u0131r (INPUT V 'Yay grubu').")
        EnsureSheet.Cells(1, 1).Font.Bold = True
        Note "sheet " & SH_YG & " added"
    End If
    EnsureSheet.Cells(1, 1).Value = U("Yay gruplar\u0131 (EK-2). Do\u011Frusal yaylar YAY_INPUT sayfas\u0131nda, p-y / t-z / Q-z burada yaz\u0131l\u0131r; PY bantlar\u0131 kendi yay grubuna ba\u011Fl\u0131d\u0131r (INPUT 'Yay grubu').")
    If Not HasName(N_KEY) Then ThisWorkbook.Names.Add Name:=N_KEY, RefersTo:="='" & SH_YG & "'!$2:$2"
End Function

Private Function BlockCol(ws As Worksheet, ByVal s As Long, ByVal make As Boolean) As Long
    Dim c As Long, last As Long
    last = LastCol(ws)
    For c = 1 To last Step BW
        If IsNum(ws.Cells(R_HDR, c).Value) Then
            If CLng(ws.Cells(R_HDR, c).Value) = s Then BlockCol = c: Exit Function
        End If
    Next c
    If Not make Then Exit Function
    c = 1
    Do While Not IsEmptyCell(ws.Cells(R_HDR, c).Value)
        c = c + BW
    Loop
    WriteBlock ws, c, s
    BlockCol = c
    Note "spring group " & s & ": block added at column " & Split(ws.Cells(1, c).Address(True, False), "$")(0)
End Function

Private Sub WriteBlock(ws As Worksheet, ByVal c As Long, ByVal s As Long)
    ws.Cells(R_HDR, c).Value = s
    LinearLabels ws, c                          ' the curve labels come when a row uses the group (UpdateTop)
End Sub

Private Sub LinearLabels(ws As Worksheet, ByVal c As Long)
    Dim n As Long
    ws.Cells(R_HDR, c).Font.Bold = True
    ws.Cells(L_HDR - 1, c).Value = U("Do\u011Frusal yaylar YAY_INPUT sayfas\u0131ndan gelir, orada yaz\u0131l\u0131r.")
    ws.Cells(L_HDR - 1, c).Font.Bold = True
    ws.Cells(L_HDR, c).Value = "Tabaka": ws.Cells(L_HDR, c + 1).Value = "Alt (m)": ws.Cells(L_HDR, c + 2).Value = U("kh (kN/m\u00B3)")
    For n = 1 To NKH
        ws.Cells(L_R1 + n - 1, c).Value = n
        ws.Cells(L_R1 + n - 1, c + 8).Value = NKH + n
    Next n
    ws.Cells(L_HDR, c + 8).Value = "Tabaka": ws.Cells(L_HDR, c + 9).Value = "Alt (m)": ws.Cells(L_HDR, c + 10).Value = U("kh (kN/m\u00B3)")
    ws.Cells(R_KV, c + 4).Value = U("Kaz\u0131k ucu kv (kN/m)")
    ws.Cells(R_SKV, c + 4).Value = U("Y\u00FCzeysel temel kv (kN/m\u00B3)")
    ws.Cells(R_SKH, c + 4).Value = U("Y\u00FCzeysel temel kh (kN/m\u00B3)")
End Sub

' ---------------------------------------------------------------- YAY_INPUT, the typing table of the linear springs
Private Sub LinearTable(yg As Worksheet)
    Dim yi As Worksheet, n As Long, g As Long, i As Long, a As Range, b As Range, nT As Long, nD As Long, nY As Long, t As String, f As String, p As Long
    Set yi = FindSheet(SH_YI)
    If yi Is Nothing Then
        For i = 1 To LastCol(yg)
            If InStr(1, yg.Cells(L_R1, i).Formula, "#REF!", vbBinaryCompare) > 0 Then Err.Raise vbObjectError + 30, , "Sheet " & SH_YI & " was deleted: its values are lost. Close without saving or take it from a backup."
        Next i
        Set yi = MakeTable(yg)
    End If
    For n = 1 To YI_NG
        g = BlockCol(yg, n, True)
        nT = 0: nD = 0: nY = 0
        For i = 1 To 2 * YI_NL + 3
            LinCell yi, yg, n, g, i, a, b
            If Not IsEmptyCell(a.Value) Then nY = nY + 1
            If Not IsLink(b) And Not IsEmptyCell(b.Value) Then
                nT = nT + 1
                If Not SameVal(a.Value, b.Value) Then nD = nD + 1
            End If
        Next i
        If nT > 0 And nY = 0 Then
            For i = 1 To 2 * YI_NL + 3
                LinCell yi, yg, n, g, i, a, b
                If Not IsLink(b) And Not IsEmptyCell(b.Value) Then a.Value = b.Value
            Next i
            t = CStr(yg.Cells(R_HDR, g + 1).Value)
            p = InStr(1, t, "(zemin:", vbBinaryCompare)
            If p > 0 And IsEmptyCell(yi.Cells(YI_AD, 2 * n).Value) Then yi.Cells(YI_AD, 2 * n).Value = Replace(Mid$(t, p + 1), ")", "")
            Note "spring group " & n & ": " & nT & " linear cells moved to " & SH_YI & " (old title: " & t & ")"
            nD = 0
        End If
        If nD > 0 Then Note "! spring group " & n & ": " & nD & " typed linear cells of " & SH_YG & " differ from " & SH_YI & " and are kept. The macros read " & SH_YG & ": empty those cells, then run again"
        For i = 1 To 2 * YI_NL + 3
            LinCell yi, yg, n, g, i, a, b
            If nD = 0 Or IsLink(b) Or IsEmptyCell(b.Value) Or SameVal(a.Value, b.Value) Then
                f = SH_YI & "!" & a.Address(False, False)
                f = "=IF(" & f & "="""",""""," & f & ")"
                If b.Formula <> f Then b.Formula = f
                b.Interior.Color = RGB(238, 241, 245)
            End If
        Next i
        f = "=" & UsersText(n)
        If yg.Cells(R_HDR + 1, g + 1).Formula <> f Then yg.Cells(R_HDR + 1, g + 1).Formula = f
        yg.Cells(R_HDR + 1, g + 1).Font.Color = RGB(150, 150, 150)
        f = "=""Yay grubu " & n & ": ""&" & SH_YI & "!" & yi.Cells(YI_USE, 2 * n).Address(False, False)
        If yg.Cells(R_HDR, g + 1).Formula <> f Then yg.Cells(R_HDR, g + 1).Formula = f
        TableFormulas yi, yg, n, g
    Next n
End Sub

' the i-th linear value of soil n: a = its cell in YAY_INPUT, b = in the YAY_GRUP block at column g
Private Sub LinCell(yi As Worksheet, yg As Worksheet, ByVal n As Long, ByVal g As Long, ByVal i As Long, ByRef a As Range, ByRef b As Range)
    Dim k As Long, j As Long
    If i > 2 * YI_NL Then
        k = i - 2 * YI_NL - 1
        Set a = yi.Cells(YI_KV + k, 2 * n): Set b = yg.Cells(R_KV + k, g + 7)
    Else
        k = (i - 1) \ 2: j = (i - 1) Mod 2
        Set a = yi.Cells(YI_L1 + k, 2 * n + j): Set b = yg.Cells(L_R1 + k Mod NKH, g + 1 + j + 8 * (k \ NKH))
    End If
End Sub

Private Function IsLink(b As Range) As Boolean
    If b.HasFormula Then IsLink = InStr(1, b.Formula, SH_YI & "!", vbBinaryCompare) > 0
End Function

' 'Grup adi' of every row that uses soil n, each followed by ", " (no array formula, no TEXTJOIN)
Private Function UsersText(ByVal n As Long) As String
    Dim tb As Range, mp As Range, i As Long
    Set tb = ThisWorkbook.Names(N_TABLE).RefersToRange
    Set mp = ThisWorkbook.Names(N_MAP).RefersToRange
    For i = 1 To tb.Rows.Count
        UsersText = UsersText & IIf(i > 1, "&", "") & "IF(AND(" & SH_IN & "!" & mp.Cells(i, 1).Address & "=" & n & "," & SH_IN & "!" & tb.Cells(i, 2).Address & "<>"""")," & SH_IN & "!" & tb.Cells(i, 2).Address & "&"", "","""")"
    Next i
End Function

Private Function FindSheet(ByVal nm As String) As Worksheet
    On Error Resume Next
    Set FindSheet = ThisWorkbook.Worksheets(nm)
End Function

Private Sub TableFormulas(yi As Worksheet, yg As Worksheet, ByVal n As Long, ByVal g As Long)
    Dim q As String, a As String, k As String, d As String, f As String, t As String, i As Long, z1 As Long, z2 As Long
    z1 = YI_L1: z2 = YI_L1 + YI_NL - 1
    q = SH_YG & "!" & yg.Cells(R_HDR + 1, g + 1).Address(False, False)
    f = "=IF(LEN(" & q & ")>2,LEFT(" & q & ",LEN(" & q & ")-2),"""")"
    If yi.Cells(YI_USE, 2 * n).Formula <> f Then yi.Cells(YI_USE, 2 * n).Formula = f
    a = yi.Range(yi.Cells(z1, 2 * n), yi.Cells(z2, 2 * n)).Address(False, False)
    k = yi.Range(yi.Cells(z1, 2 * n + 1), yi.Cells(z2, 2 * n + 1)).Address(False, False)
    ' the block of YAY_GRUP must show what is typed here
    t = "SUMPRODUCT(--(" & yi.Range(yi.Cells(z1, 2 * n), yi.Cells(z1 + 7, 2 * n + 1)).Address(False, False) & "&""""<>" & SH_YG & "!" & yg.Range(yg.Cells(L_R1, g + 1), yg.Cells(L_R1 + 7, g + 2)).Address(False, False) & "&""""))" & _
        "+SUMPRODUCT(--(" & yi.Range(yi.Cells(z1 + 8, 2 * n), yi.Cells(z2, 2 * n + 1)).Address(False, False) & "&""""<>" & SH_YG & "!" & yg.Range(yg.Cells(L_R1, g + 9), yg.Cells(L_R1 + 7, g + 10)).Address(False, False) & "&""""))" & _
        "+SUMPRODUCT(--(" & yi.Range(yi.Cells(YI_KV, 2 * n), yi.Cells(YI_KV + 2, 2 * n)).Address(False, False) & "&""""<>" & SH_YG & "!" & yg.Range(yg.Cells(R_KV, g + 7), yg.Cells(R_SKH, g + 7)).Address(False, False) & "&""""))"
    d = yi.Range(yi.Cells(z1, 2 * n), yi.Cells(z2, 2 * n + 1)).Address(False, False)
    f = "=IF(" & t & ">0,""! YAY_GRUP" & U("'a ba\u011Fl\u0131 de\u011Fil") & """,IF(COUNTA(" & d & ")=0,IF(" & yi.Cells(YI_USE, 2 * n).Address(False, False) & "="""","""",""! tabaka yok"")," & _
        "IF(COUNTA(" & d & ")<>COUNTIF(" & d & ","">0""),""! " & U("say\u0131 > 0 olmal\u0131") & """,IF(SUMPRODUCT(--((" & a & "="""")<>(" & k & "="""")))>0,""! " & U("Alt ya da kh bo\u015F") & """," & _
        "IF(SUMPRODUCT((" & yi.Range(yi.Cells(z1 + 1, 2 * n), yi.Cells(z2, 2 * n)).Address(False, False) & "<>"""")*(" & yi.Range(yi.Cells(z1, 2 * n), yi.Cells(z2 - 1, 2 * n)).Address(False, False) & "=""""))>0,""! " & U("bo\u015F sat\u0131r") & ""","""")&" & _
        "IF(SUMPRODUCT((" & yi.Range(yi.Cells(z1 + 1, 2 * n), yi.Cells(z2, 2 * n)).Address(False, False) & "<>"""")*(" & yi.Range(yi.Cells(z1 + 1, 2 * n), yi.Cells(z2, 2 * n)).Address(False, False) & "<=" & yi.Range(yi.Cells(z1, 2 * n), yi.Cells(z2 - 1, 2 * n)).Address(False, False) & "))>0,""! " & U("Alt artm\u0131yor") & """,""""))))" & _
        "&IF(AND(COUNTA(" & d & ")>0," & yi.Cells(YI_KV, 2 * n).Address(False, False) & "=""""),""! " & U("u\u00E7 kv bo\u015F") & """,""""))"
    If yi.Cells(YI_CHK, 2 * n).Formula <> f Then yi.Cells(YI_CHK, 2 * n).Formula = f
    ' kh at the middle of every metre
    a = yi.Range(yi.Cells(z1, 2 * n), yi.Cells(z2, 2 * n)).Address(True, False)
    k = yi.Range(yi.Cells(z1, 2 * n + 1), yi.Cells(z2, 2 * n + 1)).Address(True, False)
    f = "=IF(MAX(" & a & ")<ROW()-" & YI_D1 & "+0.5,"""",INDEX(" & k & ",COUNTIF(" & a & ",""<""&(ROW()-" & YI_D1 & "+0.5))+1))"
    With yi.Range(yi.Cells(YI_D1, 2 * n), yi.Cells(YI_D1 + YI_ND - 1, 2 * n))
        If .Cells(1, 1).Formula <> f Then .Formula = f
    End With
    With yi.Range(yi.Cells(YI_D1, 2 * n + 1), yi.Cells(YI_D1 + YI_ND - 1, 2 * n + 1))
        f = "=" & yi.Cells(YI_D1, 2 * n).Address(False, False)
        If .Cells(1, 1).Formula <> f Then .Formula = f
    End With
End Sub

Private Function MakeTable(yg As Worksheet) As Worksheet
    Dim ws As Worksheet, act As Object, n As Long, i As Long, c As Long, rg As Range, lb As Variant, x As Variant, fc As Object, navy As Long
    Set act = ThisWorkbook.ActiveSheet
    Set ws = ThisWorkbook.Worksheets.Add(Before:=yg)
    ws.Name = SH_YI
    ws.Activate
    navy = RGB(31, 58, 95)
    c = 2 * YI_NG + 1
    ws.Cells.Font.Name = "Arial": ws.Cells.Font.Size = 10
    ws.Cells(1, 1).Value = U("Do\u011Frusal zemin yaylar\u0131 (EK-2)"): ws.Cells(1, 1).Font.Bold = True: ws.Cells(1, 1).Font.Size = 14
    ws.Cells(2, 1).Value = U("Sar\u0131 h\u00FCcrelere yaz\u0131l\u0131r. Derinlik kaz\u0131k ba\u015F\u0131ndan (m). Hangi temelin hangi grubu kulland\u0131\u011F\u0131: INPUT 'Yay grubu'. p-y, t-z, Q-z: YAY_GRUP.")
    lb = Array("Yay grubu", U("Zemin ad\u0131 / not"), "Kullanan ayaklar", U("Kaz\u0131k ucu kv (kN/m)"), U("Y\u00FCzeysel temel kv (kN/m\u00B3)"), U("Y\u00FCzeysel temel kh (kN/m\u00B3)"), "Kontrol", "Tabaka")
    For i = 0 To 7
        ws.Cells(YI_NO + i, 1).Value = lb(i)
    Next i
    For i = 1 To YI_NL
        ws.Cells(YI_L1 + i - 1, 1).Value = i
    Next i
    ws.Cells(YI_D1 - 1, 1).Value = U("kh, derinli\u011Fe g\u00F6re (kN/m\u00B3)")
    For i = 1 To YI_ND
        ws.Cells(YI_D1 + i - 1, 1).Value = U((i - 1) & " \u2013 " & i & " m")
    Next i
    ws.Columns(1).ColumnWidth = 27
    ws.Range(ws.Columns(2), ws.Columns(c)).ColumnWidth = 8.5
    With ws.Range(ws.Cells(YI_NO, 1), ws.Cells(YI_L1 + YI_NL - 1, c))
        .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(201, 206, 214): .VerticalAlignment = xlCenter
    End With
    For Each x In Array(ws.Range(ws.Cells(YI_NO, 1), ws.Cells(YI_NO, c)), ws.Range(ws.Cells(YI_HDR, 1), ws.Cells(YI_HDR, c)), ws.Range(ws.Cells(YI_D1 - 1, 1), ws.Cells(YI_D1 - 1, c)))
        x.Interior.Color = navy: x.Font.Color = vbWhite: x.Font.Bold = True
    Next x
    With ws.Range(ws.Cells(YI_AD, 1), ws.Cells(YI_CHK, 1))
        .Interior.Color = RGB(238, 241, 245): .Font.Bold = True
    End With
    With ws.Range(ws.Cells(YI_L1, 1), ws.Cells(YI_L1 + YI_NL - 1, 1))
        .Interior.Color = RGB(238, 241, 245): .HorizontalAlignment = xlCenter
    End With
    ws.Range(ws.Cells(YI_D1, 1), ws.Cells(YI_D1 + YI_ND - 1, 1)).HorizontalAlignment = xlCenter
    For n = 1 To YI_NG
        For i = YI_NO To YI_CHK
            ws.Range(ws.Cells(i, 2 * n), ws.Cells(i, 2 * n + 1)).Merge
        Next i
        ws.Cells(YI_NO, 2 * n).Value = n
        ws.Cells(YI_HDR, 2 * n).Value = "Alt (m)"
        ws.Cells(YI_HDR, 2 * n + 1).Value = U("kh (kN/m\u00B3)")
        ws.Range(ws.Cells(YI_NO, 2 * n), ws.Cells(YI_NO, 2 * n + 1)).HorizontalAlignment = xlCenter
        ws.Range(ws.Cells(YI_D1 - 1, 2 * n), ws.Cells(YI_D1 - 1, 2 * n)).Value = n
        ws.Range(ws.Cells(YI_NO, 2 * n), ws.Cells(YI_L1 + YI_NL - 1, 2 * n)).Borders(xlEdgeLeft).Color = navy
        ws.Range(ws.Cells(YI_NO, 2 * n), ws.Cells(YI_L1 + YI_NL - 1, 2 * n)).Borders(xlEdgeLeft).Weight = xlMedium
    Next n
    ws.Rows(YI_HDR).HorizontalAlignment = xlCenter
    ws.Cells(YI_HDR, 1).HorizontalAlignment = xlLeft
    ws.Range(ws.Cells(YI_HDR, 2), ws.Cells(YI_HDR, c)).Font.Size = 8
    Typed ws.Range(ws.Cells(YI_AD, 2), ws.Cells(YI_AD, c))
    Typed ws.Range(ws.Cells(YI_KV, 2), ws.Cells(YI_KV + 2, c))
    Typed ws.Range(ws.Cells(YI_L1, 2), ws.Cells(YI_L1 + YI_NL - 1, c))
    ws.Range(ws.Cells(YI_AD, 2), ws.Cells(YI_USE, c)).HorizontalAlignment = xlLeft
    With ws.Range(ws.Cells(YI_USE, 2), ws.Cells(YI_USE, c))
        .WrapText = True: .Font.Size = 8: .VerticalAlignment = xlTop: .Interior.Color = RGB(238, 241, 245)
    End With
    ws.Rows(YI_USE).RowHeight = 68
    ws.Rows(YI_CHK).RowHeight = 24
    With ws.Range(ws.Cells(YI_CHK, 2), ws.Cells(YI_CHK, c))
        .WrapText = True: .Font.Size = 8: .Font.Bold = True: .Font.Color = RGB(192, 0, 0): .HorizontalAlignment = xlLeft
    End With
    ws.Range(ws.Cells(YI_KV, 2), ws.Cells(YI_KV + 2, c)).NumberFormat = "#,##0"
    For n = 1 To YI_NG
        ws.Range(ws.Cells(YI_L1, 2 * n + 1), ws.Cells(YI_L1 + YI_NL - 1, 2 * n + 1)).NumberFormat = "#,##0"
    Next n
    ' the picture: colour by kh, the number only where it changes
    Set rg = ws.Range(ws.Cells(YI_D1, 2), ws.Cells(YI_D1 + YI_ND - 1, c))
    rg.Font.Size = 8: rg.HorizontalAlignment = xlCenter: rg.RowHeight = 11
    For n = 1 To YI_NG
        ws.Range(ws.Cells(YI_D1, 2 * n), ws.Cells(YI_D1 + YI_ND - 1, 2 * n)).NumberFormat = ";;;"
        ws.Range(ws.Cells(YI_D1, 2 * n + 1), ws.Cells(YI_D1 + YI_ND - 1, 2 * n + 1)).NumberFormat = "#,##0"
        With ws.Range(ws.Cells(YI_D1 - 1, 2 * n), ws.Cells(YI_D1 + YI_ND - 1, 2 * n)).Borders(xlEdgeLeft)
            .LineStyle = xlContinuous: .Color = vbWhite: .Weight = xlThick
        End With
        ws.Cells(YI_D1 + 1, 2 * n + 1).Select       ' a relative formula of a format condition counts from the active cell
        With ws.Range(ws.Cells(YI_D1 + 1, 2 * n + 1), ws.Cells(YI_D1 + YI_ND - 1, 2 * n + 1))
            Set fc = .FormatConditions.Add(Type:=xlExpression, Formula1:="=" & ws.Cells(YI_D1 + 1, 2 * n + 1).Address(False, False) & "=" & ws.Cells(YI_D1, 2 * n + 1).Address(False, False))
            fc.NumberFormat = ";;;": fc.StopIfTrue = False      ' the colour scale still paints the cell
        End With
    Next n
    Set fc = rg.FormatConditions.AddColorScale(3)
    fc.ColorScaleCriteria(1).FormatColor.Color = RGB(250, 240, 220)
    fc.ColorScaleCriteria(2).FormatColor.Color = RGB(222, 184, 122)
    fc.ColorScaleCriteria(3).FormatColor.Color = RGB(176, 122, 62)
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.FreezePanes = False
    ActiveWindow.ScrollRow = 1: ActiveWindow.ScrollColumn = 1
    ws.Cells(YI_AD, 2).Select
    ActiveWindow.FreezePanes = True
    act.Activate
    Set MakeTable = ws
    Note "sheet " & SH_YI & " added (" & YI_NG & " spring groups, " & YI_NL & " layers)"
End Function

Private Sub WriteLabels(ws As Worksheet, ByVal c As Long)
    Dim n As Long, r As Long
    LinearLabels ws, c
    ws.Cells(B0, c).Value = U("p-y e\u011Frileri (statik). Derinlik kaz\u0131k ba\u015F\u0131ndan; y m, p kN/m.")
    ws.Cells(B0, c).Font.Bold = True
    For n = 1 To NCURVE
        r = B0 + 1 + (n - 1) * CR
        ws.Cells(r, c).Value = U("E\u011Fri"): ws.Cells(r, c + 1).Value = "Derinlik (m)"
        ws.Cells(r + 1, c).Value = n
        ws.Cells(r + 2, c + 1).Value = "y (m)": ws.Cells(r + 2, c + 2).Value = "p (kN/m)"
        Typed ws.Range(ws.Cells(r + 1, c + 1), ws.Cells(r + 1, c + 1))
        Typed ws.Range(ws.Cells(r + 3, c + 1), ws.Cells(r + 2 + NPT, c + 2))
    Next n
    ws.Cells(C0, c).Value = U("t-z tabakalar\u0131. \u00DCst / Alt kaz\u0131k ba\u015F\u0131ndan (m); z m, t kN/m.")
    ws.Cells(C0, c).Font.Bold = True
    For n = 1 To NLAY
        r = C0 + 1 + (n - 1) * LR
        ws.Cells(r, c).Value = "Tabaka": ws.Cells(r, c + 1).Value = U("\u00DCst (m)"): ws.Cells(r, c + 2).Value = "Alt (m)"
        ws.Cells(r + 1, c).Value = n
        ws.Cells(r + 2, c + 1).Value = "z (m)": ws.Cells(r + 2, c + 2).Value = "t (kN/m)"
        Typed ws.Range(ws.Cells(r + 1, c + 1), ws.Cells(r + 1, c + 2))
        Typed ws.Range(ws.Cells(r + 3, c + 1), ws.Cells(r + 2 + NTZ, c + 2))
    Next n
    ws.Cells(D0, c).Value = U("Q-z (kaz\u0131k ucu). z m, Q kN.")
    ws.Cells(D0, c).Font.Bold = True
    ws.Cells(D0 + 3, c + 1).Value = "z (m)": ws.Cells(D0 + 3, c + 2).Value = "Q (kN)"
    Typed ws.Range(ws.Cells(D0 + 4, c + 1), ws.Cells(D0 + 3 + NQZ, c + 2))
End Sub

' ---------------------------------------------------------------- seed
Private Sub SeedTop(ByVal folder As String)
    Dim tb As Range, mp As Range, yg As Worksheet, i As Long, src As String, srcNo As Long, path As String
    Dim opened As Object, sw As Workbook, kh As Variant, kv As Variant, skv As Variant, skh As Variant
    Dim keys As Object, ord As Collection, pass As Long, key As String, s As Long, nextS As Long, g As Long, n As Long
    If folder = "" Then folder = ThisWorkbook.Path & "\"
    If Right$(folder, 1) <> "\" Then folder = folder & "\"
    Set tb = ThisWorkbook.Names(N_TABLE).RefersToRange
    Set mp = ThisWorkbook.Names(N_MAP).RefersToRange
    For i = 1 To mp.Rows.Count
        If Not IsEmptyCell(mp.Cells(i, 1).Value) Then Err.Raise vbObjectError + 2, , "Column V already holds a map (row " & mp.Cells(i, 1).Row & "): the seed runs on an empty map only."
    Next i
    Set yg = EnsureSheet()
    Set opened = CreateObject("Scripting.Dictionary")
    Set keys = CreateObject("Scripting.Dictionary")
    On Error GoTo Fail
    For pass = 1 To 2
        For i = 1 To tb.Rows.Count
            If IsNum(tb.Cells(i, 1).Value) And Len(Trim$(CStr(tb.Cells(i, 2).Value))) > 0 Then
                src = UCase$(Trim$(CStr(tb.Cells(i, 4).Value)))
                If (pass = 1 And src = "8'8") Or (pass = 2 And src Like "KA#") Then
                    path = FindSource(folder, src)
                    Set sw = OpenSource(path, opened)
                    skv = Empty: skh = Empty
                    If src = "8'8" Then
                        srcNo = CLng(tb.Cells(i, 5).Value)
                        kh = Read88(sw, srcNo, kv)
                    Else
                        kh = ReadKa(sw, kv, skv, skh)
                    End If
                    key = SoilKey(kh, kv)
                    If keys.Exists(key) Then
                        s = keys(key)
                    Else
                        nextS = nextS + 1: s = nextS: keys(key) = s
                        g = BlockCol(yg, s, True)
                        For n = 1 To NKH
                            If n <= UBound(kh, 1) Then
                                yg.Cells(L_R1 + n - 1, g + 1).Value = kh(n, 1): yg.Cells(L_R1 + n - 1, g + 2).Value = kh(n, 2)
                            End If
                        Next n
                        yg.Cells(R_KV, g + 7).Value = kv
                    End If
                    If Not IsEmpty(skv) Then
                        g = BlockCol(yg, s, False)
                        If IsEmptyCell(yg.Cells(R_SKV, g + 7).Value) Then
                            yg.Cells(R_SKV, g + 7).Value = skv: yg.Cells(R_SKH, g + 7).Value = skh
                        ElseIf Not SameVal(yg.Cells(R_SKV, g + 7).Value, skv) Or Not SameVal(yg.Cells(R_SKH, g + 7).Value, skh) Then
                            Note "! " & src & ": shallow kv / kh " & skv & " / " & skh & " differ from spring group " & s & "'s (kept)"
                        End If
                    End If
                    mp.Cells(i, 1).Value = s
                    Note "seed: No " & tb.Cells(i, 1).Value & " (" & tb.Cells(i, 2).Value & ", " & src & ") -> spring group " & s
                End If
            End If
        Next i
    Next pass
    CloseAll opened
    Exit Sub
Fail:
    Dim d As String: d = Err.Description
    CloseAll opened
    Err.Raise vbObjectError + 3, , d
End Sub

' 8'8: T_ZEMIN_TABAKA row of group no (6 pairs on a row) -> n x 2 array; tip kv from T_KAZIK_UC_KV
Private Function Read88(sw As Workbook, ByVal no As Long, ByRef kv As Variant) As Variant
    Dim gt As Range, zt As Range, kt As Range, i As Long, r As Long, n As Long, a() As Variant, j As Long
    Set gt = sw.Names("T_GRUP_TABLO").RefersToRange
    Set zt = sw.Names("T_ZEMIN_TABAKA").RefersToRange
    Set kt = sw.Names("T_KAZIK_UC_KV").RefersToRange
    For i = 1 To gt.Rows.Count
        If IsNum(gt.Cells(i, 1).Value) Then
            If CLng(gt.Cells(i, 1).Value) = no Then r = i: Exit For
        End If
    Next i
    If r = 0 Then Err.Raise vbObjectError + 4, , "8'8 group " & no & " not in T_GRUP_TABLO."
    ReDim a(1 To NKH, 1 To 2)
    For j = 1 To zt.Columns.Count - 1 Step 2
        If IsNum(zt.Cells(r, j).Value) Then
            n = n + 1
            a(n, 1) = zt.Cells(r, j).Value: a(n, 2) = zt.Cells(r, j + 1).Value
        End If
    Next j
    kv = kt.Cells(r, 1).Value
    Read88 = Trim2(a, n)
End Function

Private Function ReadKa(sw As Workbook, ByRef kv As Variant, ByRef skv As Variant, ByRef skh As Variant) As Variant
    Dim zt As Range, i As Long, n As Long, a() As Variant
    Set zt = sw.Names("KA_ZEMIN_TABAKA").RefersToRange
    ReDim a(1 To NKH, 1 To 2)
    For i = 1 To zt.Rows.Count
        If IsNum(zt.Cells(i, 1).Value) Then
            n = n + 1
            If n > NKH Then Err.Raise vbObjectError + 5, , sw.Name & ": more than " & NKH & " layers."
            a(n, 1) = zt.Cells(i, 1).Value: a(n, 2) = zt.Cells(i, 2).Value
        End If
    Next i
    kv = sw.Names("KA_KAZIK_UC_KV").RefersToRange.Value
    skv = sw.Names("KA_TEMEL_KV").RefersToRange.Value
    skh = sw.Names("KA_TEMEL_KH").RefersToRange.Value
    ReadKa = Trim2(a, n)
End Function

Private Function Trim2(a() As Variant, ByVal n As Long) As Variant
    Dim b() As Variant, i As Long
    If n = 0 Then n = 1
    ReDim b(1 To n, 1 To 2)
    For i = 1 To n
        b(i, 1) = a(i, 1): b(i, 2) = a(i, 2)
    Next i
    Trim2 = b
End Function

Private Function SoilKey(kh As Variant, kv As Variant) As String
    Dim i As Long, s As String
    For i = 1 To UBound(kh, 1)
        s = s & CStr(kh(i, 1)) & "/" & CStr(kh(i, 2)) & ";"
    Next i
    SoilKey = s & "kv" & CStr(kv)
End Function

' 8'8 -> 8'8_*.xlsm; KAn -> 8'6*_KAn.xlsm, one match in folder (EK2_PY FindSource)
Private Function FindSource(ByVal folder As String, ByVal src As String) As String
    Dim pat As String, f As String, n As Long, hit As String
    If src = "8'8" Then pat = "8'8_*.xlsm" Else pat = "8'6*_" & src & ".xlsm"
    f = Dir(folder & pat)
    Do While f <> ""
        If Left$(f, 2) <> "~$" Then n = n + 1: hit = folder & f
        f = Dir()
    Loop
    If n <> 1 Then Err.Raise vbObjectError + 6, , n & " files match " & pat & " in " & folder
    FindSource = hit
End Function

Private Function OpenSource(ByVal path As String, opened As Object) As Workbook
    Dim w As Workbook, nm As String
    nm = Mid$(path, InStrRev(path, "\") + 1)
    For Each w In Application.Workbooks
        If StrComp(w.FullName, path, vbTextCompare) = 0 Then Set OpenSource = w: Exit Function
        If StrComp(w.Name, nm, vbTextCompare) = 0 Then Err.Raise vbObjectError + 7, , "Another " & nm & " is open (" & w.FullName & ")."
    Next w
    Application.EnableEvents = False
    Set OpenSource = Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=True)
    Application.EnableEvents = True
    opened(OpenSource.Name) = 1
    ThisWorkbook.Activate
End Function

Private Sub CloseAll(opened As Object)
    Dim k As Variant
    If opened Is Nothing Then Exit Sub
    For Each k In opened.keys
        Application.Workbooks(CStr(k)).Close SaveChanges:=False
    Next k
    opened.RemoveAll
End Sub

' ---------------------------------------------------------------- helpers
Private Function BandCol(ws As Worksheet, ByVal g As Long) As Long
    Dim c As Long
    For c = 1 To LastCol(ws) Step BW
        If IsNum(ws.Cells(R_HDR, c).Value) Then
            If CDbl(ws.Cells(R_HDR, c).Value) = g Then BandCol = c: Exit Function
        End If
    Next c
End Function

Private Function LastCol(ws As Worksheet) As Long
    With ws.UsedRange
        LastCol = .Column + .Columns.Count - 1
    End With
End Function

Private Function HasName(ByVal n As String) As Boolean
    Dim x As Name
    On Error Resume Next
    Set x = ThisWorkbook.Names(n)
    HasName = Not x Is Nothing
End Function

Private Function IsEmptyCell(ByVal v As Variant) As Boolean
    If IsEmpty(v) Then
        IsEmptyCell = True
    ElseIf VarType(v) = vbString Then
        IsEmptyCell = (Len(Trim$(v)) = 0)
    End If
End Function

Private Function SameVal(ByVal a As Variant, ByVal b As Variant) As Boolean
    If IsEmptyCell(a) And IsEmptyCell(b) Then SameVal = True: Exit Function
    If IsError(a) Or IsError(b) Then Exit Function
    If IsNum(a) And IsNum(b) Then SameVal = (CDbl(a) = CDbl(b)): Exit Function
    SameVal = (CStr(a) = CStr(b))
End Function

Private Function IsNum(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbLong, vbInteger, vbCurrency, vbSingle: IsNum = True
    End Select
End Function

Private Sub Typed(ByVal rng As Range)
    rng.Interior.Color = RGB(255, 242, 204)
End Sub

Private Sub Note(ByVal s As String)
    lg = lg & s & vbLf
End Sub

Private Sub WriteReport(ByVal reportFile As String, ByVal s As String)
    Dim f As Integer
    If reportFile = "" Then Exit Sub
    f = FreeFile
    Open reportFile For Output As #f
    Print #f, s
    Close #f
End Sub

Private Sub ShowMsg(ByVal s As String)
    On Error Resume Next
    Application.Run "UiLog", s
    If Err.Number <> 0 Then Err.Clear: MsgBox s, vbInformation, MSG_TITLE
End Sub

Private Function U(ByVal s As String) As String
    Dim p As Long
    p = InStr(1, s, "\u", vbBinaryCompare)
    Do While p > 0
        s = Left$(s, p - 1) & ChrW(CLng("&H" & Mid$(s, p + 2, 4))) & Mid$(s, p + 6)
        p = InStr(p + 1, s, "\u", vbBinaryCompare)
    Loop
    U = s
End Function
