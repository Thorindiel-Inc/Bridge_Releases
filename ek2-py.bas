Attribute VB_Name = "EK2_PY"
Option Explicit
' ============================================================================
'  EK2_PY - EK-2 workbook: the single home of the p-y / t-z / Q-z inputs (owner 2026-12-10, Q1-Q12;
'  docs/plans/ek2-py-inputs-plan.md stage A). On the feed (scripts/global_toc/).
'  Sheet PY right after INPUT, one band per filled row of KIN_GRUP_TABLO (INPUT; No, Grup adi, Not, Kaynak,
'  Kaynak grup no, Kinematik), in the 8'8 band layout of tools/foundation_build/PY_SAYFA.bas (THE ONE PLACE of the
'  layout; the constants below are a copy, change them together). Row R_HDR of a band holds the group No (the key the
'  readers look for); workbook name M_PY_GRUP = PY!$2:$2.
'  Numbering (owner 2026-12-11): No 1-4 = abutments (A1 = 1, A2 = 2, 3 / 4 kept for A3 / A4), No 5-24 = pier groups
'  of 8'8 (8'8 group n = No 4 + n). A row is filled when No is a number and Grup adi is not empty.
'  Block A D / sX / sY are value cells written by the geometry pull from the source workbook of the row (Kaynak 8'8:
'  G_AYAK_TABLOSU col 11 / T_KAZIK_ARALIK_X / _Y of the group; Kaynak KAn: KA_KAZIK_CAP / KA_KAZIK_ARALIK_BOYUNA /
'  _ENINE), so the group factors beta-G and the Pm defaults are the source's own.
'  Entries: EK2_PY_BANTLAR (window 'PY bantlarini guncelle'; stage C 2026-12-11b, owner poll 2026-12-11: the upkeep
'  runs here only, KKZE_GRUP untouched): the sheet when missing; a band whose No is no filled row any more is cleared
'  (11 columns, rows R_HDR..LAST) when no typed cell holds a value, else asked once (Yes clears, No keeps; the TEMEL_GRUP
'  PyPlan rule; D / sX / sY are pulled values and do not count); then one empty band for every filled row that has none,
'  in the first free band slot (a cleared band's slot is taken again). A changed No is a remove + an add. Bands that stay
'  are never rewritten. EK2_PY_GEOMETRI (window: D / sX / sY of every band from its source workbook, found next to this
'  workbook; a file dialog when none or several match). EK2_PY_AKTAR (window 'PY egrilerini ice aktar'; stage C): the
'  curve import of KA_PY ImportTop / TEMEL_GRUP PyImportTop into one band (file in the A1_Py-Tz-Qz.xlsx layout, opened
'  read-only and closed unsaved: p-y points and depths, t-z points and top / bottom, Q-z points; y / z / Pm never
'  written); band = the one under the active cell on PY, else picked; points / depths already in the band are replaced
'  after one Yes. The KKZE_<group> sheets link to the band (stage D, KKZE_GRUP 2026-12-11b).
'  Window rows (owner 2026-12-14, merge): bands and geometry run from EK2_YAY 'Tablodan guncelle' through
'  EK2_PY_BANT_TXT / EK2_PY_GEO_TXT (log text back); EK2_PY_BANTLAR / EK2_PY_GEOMETRI stay for scripts, without a row.
'  The import ends with the EK-2 page refresh (KKZE_GRUP.KKZE_GATE_RUN, skipped when absent).
'  Scripted, no dialog: EK2_PY_BANT_RUN reportFile [, clearWithData] (a band with values is kept unless clearWithData),
'  EK2_PY_GEO_RUN reportFile, folder ("" = this workbook's folder), EK2_PY_AKTAR_RUN reportFile, No, srcPath
'  [, overwrite] (points / depths in the band and overwrite False = STOPPED, nothing written).
'  Bands can leave gaps (a cleared band): every band search steps through the band starts up to the used range, as the
'  readers MIDAS_TEMEL / TEMEL_YAY_CEK do.
' ============================================================================

Private Const SCRIPT_ID As String = "ek2-py"
Private Const SCRIPT_VERSION As String = "2026-12-19a"
Private Const SCRIPT_CHANGELOG As String = "Run from the project input app, the app gives the file (the Excel file window stays for every other start). 2026-12-14a: Window: bands and geometry pull run from the EK2_YAY row 'Tablodan guncelle' (their own rows removed); the curve import ends with the EK-2 page refresh. 2026-12-11c: The import report no longer notes a KKZE band copy (the KKZE sheets link to the band). 2026-12-11b: Band upkeep from the KKZE group table (a removed row's band cleared, after a question when it holds values) and the import of an A1_Py-Tz-Qz.xlsx file into a band. Before: New: PY sheet in EK-2 with one p-y / t-z / Q-z band per row of the KKZE group table (8'8 band layout), and the pull of D / sX / sY from the 8'8 / KA workbooks"
Private Const MSG_TITLE As String = "EK2_PY"
'@TOOL 39|Girdiler|PY e\u011Frilerini i\u00E7e aktar|EK2_PY.EK2_PY_AKTAR|PY|A1_Py-Tz-Qz.xlsx d\u00FCzenindeki bir dosyan\u0131n p-y e\u011Frilerini (P-Y bloklar\u0131n\u0131n statik y / p s\u00FCtunlar\u0131), t-z tabakalar\u0131n\u0131 (T-Z, z m / t kN/m) ve Q-z noktalar\u0131n\u0131 (Q-Z, z mm -> m / Q kN) PY sayfas\u0131nda bir grubun band\u0131na yazar. Bant: PY sayfas\u0131nda se\u00E7ili h\u00FCcrenin band\u0131, de\u011Filse sorulur. E\u011Fri derinliklerini ve t-z tabakalar\u0131n\u0131n \u00FCst / alt\u0131n\u0131 da yazar. Bantta nokta, derinlik veya \u00FCst / alt varsa \u00F6nce sorar. y_ST / y_EQ, z_ST / z_EQ ve Pm h\u00FCcrelerine dokunulmaz; bo\u015F kalanlar\u0131 sonu\u00E7ta listeler.|

' ---- band layout: copy of tools/foundation_build/PY_SAYFA.bas (THE ONE PLACE); change them together ----
Private Const BW As Long = 11
Private Const R_HDR As Long = 2
Private Const A0 As Long = 4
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
Private Const PM_AVG As Long = 6
Private Const LAST As Long = D0 + 3 + NQZ   ' 1304, last row of a band
' ---- source file of the import (owner's A1_Py-Tz-Qz.xlsx layout): copy of KA_PY / TEMEL_GRUP PY_SRC_ constants ----
Private Const PY_SRC_C1 As Long = 2
Private Const PY_SRC_BW As Long = 13
Private Const PY_SRC_HDR As Long = 2
Private Const PY_SRC_Y As Long = 2
Private Const PY_SRC_R1 As Long = 5
Private Const TZ_SRC_R1 As Long = 8
Private Const TZ_SRC_LR As Long = 15
Private Const TZ_SRC_CZ As Long = 5
Private Const TZ_SRC_RNG As Long = 5
Private Const QZ_SRC_R1 As Long = 7
Private Const QZ_SRC_CZ As Long = 2

Private Const SH As String = "PY"
Private Const SH_IN As String = "INPUT"
Private Const NAME_ANCHOR As String = "M_PY_GRUP"
Private Const N_TABLE As String = "KIN_GRUP_TABLO"
Private Const COL_NO As Long = 1
Private Const COL_NAME As Long = 2
Private Const COL_SRC As Long = 4
Private Const COL_SRCNO As Long = 5

Private lg As String
Private askUser As Boolean

' ---------------------------------------------------------------- entries
Public Sub EK2_PY_BANTLAR()
    askUser = True
    ShowMsg BandsTop(False)
End Sub

Public Sub EK2_PY_GEOMETRI()
    askUser = True
    ShowMsg GeoTop("")
End Sub

' clearWithData: a removed row's band that holds values is cleared too (the window asks instead); default kept
Public Sub EK2_PY_BANT_RUN(ByVal reportFile As String, Optional ByVal clearWithData As Boolean = False)
    askUser = False
    WriteReport reportFile, BandsTop(clearWithData)
End Sub

Public Sub EK2_PY_GEO_RUN(ByVal reportFile As String, ByVal folder As String)
    askUser = False
    WriteReport reportFile, GeoTop(folder)
End Sub

Public Sub EK2_PY_AKTAR()
    askUser = True
    ShowMsg WithGate(ImportTop(0, "", False))
End Sub

' scripted: g = the band's No, srcPath = the curve file; overwrite False stops (nothing written) when the band holds
' points / depths, True empties them first
Public Sub EK2_PY_AKTAR_RUN(ByVal reportFile As String, ByVal g As Long, ByVal srcPath As String, Optional ByVal overwrite As Boolean = False)
    askUser = False
    WriteReport reportFile, WithGate(ImportTop(g, srcPath, overwrite))
End Sub

' chain steps for EK2_YAY 'Tablodan guncelle' (owner 2026-12-14): the log text comes back, ask = questions allowed
Public Function EK2_PY_BANT_TXT(ByVal ask As Boolean, Optional ByVal clearWithData As Boolean = False) As String
    askUser = ask
    EK2_PY_BANT_TXT = BandsTop(clearWithData)
End Function

Public Function EK2_PY_GEO_TXT(ByVal ask As Boolean, Optional ByVal folder As String = "") As String
    askUser = ask
    EK2_PY_GEO_TXT = GeoTop(folder)
End Function

' after an import that ended OK: the EK-2 report pages follow (gates, print areas); skipped without KKZE_GRUP
Private Function WithGate(ByVal s As String) As String
    Dim r As Variant
    WithGate = s
    If Right$(s, 2) <> "OK" Then Exit Function
    On Error Resume Next
    r = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!KKZE_GRUP.KKZE_GATE_RUN")
    If Err.Number = 0 Then WithGate = s & vbLf & CStr(r)
    Err.Clear
End Function

' the band column of group No g on the PY sheet (0 = none); band starts 1, 1 + BW, ... up to the used range (gaps allowed)
Public Function EK2_PY_BANT_SUTUN(ByVal g As Long) As Long
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SH)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    EK2_PY_BANT_SUTUN = BandCol(ws, g)
End Function

' ---------------------------------------------------------------- bands
Private Function BandsTop(ByVal clearWithData As Boolean) As String
    Dim wb As Workbook, ws As Worksheet, tb As Range, r As Long, g As Long, c As Long, nNew As Long, nOld As Long, nDel As Long, calc As Long
    Dim want As Object, seen As Object, delB As Collection, askB As Collection, b As Variant, v As Variant, key As String, n As Long, msg As String
    On Error GoTo Fail
    lg = ""
    Set wb = ThisWorkbook
    Set tb = wb.Names(N_TABLE).RefersToRange
    If tb.Columns.Count < COL_SRCNO Then Err.Raise vbObjectError + 1, , N_TABLE & " = " & tb.Address(False, False) & U(": Kaynak / Kaynak grup no s\u00FCtunlar\u0131 yok.")
    CheckTable tb
    calc = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = -4135
    On Error Resume Next
    Set ws = wb.Worksheets(SH)
    On Error GoTo Fail
    If ws Is Nothing Then Set ws = MakeSheet(wb)
    Set want = CreateObject("Scripting.Dictionary")
    For r = 1 To tb.Rows.Count
        If RowFilled(tb, r) Then want(CStr(CLng(tb.Cells(r, COL_NO).Value))) = r
    Next r
    ' bands whose No is no filled row: empty -> cleared, values -> asked (window) / clearWithData (scripted)
    Set seen = CreateObject("Scripting.Dictionary")
    Set delB = New Collection: Set askB = New Collection
    For c = 1 To LastCol(ws) Step BW
        v = ws.Cells(R_HDR, c).Value
        If IsNum(v) Then
            key = NumTx(v)
            If seen.Exists(key) Then
                Note "! No " & key & " has two bands (columns " & ColTx(ws, CLng(seen(key))) & " / " & ColTx(ws, c) & "): the readers take the first"
            Else
                seen.Add key, c
            End If
            If Not want.Exists(key) Then
                n = BandData(ws, c, False)
                If n = 0 Then delB.Add Array(c, key) Else askB.Add Array(c, key, n)
            End If
        End If
    Next c
    If askB.Count > 0 Then
        If askUser Then
            For Each b In askB
                msg = msg & "  No " & b(1) & U(" (s\u00FCtun ") & ColTx(ws, CLng(b(0))) & "): " & b(2) & U(" dolu h\u00FCcre") & vbLf
            Next b
            Application.ScreenUpdating = True
            If Ask(U("PY sayfas\u0131nda bu No'lar\u0131n bantlar\u0131nda yaz\u0131lm\u0131\u015F de\u011Ferler var, ama No'lar art\u0131k KKZE Gruplar\u0131 tablosunda yok:") & vbLf & msg & vbLf & _
                U("Bantlar silinsin mi? Evet: band\u0131n 11 s\u00FCtunu temizlenir. Hay\u0131r: bantlar kal\u0131r.")) = vbYes Then clearWithData = True
            Application.ScreenUpdating = False
        End If
        For Each b In askB
            If clearWithData Then
                delB.Add Array(b(0), b(1))
            Else
                Note "! No " & b(1) & ": no row in " & N_TABLE & ", band at column " & ColTx(ws, CLng(b(0))) & " holds " & b(2) & " typed cells: kept"
            End If
        Next b
    End If
    For Each b In delB
        ClearBand ws, CLng(b(0))
        seen.Remove CStr(b(1))
        Note "- band No " & b(1) & " cleared (column " & ColTx(ws, CLng(b(0))) & ")"
        nDel = nDel + 1
    Next b
    For r = 1 To tb.Rows.Count
        If RowFilled(tb, r) Then
            g = CLng(tb.Cells(r, COL_NO).Value)
            If BandCol(ws, g) = 0 Then
                c = FreeSlot(ws)
                WriteBand ws, c, g
                Note "+ band No " & g & " (" & CStr(tb.Cells(r, COL_NAME).Value) & ") at column " & ColTx(ws, c)
                nNew = nNew + 1
            Else
                nOld = nOld + 1
            End If
        End If
    Next r
    Application.Calculation = calc
    Application.Calculate
    Application.ScreenUpdating = True
    BandsTop = lg & "bands new " & nNew & ", kept " & nOld & ", cleared " & nDel & vbLf & "OK"
    Exit Function
Fail:
    Application.Calculation = -4105
    Application.ScreenUpdating = True
    BandsTop = lg & "FAIL: " & Err.Description
End Function

' No used twice, or a filled row without a number, stops before anything is written
Private Sub CheckTable(tb As Range)
    Dim seen As Object, r As Long, v As Variant, g As Long
    Set seen = CreateObject("Scripting.Dictionary")
    For r = 1 To tb.Rows.Count
        v = tb.Cells(r, COL_NO).Value
        If Trim$(CStr(tb.Cells(r, COL_NAME).Value)) <> "" Then
            If Not IsNumeric(v) Or IsEmpty(v) Then Err.Raise vbObjectError + 2, , N_TABLE & U(" sat\u0131r ") & r & U(": grup ad\u0131 var, No yok.")
            g = CLng(v)
            If g < 1 Then Err.Raise vbObjectError + 2, , N_TABLE & U(" sat\u0131r ") & r & ": No " & g & U(" ge\u00E7ersiz.")
            If seen.Exists(g) Then Err.Raise vbObjectError + 3, , "No " & g & U(" tabloda iki kez var.")
            seen(g) = 1
        End If
    Next r
End Sub

Private Function RowFilled(tb As Range, ByVal r As Long) As Boolean
    Dim v As Variant
    v = tb.Cells(r, COL_NO).Value
    If IsEmpty(v) Or Not IsNumeric(v) Then Exit Function
    RowFilled = (Trim$(CStr(tb.Cells(r, COL_NAME).Value)) <> "")
End Function

Private Function BandCol(ws As Worksheet, ByVal g As Long) As Long
    Dim c As Long, v As Variant
    For c = 1 To LastCol(ws) Step BW
        v = ws.Cells(R_HDR, c).Value
        If IsNum(v) Then
            If CDbl(v) = g Then BandCol = c: Exit Function
        End If
    Next c
End Function

Private Function LastCol(ws As Worksheet) As Long
    With ws.UsedRange
        LastCol = .Column + .Columns.Count - 1
    End With
End Function

' first band start whose header cell is empty and whose band cells are all empty, else the one after the last band
' (TEMEL_GRUP PyFreeSlot)
Private Function FreeSlot(ws As Worksheet) As Long
    Dim c As Long, last As Long
    last = LastCol(ws)
    For c = 1 To last + BW Step BW
        If Len(ws.Cells(R_HDR, c).Formula) = 0 Then
            If Application.WorksheetFunction.CountA(ws.Range(ws.Cells(R_HDR, c), ws.Cells(LAST, c + BW - 1))) = 0 Then FreeSlot = c: Exit Function
        End If
    Next c
    FreeSlot = c
End Function

Private Function MakeSheet(wb As Workbook) As Worksheet
    Dim ws As Worksheet, wi As Worksheet, nm As Name
    Set wi = wb.Worksheets(SH_IN)
    On Error Resume Next
    Set nm = wb.Names(NAME_ANCHOR)
    On Error GoTo 0
    If Not nm Is Nothing Then Err.Raise vbObjectError + 4, , "name " & NAME_ANCHOR & " exists already (" & nm.RefersTo & ") without a sheet " & SH
    Set ws = wb.Worksheets.Add(After:=wi)
    ws.Name = SH
    ws.Cells.Font.Name = wi.Range("P20").Font.Name
    ws.Cells.Font.Size = wi.Range("P20").Font.Size
    ws.Cells.VerticalAlignment = -4108
    ws.Cells(1, 1).Value = U("p-y / t-z / Q-z YAYLARI (tek giri\u015F yeri: 8'8 MIDAS_TEMEL, kenar ayaklar ve kinematik bu sayfay\u0131 okur)")
    ws.Cells(1, 1).Font.Bold = True
    ws.Cells(1, 1).Font.Size = wi.Range("P20").Font.Size + 2
    wb.Names.Add Name:=NAME_ANCHOR, RefersTo:="='" & SH & "'!$" & R_HDR & ":$" & R_HDR
    Note "sheet " & SH & " after " & SH_IN & ", name " & NAME_ANCHOR & " = " & wb.Names(NAME_ANCHOR).RefersTo
    Set MakeSheet = ws
End Function

' ---------------------------------------------------------------- geometry pull
Private Function GeoTop(ByVal folder As String) As String
    Dim wb As Workbook, ws As Worksheet, tb As Range, r As Long, g As Long, c As Long, src As String, sNo As Long
    Dim files As Object, path As String, sw As Workbook, opened As Object, k As Variant, d As Variant, sx As Variant, sy As Variant
    Dim nSet As Long, nSame As Long, calc As Long
    On Error GoTo Fail
    lg = ""
    Set wb = ThisWorkbook
    Set ws = wb.Worksheets(SH)
    Set tb = wb.Names(N_TABLE).RefersToRange
    If folder = "" Then folder = wb.Path
    If Right$(folder, 1) <> "\" Then folder = folder & "\"
    Set files = CreateObject("Scripting.Dictionary")
    Set opened = CreateObject("Scripting.Dictionary")
    calc = Application.Calculation
    Application.ScreenUpdating = False
    For r = 1 To tb.Rows.Count
        If RowFilled(tb, r) Then
            g = CLng(tb.Cells(r, COL_NO).Value)
            c = BandCol(ws, g)
            src = UCase$(Trim$(CStr(tb.Cells(r, COL_SRC).Value)))
            If c = 0 Then
                Note "! No " & g & ": no band (run 'PY bantlarini kur' first), skipped"
            ElseIf src = "" Then
                Note "! No " & g & ": Kaynak empty, skipped"
            Else
                If Not files.Exists(src) Then
                    path = FindSource(folder, src)
                    If path = "" Then Err.Raise vbObjectError + 10, , U("Kaynak ") & src & U(" dosyas\u0131 bulunamad\u0131 (") & folder & ")."
                    Set sw = OpenSource(path, opened)
                    Set files(src) = sw
                    If Left$(src, 2) = "KA" Then CheckKa sw, src
                End If
                Set sw = files(src)
                sNo = 1
                If IsNumeric(tb.Cells(r, COL_SRCNO).Value) And Not IsEmpty(tb.Cells(r, COL_SRCNO).Value) Then sNo = CLng(tb.Cells(r, COL_SRCNO).Value)
                If src = "8'8" Then
                    d = Ev(sw, "IFERROR(INDEX(INDEX(G_AYAK_TABLOSU,0,11),MATCH(" & sNo & ",T_GRUP_NO,0)),"""")")
                    sx = Ev(sw, "IFERROR(INDEX(T_KAZIK_ARALIK_X,MATCH(" & sNo & ",INDEX(T_GRUP_TABLO,0,1),0)),"""")")
                    sy = Ev(sw, "IFERROR(INDEX(T_KAZIK_ARALIK_Y,MATCH(" & sNo & ",INDEX(T_GRUP_TABLO,0,1),0)),"""")")
                Else
                    d = Ev(sw, "IFERROR(N(KA_KAZIK_CAP),"""")")
                    sx = Ev(sw, "IFERROR(N(KA_KAZIK_ARALIK_BOYUNA),"""")")
                    sy = Ev(sw, "IFERROR(N(KA_KAZIK_ARALIK_ENINE),"""")")
                End If
                If PutGeo(ws, c, d, sx, sy) Then nSet = nSet + 1 Else nSame = nSame + 1
                Note "No " & g & " <- " & sw.Name & " group " & sNo & ": D " & CStr(d) & ", sX " & CStr(sx) & ", sY " & CStr(sy)
            End If
        End If
    Next r
    CloseAll opened
    Application.Calculate
    Application.ScreenUpdating = True
    GeoTop = lg & "bands changed " & nSet & ", unchanged " & nSame & vbLf & "OK"
    Exit Function
Fail:
    Dim e As String
    e = Err.Description
    On Error Resume Next
    CloseAll opened
    Application.ScreenUpdating = True
    GeoTop = lg & "FAIL: " & e
End Function

' an empty result stays empty; True when a cell changed
Private Function PutGeo(ws As Worksheet, ByVal c As Long, ByVal d As Variant, ByVal sx As Variant, ByVal sy As Variant) As Boolean
    Dim v As Variant, k As Long, cc As Long
    v = Array(d, sx, sy)
    For k = 0 To 2
        cc = c + 1 + 2 * k
        If CStr(ws.Cells(A0 + 1, cc).Value) <> CStr(v(k)) Or ws.Cells(A0 + 1, cc).HasFormula Then
            If CStr(v(k)) = "" Then ws.Cells(A0 + 1, cc).ClearContents Else ws.Cells(A0 + 1, cc).Value = CDbl(v(k))
            PutGeo = True
        End If
    Next k
End Function

Private Function Ev(sw As Workbook, ByVal f As String) As Variant
    Dim v As Variant
    v = sw.Worksheets(SH_IN).Evaluate(f)
    If IsError(v) Then v = ""
    Ev = v
End Function

' KAn file: KA_SECIM noted (A1 in KA1, A2 in KA2 today); not a stop, because how abutment types map to the bridge
' ends is open (owner 2026-12-11: 1-4 abutment types)
Private Sub CheckKa(sw As Workbook, ByVal src As String)
    Dim sel As String
    sel = UCase$(Trim$(CStr(Ev(sw, "KA_SECIM"))))
    If sel <> "A" & Mid$(src, 3) Then Note "! " & sw.Name & ": KA_SECIM = '" & sel & "' for Kaynak " & src Else Note sw.Name & ": KA_SECIM " & sel
End Sub

' 8'8 -> 8'8_*.xlsm; KAn -> 8'6*_KAn.xlsm; one match next to this workbook, else a dialog (window) or "" (scripted)
Private Function FindSource(ByVal folder As String, ByVal src As String) As String
    Dim pat As String, f As String, n As Long, hit As String, v As Variant
    If src = "8'8" Then
        pat = "8'8_*.xlsm"
    ElseIf src Like "KA#" Then
        pat = "8'6*_" & src & ".xlsm"
    Else
        Err.Raise vbObjectError + 12, , U("Kaynak '") & src & U("' tan\u0131nm\u0131yor (8'8, KA1-KA4).")
    End If
    f = Dir(folder & pat)
    Do While f <> ""
        If Left$(f, 2) <> "~$" Then n = n + 1: hit = folder & f
        f = Dir()
    Loop
    If n = 1 Then FindSource = hit: Exit Function
    If Not askUser Then
        If n > 1 Then Err.Raise vbObjectError + 13, , n & " files match " & pat & " in " & folder
        Exit Function
    End If
    v = AppFile(U("Kaynak ") & src & U(" dosyas\u0131n\u0131 se\u00E7in"), "*.xlsm", folder, pat)
    If v = "?" Then v = Application.GetOpenFilename("Excel (*.xlsm),*.xlsm", , U("Kaynak ") & src & U(" dosyas\u0131n\u0131 se\u00E7in"))
    If VarType(v) = vbString Then If v = "" Then v = False
    If VarType(v) = vbString Then FindSource = CStr(v)
End Function

' read-only, hidden from recalculation, an already-open copy reused (the DEGER_CAGIRMA OpenSource way)
Private Function OpenSource(ByVal path As String, opened As Object) As Workbook
    Dim w As Workbook, nm As String
    nm = Mid$(path, InStrRev(path, "\") + 1)
    For Each w In Application.Workbooks
        If StrComp(w.FullName, path, vbTextCompare) = 0 Then Set OpenSource = w: Exit Function
        If StrComp(w.Name, nm, vbTextCompare) = 0 Then Err.Raise vbObjectError + 14, , U("Ba\u015Fka bir ") & nm & U(" a\u00E7\u0131k (") & w.FullName & U("). \u00D6nce kapat\u0131n.")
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
    For Each k In opened.Keys
        Application.Workbooks(CStr(k)).Close SaveChanges:=False
    Next k
    opened.RemoveAll
End Sub

' ---------------------------------------------------------------- curve import (port of KA_PY ImportTop, band by No)
Private Function ImportTop(ByVal g As Long, ByVal srcPath As String, ByVal overwrite As Boolean) As String
    Dim wb As Workbook, ws As Worksheet, c As Long, p As String, v As Variant, calc As Long, nm As Name, rg As Range
    Dim ob As Workbook, wasOpen As Boolean, ev As Boolean, evSet As Boolean, w As Workbook, fn As String
    Dim nC As Long, cPts() As Variant, cLab() As String, nL As Long, lPts() As Variant, lLab() As String, qPts As Variant, nQ As Long
    Dim nOld As Long, i As Long, r0 As Long, np As Long, s As String, ptC As Long, ptL As Long, labs As String, eTx As String
    Dim cDep() As Variant, lTop() As Variant, lBot() As Variant, warn As String, bandTx As String
    On Error GoTo Bad
    Set wb = ThisWorkbook
    calc = Application.Calculation
    On Error Resume Next
    Set nm = wb.Names(NAME_ANCHOR)
    Set rg = nm.RefersToRange
    On Error GoTo Bad
    If rg Is Nothing Then Err.Raise vbObjectError + 80, , U("PY sayfas\u0131 yok (ad ") & NAME_ANCHOR & U("). \u00D6nce 'PY bantlar\u0131n\u0131 g\u00FCncelle'.")
    If rg.Row <> R_HDR Then Err.Raise vbObjectError + 80, , NAME_ANCHOR & " = " & nm.RefersTo & U(": bant ba\u015Fl\u0131k sat\u0131r\u0131 ") & R_HDR & U(". sat\u0131r olmal\u0131.")
    Set ws = rg.Worksheet
    ' the band
    If g <= 0 Then
        If Not askUser Then Err.Raise vbObjectError + 80, , U("No verilmedi.")
        g = ActiveBandNo(ws)
        If g <= 0 Then g = PickBand(ws)
        If g <= 0 Then Err.Raise vbObjectError + 80, , U("Bant se\u00E7ilmedi; e\u011Friler yaz\u0131lmad\u0131.")
    End If
    c = BandCol(ws, g)
    If c = 0 Then Err.Raise vbObjectError + 80, , ws.Name & U(" sayfas\u0131nda No ") & g & U(" band\u0131 yok (") & R_HDR & U(". sat\u0131r). \u00D6nce 'PY bantlar\u0131n\u0131 g\u00FCncelle'.")
    bandTx = "No " & g
    If Len(CStr(ws.Cells(R_HDR, c + 1).Value)) > 0 Then bandTx = CStr(ws.Cells(R_HDR, c + 1).Value)
    ' the file
    p = srcPath
    If Len(p) = 0 Then
        If Not askUser Then Err.Raise vbObjectError + 80, , U("Dosya verilmedi.")
        On Error Resume Next
        If Len(wb.Path) > 0 Then ChDrive wb.Path: ChDir wb.Path
        On Error GoTo Bad
        Application.ScreenUpdating = True
        v = AppFile(bandTx & U(": p-y / t-z / Q-z dosyas\u0131n\u0131 se\u00E7in"), "*.xlsx;*.xlsm", wb.Path, "")
        If v = "?" Then v = Application.GetOpenFilename(U("Excel (*.xlsx;*.xlsm),*.xlsx;*.xlsm"), , bandTx & U(": p-y / t-z / Q-z dosyas\u0131n\u0131 se\u00E7in"))
        If VarType(v) = vbString Then If v = "" Then v = False
        If VarType(v) = vbBoolean Then Err.Raise vbObjectError + 80, , U("Dosya se\u00E7ilmedi; e\u011Friler yaz\u0131lmad\u0131.")
        p = CStr(v)
    End If
    If Not CreateObject("Scripting.FileSystemObject").FileExists(p) Then Err.Raise vbObjectError + 80, , U("Dosya yok: ") & p
    fn = Mid$(p, InStrRev(p, Application.PathSeparator) + 1)
    Application.ScreenUpdating = False
    For Each w In Application.Workbooks
        If StrComp(w.FullName, p, vbTextCompare) = 0 Then Set ob = w: wasOpen = True: Exit For
    Next w
    If ob Is Nothing Then
        For Each w In Application.Workbooks
            If StrComp(w.Name, fn, vbTextCompare) = 0 Then Err.Raise vbObjectError + 80, , U("Ayn\u0131 adl\u0131 bir dosya ba\u015Fka klas\u00F6rden a\u00E7\u0131k: ") & w.FullName
        Next w
        ev = Application.EnableEvents: evSet = True
        Application.EnableEvents = False
        Set ob = Workbooks.Open(Filename:=p, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
        Application.EnableEvents = ev: evSet = False
        On Error Resume Next
        ob.Windows(1).Visible = False
        On Error GoTo Bad
    End If
    PyReadSource ob, nC, cPts, cLab, cDep, nL, lPts, lLab, lTop, lBot, qPts
    nQ = UBound(qPts, 1)
    If Not wasOpen Then ob.Close SaveChanges:=False
    Set ob = Nothing
    wb.Activate
    ' points, depths and tops / bottoms already in the band: asked once (window), overwrite (scripted)
    nOld = BandData(ws, c, True) + PyDepthCnt(ws, c)
    If nOld > 0 Then
        If Not askUser Then
            If Not overwrite Then Err.Raise vbObjectError + 80, , bandTx & U(": bantta ") & nOld & U(" nokta / derinlik / \u00FCst / alt h\u00FCcresi dolu; hi\u00E7bir \u015Fey yaz\u0131lmad\u0131 (overwrite = True ile de\u011Fi\u015Ftirilir).")
        Else
            Application.ScreenUpdating = True
            If Ask(bandTx & U(": bantta ") & nOld & U(" nokta / derinlik / \u00FCst / alt h\u00FCcresi dolu.") & vbLf & vbLf & _
                U("Evet: band\u0131n b\u00FCt\u00FCn p-y, t-z ve Q-z noktalar\u0131, e\u011Fri derinlikleri ve tabaka \u00FCst / alt\u0131 silinir ve ") & fn & U(" dosyas\u0131ndakiler yaz\u0131l\u0131r (y, z ve Pm h\u00FCcrelerine dokunulmaz).") & vbLf & _
                U("Hay\u0131r: hi\u00E7bir \u015Fey yaz\u0131lmaz.")) <> vbYes Then Err.Raise vbObjectError + 80, , U("Hi\u00E7bir \u015Fey yaz\u0131lmad\u0131 (bantta noktalar / derinlikler var).")
            Application.ScreenUpdating = False
        End If
        PyClearPoints ws, c
        PyClearDepths ws, c
    End If
    For i = 1 To nC
        r0 = B0 + 1 + (i - 1) * CR
        np = UBound(cPts(i), 1)
        ws.Cells(r0 + 3, c + 1).Resize(np, 2).Value = cPts(i)
        ptC = ptC + np
        If IsEmpty(cDep(i)) Then
            labs = labs & ", " & i & "=?"
            warn = warn & U("  p-y e\u011Fri ") & i & U(": kaynakta derinlik say\u0131 de\u011Fil (") & IIf(Len(cLab(i)) > 0, "'" & cLab(i) & "'", U("bo\u015F")) & U("); h\u00FCcre bo\u015F b\u0131rak\u0131ld\u0131.") & vbLf
        Else
            ws.Cells(r0 + 1, c + 1).Value = cDep(i)
            labs = labs & ", " & i & "=" & PyLabel(cDep(i))
            If i > 1 Then
                If Not IsEmpty(cDep(i - 1)) Then
                    If cDep(i) <= cDep(i - 1) Then warn = warn & U("  p-y e\u011Fri ") & i & U(": derinlik bir \u00F6ncekinden b\u00FCy\u00FCk de\u011Fil (model durur).") & vbLf
                End If
            End If
            If cDep(i) <= 0 Then warn = warn & U("  p-y e\u011Fri ") & i & U(": derinlik 0'dan b\u00FCy\u00FCk de\u011Fil (model durur).") & vbLf
        End If
    Next i
    For i = 1 To nL
        r0 = C0 + 1 + (i - 1) * LR
        np = UBound(lPts(i), 1)
        ws.Cells(r0 + 3, c + 1).Resize(np, 2).Value = lPts(i)
        ptL = ptL + np
        If IsEmpty(lTop(i)) Then
            warn = warn & "  t-z tabaka " & i & U(": '") & lLab(i) & U("' yaz\u0131s\u0131ndan \u00FCst / alt okunamad\u0131; h\u00FCcreler bo\u015F b\u0131rak\u0131ld\u0131.") & vbLf
        Else
            ws.Cells(r0 + 1, c + 1).Value = lTop(i)
            ws.Cells(r0 + 1, c + 2).Value = lBot(i)
            If i > 1 Then
                If Not IsEmpty(lBot(i - 1)) Then
                    If lTop(i) <> lBot(i - 1) Then warn = warn & "  t-z tabaka " & i & U(": \u00FCst ") & PyLabel(lTop(i)) & U(" m, bir \u00F6nceki tabakan\u0131n alt\u0131 ") & PyLabel(lBot(i - 1)) & U(" m (model durur).") & vbLf
                End If
            End If
        End If
    Next i
    ws.Cells(D0 + 4, c + 1).Resize(nQ, 2).Value = qPts
    ws.Calculate
    s = bandTx & U(": banda yaz\u0131ld\u0131 (") & ws.Name & U(", s\u00FCtun ") & ColTx(ws, c) & U("), dosya ") & fn & vbLf
    If nOld > 0 Then s = s & U("Bantta olan ") & nOld & U(" nokta / derinlik / \u00FCst / alt h\u00FCcresi \u00F6nce silindi.") & vbLf
    s = s & "p-y: " & nC & U(" e\u011Fri, ") & ptC & U(" nokta (statik y m / p kN/m). Derinlikler (m, P-Y 2. sat\u0131r): ") & Mid$(labs, 3) & vbLf
    s = s & "t-z: " & nL & U(" tabaka, ") & ptL & U(" nokta (z m / t kN/m), \u00FCst - alt (m):") & vbLf
    For i = 1 To nL
        s = s & "  " & i & ": " & IIf(IsEmpty(lTop(i)), "? - ?", PyLabel(lTop(i)) & " - " & PyLabel(lBot(i))) & "  (" & IIf(Len(lLab(i)) > 0, lLab(i), "?") & ")" & vbLf
    Next i
    s = s & "Q-z: " & nQ & U(" nokta (z mm -> m / Q kN).") & vbLf
    If Len(warn) > 0 Then s = s & U("Kaynak uyar\u0131lar\u0131:") & vbLf & warn
    s = s & PyMissing(ws, c, nC, nL)
    Application.ScreenUpdating = True
    ImportTop = s & "OK"
    Exit Function
Bad:
    eTx = Err.Description
    On Error Resume Next
    If evSet Then Application.EnableEvents = ev
    If Not ob Is Nothing And Not wasOpen Then ob.Close SaveChanges:=False
    Application.Calculation = calc
    Application.ScreenUpdating = True
    ImportTop = "STOPPED: " & eTx
End Function

' window: the No of the band under the active cell when the PY sheet of this workbook is active; 0 = none
Private Function ActiveBandNo(ws As Worksheet) As Long
    Dim c As Long, v As Variant
    On Error Resume Next
    If Not ActiveWorkbook Is ThisWorkbook Then Exit Function
    If Not ActiveSheet Is ws Then Exit Function
    c = ActiveCell.Column
    On Error GoTo 0
    If c < 1 Then Exit Function
    v = ws.Cells(R_HDR, 1 + BW * ((c - 1) \ BW)).Value
    If IsNum(v) Then
        If CDbl(v) = Int(CDbl(v)) And CDbl(v) >= 1 And CDbl(v) <= 100000 Then ActiveBandNo = CLng(v)
    End If
End Function

' window: the band picked from the bands of the PY sheet (TEMEL_GRUP PickBand); 0 = cancelled
Private Function PickBand(ws As Worksheet) As Long
    Dim c As Long, v As Variant, items() As String, nums() As Long, n As Long, r As Variant, title As String, msg As String, lst As String, i As Long
    For c = 1 To LastCol(ws) Step BW
        v = ws.Cells(R_HDR, c).Value
        If IsNum(v) Then
            If CDbl(v) = Int(CDbl(v)) And CDbl(v) >= 1 And CDbl(v) <= 100000 Then
                n = n + 1
                ReDim Preserve items(0 To n - 1): ReDim Preserve nums(1 To n)
                nums(n) = CLng(v)
                If IsError(ws.Cells(R_HDR, c + 1).Value) Then items(n - 1) = "" Else items(n - 1) = CStr(ws.Cells(R_HDR, c + 1).Value)
                If Len(items(n - 1)) = 0 Then items(n - 1) = "No " & nums(n)
                lst = lst & "  " & items(n - 1) & vbLf
            End If
        End If
    Next c
    If n = 0 Then Err.Raise vbObjectError + 80, , ws.Name & U(" sayfas\u0131nda bant yok. \u00D6nce 'PY bantlar\u0131n\u0131 g\u00FCncelle'.")
    title = U("PY e\u011Frileri")
    msg = U("Dosyadaki p-y / t-z / Q-z noktalar\u0131 hangi band\u0131n yaz\u0131ls\u0131n? (Se\u00E7ili h\u00FCcre PY sayfas\u0131nda bir bantta de\u011Fil.)")
    On Error Resume Next
    r = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PANEL.UiChoice", msg, items, title, 1)
    If Err.Number = 0 Then
        On Error GoTo 0
        If IsNumeric(r) Then
            If CLng(r) >= 1 And CLng(r) <= n Then PickBand = nums(CLng(r))
        End If
        Exit Function
    End If
    Err.Clear
    On Error GoTo 0
    r = InputBox(msg & vbLf & lst & "No:", title, CStr(nums(1)))
    If Len(Trim$(CStr(r))) = 0 Or Not IsNumeric(r) Then Exit Function
    For i = 1 To n
        If nums(i) = Val(r) Then PickBand = nums(i): Exit Function
    Next i
End Function

Private Sub PyReadSource(ob As Workbook, ByRef nC As Long, cPts() As Variant, cLab() As String, cDep() As Variant, ByRef nL As Long, lPts() As Variant, lLab() As String, lTop() As Variant, lBot() As Variant, ByRef qPts As Variant)
    Dim sh As Worksheet, sP As Worksheet, sT As Worksheet, sQ As Worksheet, t As String, v As Variant, sc As Long, sr As Long, lst As String, i As Long
    Dim x As Variant, a As Double, b As Double
    For Each sh In ob.Worksheets
        t = UCase$(sh.Name)
        lst = lst & ", '" & sh.Name & "'"
        If InStr(t, "P-Y") > 0 And sP Is Nothing Then Set sP = sh
        If InStr(t, "T-Z") > 0 And sT Is Nothing Then Set sT = sh
        If InStr(t, "Q-Z") > 0 And sQ Is Nothing Then Set sQ = sh
    Next sh
    If sP Is Nothing Or sT Is Nothing Or sQ Is Nothing Then Err.Raise vbObjectError + 81, , ob.Name & U(": adlar\u0131nda P-Y, T-Z ve Q-Z ge\u00E7en \u00FC\u00E7 sayfa olmal\u0131 (A1_Py-Tz-Qz.xlsx d\u00FCzeni). Sayfalar: ") & Mid$(lst, 3)
    v = PySrcArr(sP)
    nC = 0
    Do
        sc = PY_SRC_C1 + PY_SRC_BW * nC
        If PyBlank(PySV(v, PY_SRC_HDR, sc)) And PyBlank(PySV(v, PY_SRC_HDR + 1, sc + PY_SRC_Y)) Then Exit Do
        nC = nC + 1
    Loop
    If nC = 0 Then Err.Raise vbObjectError + 81, , sP.Name & U(": p-y blo\u011Fu yok (") & PY_SRC_HDR & U(". sat\u0131rda blok numaras\u0131 yok).")
    If nC > NCURVE Then Err.Raise vbObjectError + 81, , sP.Name & ": " & nC & U(" p-y e\u011Frisi var; bant en \u00E7ok ") & NCURVE & U(" e\u011Fri al\u0131r. Hi\u00E7bir \u015Fey yaz\u0131lmad\u0131.")
    ReDim cPts(1 To nC): ReDim cLab(1 To nC): ReDim cDep(1 To nC)
    For i = 1 To nC
        sc = PY_SRC_C1 + PY_SRC_BW * (i - 1)
        x = PySV(v, PY_SRC_HDR, sc)
        cLab(i) = PyLabel(x)
        If Not IsError(x) Then
            If VarType(x) = vbDouble Then cDep(i) = CDbl(x)
        End If
        cPts(i) = PySrcPoints(v, sP, PY_SRC_R1, sc + PY_SRC_Y, sc + PY_SRC_Y + 1, 1#, NPT, U("p-y e\u011Fri ") & i)
    Next i
    v = PySrcArr(sT)
    nL = 0
    Do
        sr = TZ_SRC_R1 + TZ_SRC_LR * nL
        If PyBlank(PySV(v, sr, TZ_SRC_CZ)) Then Exit Do
        nL = nL + 1
    Loop
    If nL = 0 Then Err.Raise vbObjectError + 81, , sT.Name & U(": t-z tabakas\u0131 yok (") & TZ_SRC_R1 & U(". sat\u0131rda z yok).")
    If nL > NLAY Then Err.Raise vbObjectError + 81, , sT.Name & ": " & nL & U(" t-z tabakas\u0131 var; bant en \u00E7ok ") & NLAY & U(" tabaka al\u0131r. Hi\u00E7bir \u015Fey yaz\u0131lmad\u0131.")
    ReDim lPts(1 To nL): ReDim lLab(1 To nL): ReDim lTop(1 To nL): ReDim lBot(1 To nL)
    For i = 1 To nL
        sr = TZ_SRC_R1 + TZ_SRC_LR * (i - 1)
        lLab(i) = Trim$(PyLabel(PySV(v, sr - 6, TZ_SRC_CZ)) & " " & PyLabel(PySV(v, sr - TZ_SRC_RNG, TZ_SRC_CZ)))
        If PyRangeTx(PyLabel(PySV(v, sr - TZ_SRC_RNG, TZ_SRC_CZ)), a, b) Then lTop(i) = a: lBot(i) = b
        lPts(i) = PySrcPoints(v, sT, sr, TZ_SRC_CZ, TZ_SRC_CZ + 1, 1#, NTZ, U("t-z tabaka ") & i)
    Next i
    v = PySrcArr(sQ)
    qPts = PySrcPoints(v, sQ, QZ_SRC_R1, QZ_SRC_CZ, QZ_SRC_CZ + 1, 0.001, NQZ, "Q-z")
End Sub

Private Function PySrcPoints(v As Variant, sh As Worksheet, ByVal r1 As Long, ByVal cz As Long, ByVal cv As Long, ByVal zScale As Double, ByVal maxN As Long, ByVal what As String) As Variant
    Dim n As Long, r As Long, z As Variant, q As Variant, a() As Variant, prev As Double, zz As Double, where As String
    Do While Not PyBlank(PySV(v, r1 + n, cz))
        n = n + 1
    Loop
    where = sh.Name & "!" & sh.Range(sh.Cells(r1, cz), sh.Cells(r1 + IIf(n > 0, n - 1, 0), cv)).Address(False, False)
    If n > maxN Then Err.Raise vbObjectError + 82, , what & ": " & n & U(" nokta (") & where & U("); bant en \u00E7ok ") & maxN & U(" nokta al\u0131r. Hi\u00E7bir \u015Fey yaz\u0131lmad\u0131.")
    If n < 2 Then Err.Raise vbObjectError + 82, , what & ": " & n & U(" nokta (") & where & U("); en az 2 nokta gerekir. Hi\u00E7bir \u015Fey yaz\u0131lmad\u0131.")
    ReDim a(1 To n, 1 To 2)
    For r = r1 To r1 + n - 1
        z = PySV(v, r, cz): q = PySV(v, r, cv)
        If VarType(z) <> vbDouble Or VarType(q) <> vbDouble Then Err.Raise vbObjectError + 82, , what & ": " & sh.Name & "!" & sh.Cells(r, cz).Address(False, False) & " / " & sh.Cells(r, cv).Address(False, False) & U(" say\u0131 de\u011Fil. Hi\u00E7bir \u015Fey yaz\u0131lmad\u0131.")
        zz = CDbl(z) * zScale
        If r > r1 And zz <= prev Then Err.Raise vbObjectError + 82, , what & ": " & sh.Name & "!" & sh.Cells(r, cz).Address(False, False) & U(" bir \u00F6ncekinden b\u00FCy\u00FCk de\u011Fil (y / z artmal\u0131). Hi\u00E7bir \u015Fey yaz\u0131lmad\u0131.")
        prev = zz
        a(r - r1 + 1, 1) = zz
        a(r - r1 + 1, 2) = CDbl(q)
    Next r
    PySrcPoints = a
End Function

Private Function PySrcArr(sh As Worksheet) As Variant
    Dim lr As Long, lc As Long, a As Variant
    With sh.UsedRange
        lr = .Row + .Rows.Count - 1
        lc = .Column + .Columns.Count - 1
    End With
    If lr = 1 And lc = 1 Then
        ReDim a(1 To 1, 1 To 1)
        a(1, 1) = sh.Cells(1, 1).Value2
        PySrcArr = a
    Else
        PySrcArr = sh.Range(sh.Cells(1, 1), sh.Cells(lr, lc)).Value2
    End If
End Function

Private Function PySV(v As Variant, ByVal r As Long, ByVal c As Long) As Variant
    If r < 1 Or c < 1 Then Exit Function
    If r > UBound(v, 1) Or c > UBound(v, 2) Then Exit Function
    PySV = v(r, c)
End Function

Private Function PyBlank(ByVal x As Variant) As Boolean
    If IsEmpty(x) Then
        PyBlank = True
    ElseIf VarType(x) = vbString Then
        PyBlank = (Len(Trim$(x)) = 0)
    End If
End Function

Private Function PyLabel(ByVal x As Variant) As String
    If IsError(x) Or IsEmpty(x) Then Exit Function
    If VarType(x) = vbDouble Then PyLabel = Trim$(Str$(x)) Else PyLabel = Trim$(CStr(x))
End Function

Private Function PyRangeTx(ByVal t As String, ByRef a As Double, ByRef b As Double) As Boolean
    Dim re As Object, m As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "(\d+(?:[.,]\d+)?)\s*[-" & ChrW(8211) & "]\s*(\d+(?:[.,]\d+)?)"
    If Not re.Test(t) Then Exit Function
    Set m = re.Execute(t)(0)
    a = Val(Replace(m.SubMatches(0), ",", "."))
    b = Val(Replace(m.SubMatches(1), ",", "."))
    PyRangeTx = (b > a)
End Function

' ---------------------------------------------------------------- band cells (TEMEL_GRUP / KA_PY)
' typed cells of the band at column c that hold something: the points of blocks B / C / D, and unless pointsOnly also
' depth / y / z / top / bottom, Pm X / Pm Y typed over their formula and the Pm Ort. cells (D / sX / sY are pulled: not counted)
Private Function BandData(ws As Worksheet, ByVal c As Long, ByVal pointsOnly As Boolean) As Long
    Dim f As Variant, i As Long, j As Long, r0 As Long, n As Long, r As Variant, x As String
    f = ws.Range(ws.Cells(1, c), ws.Cells(LAST, c + 9)).Formula
    If Not pointsOnly Then
        For Each r In Array(A0 + 5, A0 + 7)
            For j = 1 To 4
                x = CStr(f(CLng(r), j + 1))
                If Len(x) > 0 And Left$(x, 1) <> "=" Then n = n + 1
            Next j
            If Len(f(CLng(r), PM_AVG + 1)) > 0 Then n = n + 1
        Next r
    End If
    For i = 1 To NCURVE
        r0 = B0 + 1 + (i - 1) * CR
        If Not pointsOnly Then n = n + PyCnt(f, r0 + 1, r0 + 1, 1, 3)
        n = n + PyCnt(f, r0 + 3, r0 + 2 + NPT, 1, 2)
    Next i
    For i = 1 To NLAY
        r0 = C0 + 1 + (i - 1) * LR
        If Not pointsOnly Then n = n + PyCnt(f, r0 + 1, r0 + 1, 1, 4)
        n = n + PyCnt(f, r0 + 3, r0 + 2 + NTZ, 1, 2)
    Next i
    r0 = D0 + 1
    If Not pointsOnly Then n = n + PyCnt(f, r0 + 1, r0 + 1, 1, 2)
    n = n + PyCnt(f, r0 + 3, r0 + 2 + NQZ, 1, 2)
    BandData = n
End Function

Private Function PyCnt(f As Variant, ByVal r1 As Long, ByVal r2 As Long, ByVal o1 As Long, ByVal o2 As Long) As Long
    Dim r As Long, o As Long
    For r = r1 To r2
        For o = o1 To o2
            If Len(f(r, o + 1)) > 0 Then PyCnt = PyCnt + 1
        Next o
    Next r
End Function

Private Function PyDepthCnt(ws As Worksheet, ByVal c As Long) As Long
    Dim f As Variant, i As Long, r0 As Long
    f = ws.Range(ws.Cells(1, c), ws.Cells(LAST, c + 9)).Formula
    For i = 1 To NCURVE
        r0 = B0 + 1 + (i - 1) * CR
        PyDepthCnt = PyDepthCnt + PyCnt(f, r0 + 1, r0 + 1, 1, 1)
    Next i
    For i = 1 To NLAY
        r0 = C0 + 1 + (i - 1) * LR
        PyDepthCnt = PyDepthCnt + PyCnt(f, r0 + 1, r0 + 1, 1, 2)
    Next i
End Function

Private Sub PyClearPoints(ws As Worksheet, ByVal c As Long)
    Dim i As Long, r0 As Long
    For i = 1 To NCURVE
        r0 = B0 + 1 + (i - 1) * CR
        ws.Range(ws.Cells(r0 + 3, c + 1), ws.Cells(r0 + 2 + NPT, c + 2)).ClearContents
    Next i
    For i = 1 To NLAY
        r0 = C0 + 1 + (i - 1) * LR
        ws.Range(ws.Cells(r0 + 3, c + 1), ws.Cells(r0 + 2 + NTZ, c + 2)).ClearContents
    Next i
    r0 = D0 + 1
    ws.Range(ws.Cells(r0 + 3, c + 1), ws.Cells(r0 + 2 + NQZ, c + 2)).ClearContents
End Sub

Private Sub PyClearDepths(ws As Worksheet, ByVal c As Long)
    Dim i As Long, r0 As Long
    For i = 1 To NCURVE
        r0 = B0 + 1 + (i - 1) * CR
        ws.Cells(r0 + 1, c + 1).ClearContents
    Next i
    For i = 1 To NLAY
        r0 = C0 + 1 + (i - 1) * LR
        ws.Range(ws.Cells(r0 + 1, c + 1), ws.Cells(r0 + 1, c + 2)).ClearContents
    Next i
End Sub

Private Function PyMissing(ws As Worksheet, ByVal c As Long, ByVal nC As Long, ByVal nL As Long) As String
    Dim f As Variant, i As Long, j As Long, r0 As Long, miss(1 To 4) As Collection, st As Collection, s As String, w As String, nm As Variant
    f = ws.Range(ws.Cells(1, c), ws.Cells(LAST, c + 9)).Formula
    nm = Array(U("Derinlik (m)"), "y_ST (m)", "y_EQ (m)")
    For j = 1 To 3
        Set miss(j) = New Collection
    Next j
    Set st = New Collection
    For i = 1 To NCURVE
        r0 = B0 + 1 + (i - 1) * CR
        If i <= nC Then
            For j = 1 To 3
                If Len(f(r0 + 1, j + 1)) = 0 Then miss(j).Add i
            Next j
        ElseIf PyCnt(f, r0 + 1, r0 + 1, 1, 3) > 0 Then
            st.Add i
        End If
    Next i
    For j = 1 To 3
        If miss(j).Count > 0 Then s = s & "  p-y " & nm(j - 1) & U(": e\u011Fri ") & RunsTx(miss(j)) & vbLf
    Next j
    If st.Count > 0 Then w = w & U("  p-y e\u011Fri ") & RunsTx(st) & U(": noktas\u0131 yok ama derinlik / y yaz\u0131l\u0131 (silin veya nokta ekleyin).") & vbLf
    nm = Array(U("\u00DCst (m)"), "Alt (m)", "z_ST (m)", "z_EQ (m)")
    For j = 1 To 4
        Set miss(j) = New Collection
    Next j
    Set st = New Collection
    For i = 1 To NLAY
        r0 = C0 + 1 + (i - 1) * LR
        If i <= nL Then
            For j = 1 To 4
                If Len(f(r0 + 1, j + 1)) = 0 Then miss(j).Add i
            Next j
        ElseIf PyCnt(f, r0 + 1, r0 + 1, 1, 4) > 0 Then
            st.Add i
        End If
    Next i
    For j = 1 To 4
        If miss(j).Count > 0 Then s = s & "  t-z " & nm(j - 1) & ": tabaka " & RunsTx(miss(j)) & vbLf
    Next j
    If st.Count > 0 Then w = w & "  t-z tabaka " & RunsTx(st) & U(": noktas\u0131 yok ama \u00FCst / alt / z yaz\u0131l\u0131 (silin veya nokta ekleyin).") & vbLf
    nm = Array("z_ST (m)", "z_EQ (m)")
    For j = 1 To 2
        If Len(f(D0 + 2, j + 1)) = 0 Then s = s & "  Q-z " & nm(j - 1) & vbLf
    Next j
    If Len(s) > 0 Then
        PyMissing = U("Sizin yazaca\u011F\u0131n\u0131z bo\u015F h\u00FCcreler:") & vbLf & s
    Else
        PyMissing = U("Derinlik, \u00FCst / alt, y ve z h\u00FCcrelerinin hepsi dolu.") & vbLf
    End If
    If Len(w) > 0 Then PyMissing = PyMissing & U("Uyar\u0131:") & vbLf & w
End Function

Private Function RunsTx(cl As Collection) As String
    Dim x As Variant, a As Long, b As Long, s As String
    For Each x In cl
        If a = 0 Then
            a = CLng(x): b = a
        ElseIf CLng(x) = b + 1 Then
            b = CLng(x)
        Else
            s = s & ", " & a & IIf(b > a, "-" & b, "")
            a = CLng(x): b = a
        End If
    Next x
    If a > 0 Then s = s & ", " & a & IIf(b > a, "-" & b, "")
    RunsTx = Mid$(s, 3)
End Function

' a removed row's band: contents and formats of its 11 columns from the header row down cleared (title row 1 stays),
' font back to the sheet's (TEMEL_GRUP PyClearBand / PyFont)
Private Sub ClearBand(ws As Worksheet, ByVal c As Long)
    Dim rg As Range
    Set rg = ws.Range(ws.Cells(R_HDR, c), ws.Cells(LAST, c + BW - 1))
    rg.Clear
    With ws.Cells(R_HDR + 1, ws.Columns.Count)
        rg.Font.Name = .Font.Name
        rg.Font.Size = .Font.Size
    End With
    rg.VerticalAlignment = -4108
End Sub

Private Function IsNum(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbLong, vbInteger, vbCurrency, vbSingle: IsNum = True
    End Select
End Function

Private Function NumTx(ByVal v As Variant) As String
    If CDbl(v) = Int(CDbl(v)) And Abs(CDbl(v)) < 1000000000# Then NumTx = CStr(CLng(v)) Else NumTx = Trim$(Str$(CDbl(v)))
End Function

Private Function ColTx(ws As Worksheet, ByVal c As Long) As String
    ColTx = Split(ws.Cells(1, c).Address(True, False), "$")(0)
End Function

' window question (PANEL.UiMsg, else MsgBox); only called when askUser
Private Function Ask(ByVal msg As String) As Long
    Dim r As Variant
    On Error Resume Next
    r = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PANEL.UiMsg", msg, vbYesNo + vbExclamation + vbDefaultButton2, MSG_TITLE)
    If Err.Number <> 0 Then
        Err.Clear
        r = MsgBox(msg, vbYesNo + vbExclamation + vbDefaultButton2, MSG_TITLE)
    End If
    Ask = CLng(r)
End Function

' ---------------------------------------------------------------- one band (PY_SAYFA WriteBand, EK-2 header and block A)
Private Sub WriteBand(ByVal ws As Worksheet, ByVal c As Long, ByVal g As Long)
    Dim gC As String, sx As String, sy As String, k As Long, r As Long, n As Long, yR As String, pR As String
    Dim t As Variant, bg1 As Variant
    With ws.Cells(R_HDR, c)
        .Value = g
        .Font.Bold = True
        .HorizontalAlignment = -4108
        .Interior.Color = RGB(217, 225, 242)
    End With
    gC = A(ws, R_HDR, c)
    ws.Cells(R_HDR, c + 1).Formula = "=IFERROR(""" & U("Grup ") & """&" & gC & "&"": ""&INDEX(" & N_TABLE & ",MATCH(" & gC & ",KIN_GRUP_NO,0),2)&"" (""&INDEX(" & N_TABLE & ",MATCH(" & gC & ",KIN_GRUP_NO,0),4)&"" ""&INDEX(" & N_TABLE & ",MATCH(" & gC & ",KIN_GRUP_NO,0),5)&"")"","""")"
    ws.Cells(R_HDR, c + 1).Font.Bold = True
    ws.Range(ws.Cells(R_HDR, c), ws.Cells(R_HDR, c + 9)).Interior.Color = RGB(217, 225, 242)
    ws.Columns(c).ColumnWidth = 9
    For k = 1 To 9
        ws.Columns(c + k).ColumnWidth = 11
    Next k
    ws.Columns(c + 10).ColumnWidth = 2

    ' block A: group factors (TKDY 7.2.3.4 Eq. 7.1); D / sX / sY = values from the source workbook (geometry pull)
    ws.Cells(A0, c).Value = U("Grup etkisi (TKDY 7.2.3.4, Denk. 7.1): \u03B2G = 0.2[(1-\u03B2G1) s - (1-6\u03B2G1)], s >= 6 i\u00E7in 1. \u00D6n s\u0131ra = en b\u00FCy\u00FCk X / Y (tek y\u00FCk y\u00F6n\u00FC). D / sX / sY kayna\u011F\u0131ndan \u00E7ekilir ('Geometriyi kaynaktan \u00E7ek'); buraya yaz\u0131lmaz.")
    ws.Cells(A0, c).Font.Bold = True
    Lab ws, A0 + 1, c, "D (m)"
    Lab ws, A0 + 1, c + 2, "sX (m)"
    Lab ws, A0 + 1, c + 4, "sY (m)"
    Lab ws, A0 + 1, c + 6, "s/D X"
    ws.Cells(A0 + 1, c + 7).Formula = "=IFERROR(" & A(ws, A0 + 1, c + 3) & "/" & A(ws, A0 + 1, c + 1) & ","""")"
    Lab ws, A0 + 1, c + 8, "s/D Y"
    ws.Cells(A0 + 1, c + 9).Formula = "=IFERROR(" & A(ws, A0 + 1, c + 5) & "/" & A(ws, A0 + 1, c + 1) & ","""")"
    For k = 1 To 5 Step 2
        ws.Cells(A0 + 1, c + k).Interior.Color = RGB(242, 242, 242)
    Next k
    t = Array("S\u0131ra 1 (\u00F6n)", "S\u0131ra 2", "S\u0131ra 3", "S\u0131ra 4+")
    bg1 = Array(0.7, 0.45, 0.3, 0.2)
    Lab ws, A0 + 2, c, ""
    Lab ws, A0 + 3, c, "\u03B2G1"
    Lab ws, A0 + 4, c, "\u03B2G X"
    Lab ws, A0 + 5, c, "Pm X"
    Lab ws, A0 + 6, c, "\u03B2G Y"
    Lab ws, A0 + 7, c, "Pm Y"
    sx = A(ws, A0 + 1, c + 7): sy = A(ws, A0 + 1, c + 9)
    For k = 0 To 3
        Lab ws, A0 + 2, c + 1 + k, CStr(t(k))
        ws.Cells(A0 + 3, c + 1 + k).Value = bg1(k)
        ws.Cells(A0 + 4, c + 1 + k).Formula = "=IF(N(" & sx & ")<=0,"""",IF(" & sx & ">=6,1,0.2*((1-" & A(ws, A0 + 3, c + 1 + k) & ")*" & sx & "-(1-6*" & A(ws, A0 + 3, c + 1 + k) & "))))"
        ws.Cells(A0 + 5, c + 1 + k).Formula = "=" & A(ws, A0 + 4, c + 1 + k)
        ws.Cells(A0 + 6, c + 1 + k).Formula = "=IF(N(" & sy & ")<=0,"""",IF(" & sy & ">=6,1,0.2*((1-" & A(ws, A0 + 3, c + 1 + k) & ")*" & sy & "-(1-6*" & A(ws, A0 + 3, c + 1 + k) & "))))"
        ws.Cells(A0 + 7, c + 1 + k).Formula = "=" & A(ws, A0 + 6, c + 1 + k)
    Next k
    ws.Cells(A0 + 8, c).Value = U("Pm X / Pm Y: form\u00FCl = \u03B2G; farkl\u0131 bir de\u011Fer yaz\u0131labilir. Yanal p-y yaylar\u0131na uygulan\u0131r (t-z / Q-z'ye de\u011Fil). Ort.: pencerede Pm = Ortalama se\u00E7ilirse t\u00FCm kaz\u0131klara bu X / Y de\u011Ferleri uygulan\u0131r (bo\u015Fsa model durur).")
    ws.Range(ws.Cells(A0 + 1, c + 1), ws.Cells(A0 + 1, c + 9)).NumberFormat = "0.000"
    ws.Range(ws.Cells(A0 + 3, c + 1), ws.Cells(A0 + 7, c + 4)).NumberFormat = "0.000"
    Typed ws.Range(ws.Cells(A0 + 5, c + 1), ws.Cells(A0 + 5, c + 4))
    Typed ws.Range(ws.Cells(A0 + 7, c + 1), ws.Cells(A0 + 7, c + 4))
    Box ws.Range(ws.Cells(A0 + 1, c), ws.Cells(A0 + 1, c + 9))
    Box ws.Range(ws.Cells(A0 + 2, c), ws.Cells(A0 + 7, c + 4))
    Lab ws, A0 + 2, c + PM_AVG, "Ort."
    Box ws.Cells(A0 + 2, c + PM_AVG)
    For r = A0 + 5 To A0 + 7 Step 2
        ws.Cells(r, c + PM_AVG).NumberFormat = "0.000"
        Typed ws.Cells(r, c + PM_AVG)
        Box ws.Cells(r, c + PM_AVG)
    Next r

    ' block B: p-y curves (static)
    ws.Cells(B0, c).Value = U("p-y e\u011Frileri (statik). Derinlik temel alt\u0131ndan (kaz\u0131k ba\u015F\u0131); y m, p kN/m; k = p(y) / y kN/m\u00B2 (kaz\u0131k boyu ba\u015F\u0131na).")
    ws.Cells(B0, c).Font.Bold = True
    For n = 1 To NCURVE
        r = B0 + 1 + (n - 1) * CR
        t = Array("E\u011Fri", "Derinlik (m)", "y_ST (m)", "y_EQ (m)", "p(y_ST) (kN/m)", "p(y_EQ) (kN/m)", "k_ST (kN/m\u00B2)", "k_EQ (kN/m\u00B2)", "Not")
        For k = 0 To 8
            Lab ws, r, c + k, CStr(t(k))
        Next k
        ws.Cells(r + 1, c).Value = n
        yR = Rg(ws, r + 3, c + 1, r + 2 + NPT): pR = Rg(ws, r + 3, c + 2, r + 2 + NPT)
        ws.Cells(r + 1, c + 4).Formula = InterpF(A(ws, r + 1, c + 2), yR, pR)
        ws.Cells(r + 1, c + 5).Formula = InterpF(A(ws, r + 1, c + 3), yR, pR)
        ws.Cells(r + 1, c + 6).Formula = SecF(A(ws, r + 1, c + 4), A(ws, r + 1, c + 2))
        ws.Cells(r + 1, c + 7).Formula = SecF(A(ws, r + 1, c + 5), A(ws, r + 1, c + 3))
        ws.Cells(r + 1, c + 8).Formula = FlagF(A(ws, r + 1, c + 2), A(ws, r + 1, c + 3), yR, A(ws, r + 1, c + 1), "y")
        Lab ws, r + 2, c + 1, "y (m)"
        Lab ws, r + 2, c + 2, "p (kN/m)"
        ws.Range(ws.Cells(r + 1, c + 1), ws.Cells(r + 1, c + 1)).NumberFormat = "0.00"
        ws.Range(ws.Cells(r + 1, c + 2), ws.Cells(r + 1, c + 3)).NumberFormat = "0.00000"
        ws.Range(ws.Cells(r + 1, c + 4), ws.Cells(r + 1, c + 5)).NumberFormat = "0.00"
        ws.Range(ws.Cells(r + 1, c + 6), ws.Cells(r + 1, c + 7)).NumberFormat = "#,##0"
        ws.Range(ws.Cells(r + 3, c + 1), ws.Cells(r + 2 + NPT, c + 1)).NumberFormat = "0.00000"
        ws.Range(ws.Cells(r + 3, c + 2), ws.Cells(r + 2 + NPT, c + 2)).NumberFormat = "0.000"
        Typed ws.Range(ws.Cells(r + 1, c + 1), ws.Cells(r + 1, c + 3))
        Typed ws.Range(ws.Cells(r + 3, c + 1), ws.Cells(r + 2 + NPT, c + 2))
        Box ws.Range(ws.Cells(r, c), ws.Cells(r + 1, c + 8))
        Box ws.Range(ws.Cells(r + 2, c + 1), ws.Cells(r + 2 + NPT, c + 2))
    Next n

    ' block C: t-z layers
    ws.Cells(C0, c).Value = U("t-z tabakalar\u0131. \u00DCst / Alt temel alt\u0131ndan (m); z m, t kN/m (kaz\u0131k boyu ba\u015F\u0131na); kz = t(z) / z kN/m\u00B2.")
    ws.Cells(C0, c).Font.Bold = True
    For n = 1 To NLAY
        r = C0 + 1 + (n - 1) * LR
        t = Array("Tabaka", "\u00DCst (m)", "Alt (m)", "z_ST (m)", "z_EQ (m)", "t(z_ST) (kN/m)", "t(z_EQ) (kN/m)", "kz_ST (kN/m\u00B2)", "kz_EQ (kN/m\u00B2)", "Not")
        For k = 0 To 9
            Lab ws, r, c + k, CStr(t(k))
        Next k
        ws.Cells(r + 1, c).Value = n
        yR = Rg(ws, r + 3, c + 1, r + 2 + NTZ): pR = Rg(ws, r + 3, c + 2, r + 2 + NTZ)
        ws.Cells(r + 1, c + 5).Formula = InterpF(A(ws, r + 1, c + 3), yR, pR)
        ws.Cells(r + 1, c + 6).Formula = InterpF(A(ws, r + 1, c + 4), yR, pR)
        ws.Cells(r + 1, c + 7).Formula = SecF(A(ws, r + 1, c + 5), A(ws, r + 1, c + 3))
        ws.Cells(r + 1, c + 8).Formula = SecF(A(ws, r + 1, c + 6), A(ws, r + 1, c + 4))
        ws.Cells(r + 1, c + 9).Formula = FlagF(A(ws, r + 1, c + 3), A(ws, r + 1, c + 4), yR, A(ws, r + 1, c + 2), "z")
        Lab ws, r + 2, c + 1, "z (m)"
        Lab ws, r + 2, c + 2, "t (kN/m)"
        ws.Range(ws.Cells(r + 1, c + 1), ws.Cells(r + 1, c + 2)).NumberFormat = "0.00"
        ws.Range(ws.Cells(r + 1, c + 3), ws.Cells(r + 1, c + 4)).NumberFormat = "0.00000"
        ws.Range(ws.Cells(r + 1, c + 5), ws.Cells(r + 1, c + 6)).NumberFormat = "0.00"
        ws.Range(ws.Cells(r + 1, c + 7), ws.Cells(r + 1, c + 8)).NumberFormat = "#,##0"
        ws.Range(ws.Cells(r + 3, c + 1), ws.Cells(r + 2 + NTZ, c + 1)).NumberFormat = "0.00000"
        ws.Range(ws.Cells(r + 3, c + 2), ws.Cells(r + 2 + NTZ, c + 2)).NumberFormat = "0.000"
        Typed ws.Range(ws.Cells(r + 1, c + 1), ws.Cells(r + 1, c + 4))
        Typed ws.Range(ws.Cells(r + 3, c + 1), ws.Cells(r + 2 + NTZ, c + 2))
        Box ws.Range(ws.Cells(r, c), ws.Cells(r + 1, c + 9))
        Box ws.Range(ws.Cells(r + 2, c + 1), ws.Cells(r + 2 + NTZ, c + 2))
    Next n

    ' block D: Q-z at the tip
    ws.Cells(D0, c).Value = U("Q-z (kaz\u0131k ucu). z m, Q kN; K = Q(z) / z kN/m.")
    ws.Cells(D0, c).Font.Bold = True
    r = D0 + 1
    t = Array("", "z_ST (m)", "z_EQ (m)", "Q(z_ST) (kN)", "Q(z_EQ) (kN)", "K_ST (kN/m)", "K_EQ (kN/m)", "Not")
    For k = 0 To 7
        Lab ws, r, c + k, CStr(t(k))
    Next k
    ws.Cells(r + 1, c).Value = U("U\u00E7")
    yR = Rg(ws, r + 3, c + 1, r + 2 + NQZ): pR = Rg(ws, r + 3, c + 2, r + 2 + NQZ)
    ws.Cells(r + 1, c + 3).Formula = InterpF(A(ws, r + 1, c + 1), yR, pR)
    ws.Cells(r + 1, c + 4).Formula = InterpF(A(ws, r + 1, c + 2), yR, pR)
    ws.Cells(r + 1, c + 5).Formula = SecF(A(ws, r + 1, c + 3), A(ws, r + 1, c + 1))
    ws.Cells(r + 1, c + 6).Formula = SecF(A(ws, r + 1, c + 4), A(ws, r + 1, c + 2))
    ws.Cells(r + 1, c + 7).Formula = FlagF(A(ws, r + 1, c + 1), A(ws, r + 1, c + 2), yR, A(ws, r + 1, c + 1), "z")
    Lab ws, r + 2, c + 1, "z (m)"
    Lab ws, r + 2, c + 2, "Q (kN)"
    ws.Range(ws.Cells(r + 1, c + 1), ws.Cells(r + 1, c + 2)).NumberFormat = "0.00000"
    ws.Range(ws.Cells(r + 1, c + 3), ws.Cells(r + 1, c + 4)).NumberFormat = "0.0"
    ws.Range(ws.Cells(r + 1, c + 5), ws.Cells(r + 1, c + 6)).NumberFormat = "#,##0"
    ws.Range(ws.Cells(r + 3, c + 1), ws.Cells(r + 2 + NQZ, c + 1)).NumberFormat = "0.00000"
    ws.Range(ws.Cells(r + 3, c + 2), ws.Cells(r + 2 + NQZ, c + 2)).NumberFormat = "0.0"
    Typed ws.Range(ws.Cells(r + 1, c + 1), ws.Cells(r + 1, c + 2))
    Typed ws.Range(ws.Cells(r + 3, c + 1), ws.Cells(r + 2 + NQZ, c + 2))
    Box ws.Range(ws.Cells(r, c), ws.Cells(r + 1, c + 7))
    Box ws.Range(ws.Cells(r + 2, c + 1), ws.Cells(r + 2 + NQZ, c + 2))
End Sub

' ---------------------------------------------------------------- helpers (PY_SAYFA)
Private Function InterpF(ByVal q As String, ByVal yR As String, ByVal pR As String) As String
    Dim n As String, yc As String, m As String
    n = "COUNT(" & yR & ")"
    yc = Split(yR, ":")(0) & ":INDEX(" & yR & "," & n & ")"
    m = "MATCH(" & q & "," & yc & ",1)"
    InterpF = "=IF(OR(N(" & q & ")<=0," & n & "<2),"""",IF(" & q & ">=INDEX(" & yR & "," & n & "),INDEX(" & pR & "," & n & ")," & _
        "IF(" & q & "<INDEX(" & yR & ",1),"""",INDEX(" & pR & "," & m & ")+(INDEX(" & pR & "," & m & "+1)-INDEX(" & pR & "," & m & "))*(" & _
        q & "-INDEX(" & yR & "," & m & "))/(INDEX(" & yR & "," & m & "+1)-INDEX(" & yR & "," & m & ")))))"
End Function

Private Function FlagF(ByVal q1 As String, ByVal q2 As String, ByVal yR As String, ByVal lead As String, ByVal word As String) As String
    Dim n As String
    n = "COUNT(" & yR & ")"
    FlagF = "=IF(" & n & "<2,IF(N(" & lead & ")>0,""" & U("nokta yok") & ""","""")," & _
        "IF(OR(N(" & q1 & ")>INDEX(" & yR & "," & n & "),N(" & q2 & ")>INDEX(" & yR & "," & n & "))," & _
        """" & U(word & " son noktan\u0131n \u00F6tesinde: son de\u011Fer") & """," & _
        "IF(OR(AND(N(" & q1 & ")>0,N(" & q1 & ")<INDEX(" & yR & ",1)),AND(N(" & q2 & ")>0,N(" & q2 & ")<INDEX(" & yR & ",1)))," & _
        """" & U(word & " ilk noktan\u0131n alt\u0131nda") & ""","""")))"
End Function

Private Function SecF(ByVal pCell As String, ByVal q As String) As String
    SecF = "=IF(" & pCell & "="""",""""," & pCell & "/" & q & ")"
End Function

Private Function A(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As String
    A = ws.Cells(r, c).Address(True, True)
End Function

Private Function Rg(ByVal ws As Worksheet, ByVal r1 As Long, ByVal c As Long, ByVal r2 As Long) As String
    Rg = ws.Range(ws.Cells(r1, c), ws.Cells(r2, c)).Address(True, True)
End Function

Private Sub Lab(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long, ByVal s As String)
    With ws.Cells(r, c)
        .Value = U(s)
        .Font.Bold = True
        .HorizontalAlignment = -4108
        .WrapText = True
    End With
End Sub

Private Sub Box(ByVal rng As Range)
    Dim b As Variant
    For Each b In Array(7, 8, 9, 10, 11, 12)
        rng.Borders(b).LineStyle = 1
        rng.Borders(b).Weight = 2
    Next b
End Sub

Private Sub Typed(ByVal rng As Range)
    rng.Interior.Color = RGB(255, 255, 204)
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
