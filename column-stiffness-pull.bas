Attribute VB_Name = "KOLON_RIJITLIK_CEK"
Option Explicit
' ============================================================================
'  KOLON_RIJITLIK_CEK - pulls the column stiffness file of the N-M window ('Kolon rijitligi' page, python -m
'  nm_check.stiffness) into the hidden sheet KOLON_RIJITLIK of the main workbook, for the second phase (DD1) build of
'  MIDAS_KOPRU (owner 2026-12-21, docs/plans/column-stiffness-plan.md, TKDY 2020 5.4.3.2 and EK 5B).
' ----------------------------------------------------------------------------
'  Source: the CSV file (UTF-8, ';', decimal point), asked in a file dialog (default = KOLON_RIJITLIK*.csv next to this
'  workbook). Line 1 the stamp '# KOLON_RIJITLIK=1; tool=; date=; saved=; piers=; source=', line 2 the column names, then
'  one line per pier. No workbook is opened: 8'7 is only looked at on the disk for its save time.
'  Target: sheet KOLON_RIJITLIK of this workbook, made when missing, hidden (the owner may look), cleared and written
'  again on every pull, values only. Workbook names, replaced on every pull:
'    M_KR_DAMGA = row 3: A 'KOLON_RIJITLIK', B 8'7 full path, C its saved time at the calculation, D pull time,
'                 E tool + version, F calculation time, G the pulled file
'    M_KR_TABLO = rows 6 ..: one per pier, the 21 columns of COLS (m, kN; fck and fyk in MPa)
'  The pull stops (and writes nothing) when the file is not of this layout, a value is not a number, a factor is not
'  My / (phi_y x Ec x I) of its own row, a pier is there twice, or 8'7 was saved after the calculation.
'  Entries: KOLON_RIJITLIK_CEK_AC (macro window), KOLON_RIJITLIK_CEK_RUN filePath [, silent] (scripted; returns 'OK' + the
'  summary or 'FAIL: ' + the reason).
' ============================================================================

Private Const SCRIPT_ID As String = "column-stiffness-pull"
Private Const SCRIPT_VERSION As String = "2026-12-21a"
Private Const SCRIPT_CHANGELOG As String = "New: pulls the column bending stiffness factors (TKDY 5.4.3.2, EK 5B) saved by the N-M window into the hidden sheet KOLON_RIJITLIK, read by MIDAS_KOPRU in the second phase (DD1) build."
' macro-window row(s) of this module (PANEL reads them): order|group|title|macro|sheet|text|fields[|modules]
'@TOOL 57|MIDAS modelleri|Kolon rijitli\u011Fi (N-M penceresinden \u00E7ek)|KOLON_RIJITLIK_CEK_AC||N-M kontrol\u00FC penceresinin 'Kolon rijitli\u011Fi' sayfas\u0131nda kaydedilen dosyay\u0131 gizli KOLON_RIJITLIK sayfas\u0131na \u00E7eker. K\u00F6pr\u00FC genel modeli ikinci a\u015Famada (Sismik, DD1) kolonlar\u0131n etkin e\u011Filme rijitli\u011Fini buradan okur (TKDY 5.4.3.2, EK 5B). 8'7 hesaptan sonra kaydedildiyse durur: \u00F6nce N-M penceresinde dosyay\u0131 yeniden okuyup kaydedin.|

Private Const MSG_TITLE As String = "KOLON_RIJITLIK_CEK"
Private Const SH_KR As String = "KOLON_RIJITLIK"
Private Const FILE_PATTERN As String = "KOLON_RIJITLIK*.csv"
Private Const FILE_TAG As String = "# KOLON_RIJITLIK=1; "
Private Const COLS As String = "ayak;grup;tip;En;Boy;Ag;Iyy;Izz;Ec;N;N_ayak;As;fck;fyk;My_yy;phi_yy;My_zz;phi_zz;k_yy;k_zz;gsd"
Private Const N_COL As Long = 21
Private Const C_IYY As Long = 7
Private Const C_IZZ As Long = 8
Private Const C_EC As Long = 9
Private Const C_MY As Long = 15                ' My_yy, phi_yy, My_zz, phi_zz
Private Const C_K As Long = 19                 ' k_yy, k_zz
Private Const C_GSD As Long = 21
Private Const ROW_STAMP As Long = 3
Private Const NCOL_STAMP As Long = 7
Private Const ROW_0 As Long = 6
Private Const M_KR_DAMGA As String = "M_KR_DAMGA"
Private Const M_KR_TABLO As String = "M_KR_TABLO"
Private Const TIME_TOL As Double = 1.5 / 86400#
Private Const FD_PICKER As Long = 3            ' msoFileDialogFilePicker

Private warnTxt As String

Public Sub KOLON_RIJITLIK_CEK_AC()
    Dim p As String, rep As String, ok As Boolean
    p = PickSource()
    If p = "" Then Exit Sub
    rep = Pull(p, ok)
    If ok Then
        UiMsg rep, IIf(warnTxt <> "", vbExclamation, vbInformation), MSG_TITLE
    Else
        UiMsg "Stopped: " & rep, vbCritical, MSG_TITLE
    End If
End Sub

' scripted (tests, project input app): "OK" + vbLf + the summary, or "FAIL: " + the reason
Public Function KOLON_RIJITLIK_CEK_RUN(ByVal filePath As String, Optional ByVal silent As Boolean = True) As String
    Dim rep As String, ok As Boolean
    rep = Pull(filePath, ok)
    KOLON_RIJITLIK_CEK_RUN = IIf(ok, "OK" & vbLf, "FAIL: ") & rep
    If Not silent Then UiMsg IIf(ok, "", "Stopped: ") & rep, IIf(ok, IIf(warnTxt <> "", vbExclamation, vbInformation), vbCritical), MSG_TITLE
End Function

' read and check everything first, then write the sheet and the names
Private Function Pull(ByVal filePath As String, ByRef ok As Boolean) As String
    Dim ln As Variant, head As String, src As String, tool As String, saved As Date, calc As Date, pullT As Date
    Dim a() As Variant, st() As Variant, n As Long, ws As Worksheet, made As Boolean, writing As Boolean, busy As Boolean
    Dim scrUpd As Boolean, evts As Boolean, prevWb As Workbook, prevSh As Object
    On Error GoTo Fail
    ok = False: warnTxt = ""
    filePath = Trim$(filePath)
    If filePath = "" Then Err.Raise vbObjectError + 1, , "No file given."
    ln = Split(Replace(ReadUtf8(filePath), vbCr, ""), vbLf)
    If UBound(ln) < 2 Then Err.Raise vbObjectError + 2, , "Not a column stiffness file of the N-M window ('Kolon rijitligi' page), or it has no pier rows: " & filePath
    head = CStr(ln(0))
    If Left$(head, Len(FILE_TAG)) <> FILE_TAG Then Err.Raise vbObjectError + 2, , "Not a column stiffness file of the N-M window ('Kolon rijitligi' page): " & filePath
    If CStr(ln(1)) <> COLS Then Err.Raise vbObjectError + 3, , "The columns of the file are not the ones this module knows: update the N-M window and the macros, then save the file again."
    src = StampVal(head, "source"): tool = StampVal(head, "tool")
    saved = StampTime(head, "saved"): calc = StampTime(head, "date")
    ReadRows ln, a, n
    If n <> CLng(Val(StampVal(head, "piers"))) Then Err.Raise vbObjectError + 4, , "The file is not complete: " & n & " pier rows, its first line says " & StampVal(head, "piers") & "."
    CheckSource src, saved
    CheckPiers a, n

    On Error Resume Next
    Set prevWb = ActiveWorkbook
    Set prevSh = ActiveSheet
    On Error GoTo Fail
    scrUpd = Application.ScreenUpdating: evts = Application.EnableEvents
    busy = True
    Application.ScreenUpdating = False: Application.EnableEvents = False
    pullT = Now
    writing = True
    Set ws = TargetSheet(made)
    ws.Cells.Clear
    ws.Cells(1, 1).Value = U("Kolon etkin e\u011Filme rijitli\u011Fi (TKDY 5.4.3.2, EK 5B). Bu sayfay\u0131 KOLON_RIJITLIK_CEK yazar, MIDAS_KOPRU okur: elle de\u011Fi\u015Ftirmeyin.")
    ws.Cells(1, 1).Font.Bold = True
    PutHeader ws, ROW_STAMP - 1, U("Damga;8'7 dosyas\u0131;8'7 kay\u0131t zaman\u0131;\u00C7ekme zaman\u0131;Ara\u00E7;Hesap zaman\u0131;\u00C7ekilen dosya")
    ReDim st(1 To 1, 1 To NCOL_STAMP)
    st(1, 1) = "'" & SH_KR: st(1, 2) = "'" & src: st(1, 3) = saved: st(1, 4) = pullT
    st(1, 5) = "'" & tool & ", " & MSG_TITLE & " " & SCRIPT_VERSION: st(1, 6) = calc: st(1, 7) = "'" & filePath
    ws.Range(ws.Cells(ROW_STAMP, 1), ws.Cells(ROW_STAMP, NCOL_STAMP)).Value = st
    ws.Range(ws.Cells(ROW_STAMP, 3), ws.Cells(ROW_STAMP, 4)).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    ws.Cells(ROW_STAMP, 6).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    PutHeader ws, ROW_0 - 1, COLS
    ws.Range(ws.Cells(ROW_0, 1), ws.Cells(ROW_0 + n - 1, N_COL)).Value = a
    SetName M_KR_DAMGA, ws.Range(ws.Cells(ROW_STAMP, 1), ws.Cells(ROW_STAMP, NCOL_STAMP))
    SetName M_KR_TABLO, ws.Range(ws.Cells(ROW_0, 1), ws.Cells(ROW_0 + n - 1, N_COL))
    If ws.Visible <> xlSheetHidden Then ws.Visible = xlSheetHidden

    Pull = SH_KR & IIf(made, " made and written: ", " written again: ") & n & " piers from " & Mid$(filePath, InStrRev(filePath, "\") + 1) & vbLf & _
        "  8'7: " & Mid$(src, InStrRev(src, "\") + 1) & ", saved " & Format$(saved, "yyyy-mm-dd hh:nn:ss") & ", calculated " & Format$(calc, "yyyy-mm-dd hh:nn:ss") & " (" & tool & ")" & vbLf & _
        "  factors along the bridge (Iyy) " & MinMax(a, n, C_K) & ", across (Izz) " & MinMax(a, n, C_K + 1) & IIf(warnTxt = "", "", vbLf & "Warnings:" & warnTxt)
    ok = True
CleanUp:
    On Error Resume Next
    If busy Then
        If Not prevWb Is Nothing Then prevWb.Activate
        If Not prevSh Is Nothing Then prevSh.Activate
        Application.EnableEvents = evts
        Application.ScreenUpdating = scrUpd
    End If
    Err.Clear
    On Error GoTo 0
    Exit Function
Fail:
    Pull = Err.Description
    If Len(Pull) = 0 Then Pull = "error " & Err.Number
    Pull = Pull & IIf(writing, " (" & SH_KR & " was being written and may be incomplete: pull again.)", " (" & SH_KR & " not changed.)")
    Resume CleanUp
End Function

Private Sub ReadRows(ln As Variant, ByRef a() As Variant, ByRef n As Long)
    Dim i As Long, k As Long, p As Variant, s As String, seen As Object, f As Double
    n = 0
    For i = 2 To UBound(ln)
        If Len(Trim$(CStr(ln(i)))) > 0 Then n = n + 1
    Next i
    If n = 0 Then Err.Raise vbObjectError + 5, , "The file has no pier rows."
    ReDim a(1 To n, 1 To N_COL)
    Set seen = CreateObject("Scripting.Dictionary"): seen.CompareMode = vbTextCompare
    n = 0
    For i = 2 To UBound(ln)
        If Len(Trim$(CStr(ln(i)))) > 0 Then
            p = Split(CStr(ln(i)), ";")
            If UBound(p) + 1 <> N_COL Then Err.Raise vbObjectError + 5, , "Line " & i + 1 & " of the file has " & UBound(p) + 1 & " values, " & N_COL & " expected."
            n = n + 1
            For k = 1 To N_COL
                s = Trim$(CStr(p(k - 1)))
                If k <= 3 Or k = C_GSD Then
                    a(n, k) = "'" & s
                Else
                    If s = "" Or s Like "*[!0-9.eE+-]*" Then Err.Raise vbObjectError + 6, , "Line " & i + 1 & ", column " & Split(COLS, ";")(k - 1) & ": '" & s & "' is not a number."
                    a(n, k) = Val(s)
                    If a(n, k) <= 0 Then Err.Raise vbObjectError + 6, , "Line " & i + 1 & ", column " & Split(COLS, ";")(k - 1) & ": must be > 0."
                End If
            Next k
            s = Mid$(CStr(a(n, 1)), 2)
            If Not (s Like "P#" Or s Like "P##" Or s Like "P###") Then Err.Raise vbObjectError + 7, , "Line " & i + 1 & ": '" & s & "' is not a pier label (P1, P2, ...)."
            If seen.Exists(s) Then Err.Raise vbObjectError + 7, , s & " is in the file twice."
            seen(s) = n
            For k = 0 To 1
                f = a(n, C_MY + 2 * k) / (a(n, C_MY + 2 * k + 1) * a(n, C_EC) * a(n, IIf(k = 0, C_IYY, C_IZZ)))
                If Abs(f - a(n, C_K + k)) > 0.0002 Or f > 1 Then Err.Raise vbObjectError + 8, , s & ": the factor " & Trim$(Str$(a(n, C_K + k))) & " is not My / (phi_y x Ec x I) of its own row (" & Format$(f, "0.0000") & "), or it is above 1: save the file again."
            Next k
        End If
    Next i
End Sub

' 8'7 must not be newer than the calculation (MIDAS_KOPRU looks again before the build)
Private Sub CheckSource(ByVal src As String, ByVal saved As Date)
    Dim fso As Object, t As Date
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(src) Then
        AddWarn "8'7 is not at " & src & " on this PC: its save time could not be checked."
        Exit Sub
    End If
    t = fso.GetFile(src).DateLastModified
    If CDbl(t) > CDbl(saved) + TIME_TOL Then Err.Raise vbObjectError + 9, , "8'7 was saved after the calculation (" & Format$(t, "yyyy-mm-dd hh:nn:ss") & ", the file holds its save of " & Format$(saved, "yyyy-mm-dd hh:nn:ss") & _
        "): open the page 'Kolon rijitligi' of the N-M window again and save the file again."
End Sub

' against the pier table of this workbook, warnings only: MIDAS_KOPRU stops on a missing pier and on another size
Private Sub CheckPiers(a() As Variant, ByVal n As Long)
    Dim tb As Range, i As Long, k As Long, s As String, have As Object, miss As String, old As String, may As String
    Set have = CreateObject("Scripting.Dictionary"): have.CompareMode = vbTextCompare
    For i = 1 To n
        s = Mid$(CStr(a(i, 1)), 2): have(s) = i
        Select Case Mid$(CStr(a(i, C_GSD)), 2)
            Case "ok"
            Case "stale": old = old & IIf(old = "", "", ", ") & s
            Case Else: may = may & IIf(may = "", "", ", ") & s
        End Select
    Next i
    If old <> "" Then AddWarn "GSD was read before the last force pull of 8'7, MIDAS_KOPRU will stop: " & old & ". Read GSD again in 8'7, then save the file again."
    If may <> "" Then AddWarn "GSD may be older than the forces of 8'7: " & may & "."
    On Error Resume Next
    Set tb = ThisWorkbook.Names("G_AYAK_TABLOSU").RefersToRange
    On Error GoTo 0
    If tb Is Nothing Then Exit Sub
    For k = 1 To tb.Rows.Count
        If Not IsError(tb.Cells(k, 1).Value) And Not IsError(tb.Cells(k, 3).Value) Then
            s = UCase$(Trim$(CStr(tb.Cells(k, 1).Value)))
            If s Like "P#*" And Trim$(CStr(tb.Cells(k, 3).Value)) <> "" Then
                If Not have.Exists(s) Then miss = miss & IIf(miss = "", "", ", ") & s
            End If
        End If
    Next k
    If miss <> "" Then AddWarn "Piers of G_AYAK_TABLOSU without a factor, the DD1 build stops when the bridge has them: " & miss & "."
End Sub

' ---------------------------------------------------------------------------- helpers
Private Function ReadUtf8(ByVal path As String) As String
    Dim st As Object, s As String
    If Not CreateObject("Scripting.FileSystemObject").FileExists(path) Then Err.Raise vbObjectError + 1, , "File not found: " & path
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.LoadFromFile path
    s = st.ReadText(-1)
    st.Close
    If Len(s) > 0 Then
        If (AscW(Left$(s, 1)) And &HFFFF&) = &HFEFF& Then s = Mid$(s, 2)
    End If
    ReadUtf8 = s
End Function

' value of a key of the stamp line; source is the last one and may hold any text
Private Function StampVal(ByVal head As String, ByVal key As String) As String
    Dim p As Long, e As Long
    p = InStr(1, head, "; " & key & "=", vbBinaryCompare)
    If p = 0 Then Err.Raise vbObjectError + 3, , "The first line of the file has no '" & key & "'."
    p = p + Len(key) + 3
    e = 0
    If key <> "source" Then e = InStr(p, head, "; ", vbBinaryCompare)
    If e = 0 Then StampVal = Trim$(Mid$(head, p)) Else StampVal = Trim$(Mid$(head, p, e - p))
End Function

Private Function StampTime(ByVal head As String, ByVal key As String) As Date
    Dim s As String
    s = StampVal(head, key)
    If Not s Like "####-##-## ##:##:##" Then Err.Raise vbObjectError + 3, , "The first line of the file has no time in '" & key & "' (" & s & ")."
    StampTime = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 6, 2)), CInt(Mid$(s, 9, 2))) + TimeSerial(CInt(Mid$(s, 12, 2)), CInt(Mid$(s, 15, 2)), CInt(Mid$(s, 18, 2)))
End Function

Private Function MinMax(a() As Variant, ByVal n As Long, ByVal c As Long) As String
    Dim i As Long, lo As Double, hi As Double
    lo = a(1, c): hi = a(1, c)
    For i = 2 To n
        If a(i, c) < lo Then lo = a(i, c)
        If a(i, c) > hi Then hi = a(i, c)
    Next i
    MinMax = Replace(Format$(lo, "0.0000"), ",", ".") & " to " & Replace(Format$(hi, "0.0000"), ",", ".")
End Function

Private Sub PutHeader(ws As Worksheet, ByVal r As Long, ByVal txt As String)
    Dim p As Variant, j As Long
    p = Split(txt, ";")
    For j = 0 To UBound(p): ws.Cells(r, j + 1).Value = "'" & CStr(p(j)): Next j
    ws.Range(ws.Cells(r, 1), ws.Cells(r, UBound(p) + 1)).Font.Bold = True
End Sub

Private Function TargetSheet(ByRef made As Boolean) As Worksheet
    Dim ws As Worksheet, i As Long, lastVis As Object
    made = False
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SH_KR)
    On Error GoTo 0
    If ws Is Nothing Then
        For i = ThisWorkbook.Sheets.Count To 1 Step -1
            If ThisWorkbook.Sheets(i).Visible = xlSheetVisible Then Set lastVis = ThisWorkbook.Sheets(i): Exit For
        Next i
        If lastVis Is Nothing Then Err.Raise vbObjectError + 60, , "This workbook has no visible sheet to place " & SH_KR & " after."
        Set ws = ThisWorkbook.Worksheets.Add(After:=lastVis)
        ws.Name = SH_KR
        made = True
    End If
    Set TargetSheet = ws
End Function

Private Sub SetName(ByVal nm As String, r As Range)
    Dim n As Name
    For Each n In ThisWorkbook.Names
        If StrComp(n.Name, nm, vbTextCompare) = 0 Then n.Delete: Exit For
    Next n
    ThisWorkbook.Names.Add Name:=nm, RefersTo:="='" & r.Worksheet.Name & "'!" & r.Address(True, True)
End Sub

Private Function PickSource() As String
    Dim fd As Object, def As String, f As String
    On Error Resume Next                    ' Dir$ fails on a web (OneDrive) path: no default then
    If ThisWorkbook.Path <> "" Then
        f = Dir$(ThisWorkbook.Path & "\" & FILE_PATTERN)
        def = ThisWorkbook.Path & "\" & f
    End If
    If Err.Number <> 0 Then def = ""
    Err.Clear
    On Error GoTo 0
    PickSource = AppFile(U("N-M penceresinin kolon rijitli\u011Fi dosyas\u0131n\u0131 se\u00E7in"), "*.csv", def, FILE_PATTERN)
    If PickSource <> "?" Then Exit Function
    PickSource = ""
    Set fd = Application.FileDialog(FD_PICKER)
    With fd
        .Title = U("N-M penceresinin kolon rijitli\u011Fi dosyas\u0131n\u0131 se\u00E7in")
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "CSV", "*.csv"
        If def <> "" Then .InitialFileName = def
        If .Show = -1 Then PickSource = CStr(.SelectedItems(1))
    End With
End Function

' a file chosen on the page of the project input app when the macro runs from there (PANEL.UiFile, called by name: an
' older PANEL has none); "?" = not from the app, the Excel window asks as always; "" = cancelled
Private Function AppFile(ByVal prompt As String, ByVal filt As String, Optional ByVal start As String = "", Optional ByVal want As String = "", Optional ByVal folder As Boolean = False) As String
    Dim v As Variant
    AppFile = "?"
    On Error Resume Next
    v = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PANEL.UiFile", prompt, filt, start, want, folder)
    If Err.Number = 0 Then
        If VarType(v) = vbString Then AppFile = v
    End If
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
