Attribute VB_Name = "KENAR_AYAK"
Option Explicit
' Abutment report workbooks (8'6_..._KA1, 8'6_..._KA2) and the foundation workbook (8'8) - 2026-11-17a
' TEMEL_SAYFALARI: shows the sheet set of this abutment's foundation type, hides the other set,
' then rebuilds the contents and the figure / table lists (RAPOR_LISTE skips hidden sheets).
'   foundation type = workbook name KA_TEMEL_TIPI (abutment workbooks) or T_TEMEL_TIPI (foundation
'   workbook), both from the pier table of the main workbook, column Temel Tip:
'     KAZIKLI  -> piled set           2A_KAZIK / 2_KAZIK, GEO_KAZIK, KAZIK_UC, KAZIK_UC_EYL, MIDAS_CIKTISI_KAZIK
'     YUZEYSEL -> spread-footing set  2A_STABILITE, GEO_YUZEYSEL
'   A sheet of a set that the workbook does not hold is skipped.
'   Nothing is deleted: a hidden set comes back when the type changes and the tool runs again.
' KKZE_SAYFALARI_SESSIZ: the Eylemsizlik pages of 2A_KAZIK alone, by the KKZE choice of AKIS (run by DEGER_CAGIRMA).
' TEMEL_SAYFALARI_SESSIZ: the same without a message box; returns the log (scripted tests).

Private Const SCRIPT_ID As String = "abutment-sheets"
Private Const SCRIPT_VERSION As String = "2026-12-21a"
Private Const SCRIPT_CHANGELOG As String = "KKZE_SAYFALARI_SESSIZ: the Eylemsizlik pages of 2A_KAZIK follow the KKZE choice of AKIS (G_KKZE_1AS, gate KA_KKZE_SAYFA); Piled set takes the second phase sheets 3_KAZIK_ITME, KAZIK_UC_ITME, KAZIK_UC_KIN; Also for the foundation workbook 8'8 (type from T_TEMEL_TIPI, piled sheet 2_KAZIK); Its macro-window row is declared in this module ('@TOOL line), so a changed or new tool needs no PANEL release; New: shows the sheet set of the abutment's foundation type (KAZIKLI / YUZEYSEL), hides the other set, rebuilds the lists"
' macro-window row(s) of this module (PANEL reads them): order|group|title|macro|sheet|text|fields[|modules]
'@TOOL 30|Girdiler|Temel tipine g\u00F6re sayfalar|KENAR_AYAK.TEMEL_SAYFALARI||Temel tipine (KAZIKLI / Y\u00DCZEYSEL) g\u00F6re kaz\u0131kl\u0131 veya y\u00FCzeysel temel sayfalar\u0131n\u0131 g\u00F6sterir, di\u011Ferini gizler (silmez); i\u00E7indekiler ve \u015Fekil / tablo listelerini yeniler.|

Private Const SET_KAZIKLI As String = "2A_KAZIK|2_KAZIK|3_KAZIK_ITME|GEO_KAZIK|KAZIK_UC|KAZIK_UC_ITME|KAZIK_UC_KIN|KAZIK_UC_EYL|MIDAS_CIKTISI_KAZIK"
Private Const SET_YUZEYSEL As String = "2A_STABILITE|GEO_YUZEYSEL"
Private Const TYPE_NAMES As String = "KA_TEMEL_TIPI|T_TEMEL_TIPI"   ' the first one the workbook holds
Private Const SH_PILE As String = "2A_KAZIK"
Private Const GATE_NAME As String = "KA_KKZE_SAYFA"      ' INPUT cell: 1 = Eylemsizlik pages in the report, 0 = not
Private Const KKZE_NAME As String = "G_KKZE_1AS"         ' KKZE choice of AKIS row T-15
Private Const PG As Long = 46                            ' rows of one report page

Public Sub TEMEL_SAYFALARI()
    Dim s As String
    s = TEMEL_SAYFALARI_SESSIZ()
    If Left$(s, 5) = "FAIL:" Then
        ShowMsg mid$(s, 6), vbExclamation
    Else
        ShowMsg s, vbInformation
    End If
End Sub

Public Function TEMEL_SAYFALARI_SESSIZ() As String
    Dim t As String, showSet As String, hideSet As String, lg As String, s As String, chg As Boolean
    t = TemelTipi()
    Select Case t
        Case "KAZIKLI": showSet = SET_KAZIKLI: hideSet = SET_YUZEYSEL
        Case "YUZEYSEL": showSet = SET_YUZEYSEL: hideSet = SET_KAZIKLI
        Case Else
            TEMEL_SAYFALARI_SESSIZ = "FAIL:" & U("Temel tipi okunamad\u0131: '") & t & "'." & vbLf & _
                U("KA_TEMEL_TIPI / T_TEMEL_TIPI KAZIKLI veya Y\u00DCZEYSEL olmal\u0131 (ana \u00E7al\u0131\u015Fma kitab\u0131, INPUT ayak tablosu, Temel Tip s\u00FCtunu).")
            Exit Function
    End Select
    ' show first, so the workbook always keeps a visible sheet
    lg = SetVisible(showSet, True) & SetVisible(hideSet, False)
    s = KkzePages(chg)
    If Left$(s, 5) = "FAIL:" Then s = mid$(s, 6)
    If chg Then Application.Calculate
    lg = lg & s & RebuildLists()
    TEMEL_SAYFALARI_SESSIZ = U("Temel tipi: ") & t & vbLf & lg
End Function

' KKZE pages (owner 2026-12-21, docs/plans/kkze-pages-plan.md): the Eylemsizlik pages of 2A_KAZIK (8.6.7 table and the pile
' moment diagrams, from the page M_KAZIK_SAYFA2 to the end of M_KAZIK_SAYFA3) follow the gate cell KA_KKZE_SAYFA of INPUT:
' 1 = shown, 0 = hidden. The gate reads G_KKZE_1AS, the value used in AKIS row T-15 of the main workbook (DEGER_CAGIRMA
' brings it). The page numbers and heading codes read the gate in the workbook; here the rows, the drawings on them and the
' print area follow it. Nothing is deleted. A workbook without the gate name is left as it is.
' Returns "" (no gate), a log line, or "FAIL:..."; the lists are rebuilt when something changed.
Public Function KKZE_SAYFALARI_SESSIZ() As String
    Dim s As String, chg As Boolean
    s = KkzePages(chg)
    If chg And Left$(s, 5) <> "FAIL:" Then
        Application.Calculate
        s = s & RebuildLists()
    End If
    KKZE_SAYFALARI_SESSIZ = s
End Function

Private Function KkzePages(ByRef chg As Boolean) As String
    Dim ws As Worksheet, g As Range, k As Range, p2 As Range, p3 As Range, r1 As Long, r2 As Long, r As Long
    Dim openIt As Boolean, sel As String, shp As Shape, vis As Boolean
    Set g = BookName(GATE_NAME)
    If g Is Nothing Then Exit Function
    On Error GoTo Fail
    Set ws = ThisWorkbook.Worksheets(SH_PILE)
    Set p2 = ws.Names("M_KAZIK_SAYFA2").RefersToRange
    Set p3 = ws.Names("M_KAZIK_SAYFA3").RefersToRange
    g.Calculate
    If IsError(g.Value) Then Err.Raise vbObjectError + 70, , GATE_NAME & U(" h\u00FCcresi hata de\u011Feri g\u00F6steriyor.")
    If CStr(g.Value) <> "0" And CStr(g.Value) <> "1" Then Err.Raise vbObjectError + 70, , GATE_NAME & U(" 0 veya 1 olmal\u0131.")
    openIt = (CStr(g.Value) = "1")
    Set k = BookName(KKZE_NAME)
    If Not k Is Nothing Then
        If Not IsError(k.Value) Then sel = Trim$(CStr(k.Value))
    End If
    r1 = p2.Row: r2 = p3.Row + p3.Rows.Count - 1
    If r1 < 2 Or r2 <= r1 Then Err.Raise vbObjectError + 70, , U("M_KAZIK_SAYFA2 / 3 adlar\u0131 sayfa ba\u015Flar\u0131nda de\u011Fil.")
    If InStr(1, ws.Cells(r1 + PG - 3, 23).Formula, GATE_NAME, vbTextCompare) = 0 Then _
        Err.Raise vbObjectError + 70, , SH_PILE & " W" & (r1 + PG - 3) & U(" sayfa numaras\u0131 ") & GATE_NAME & U(" h\u00FCcresini okumuyor.")

    If openIt Then                                    ' rows first, so the drawings report their own rows
        For r = r1 To r2
            If ws.Rows(r).Hidden Then ws.Range(ws.Rows(r1), ws.Rows(r2)).Hidden = False: chg = True: Exit For
        Next r
    End If
    For Each shp In ws.Shapes
        If shp.Type <> msoComment Then
            r = shp.TopLeftCell.Row
            If r >= r1 And r <= r2 Then
                vis = (shp.Visible = msoTrue)
                If vis <> openIt Then shp.Visible = IIf(openIt, msoTrue, msoFalse): chg = True
            End If
        End If
    Next shp
    If Not openIt Then
        For r = r1 To r2
            If Not ws.Rows(r).Hidden Then ws.Range(ws.Rows(r1), ws.Rows(r2)).Hidden = True: chg = True: Exit For
        Next r
    End If
    If PrintPages(ws, r1, r2, openIt) Then chg = True

    KkzePages = "KKZE (AKIS T-15): " & IIf(sel = "", U("se\u00E7im bo\u015F, sayfalar g\u00F6r\u00FCn\u00FCr b\u0131rak\u0131ld\u0131"), sel & " -> " & _
        IIf(openIt, U("Eylemsizlik sayfalar\u0131 g\u00F6r\u00FCn\u00FCr"), U("Eylemsizlik sayfalar\u0131 gizli"))) & IIf(chg, "", U(" (de\u011Fi\u015Fiklik yok)")) & vbLf
    Exit Function
Fail:
    KkzePages = "FAIL:" & U("KKZE sayfalar\u0131: ") & Err.Description & vbLf
End Function

' print area of ws: the pieces above r1 stay; the pages r1..r2 (B:X, PG - 1 rows each) are in only when openIt. True = changed.
' Over 255 characters the area is given to the sheet's print-area name as a range (PageSetup refuses the text; as MIDAS_KAZIK).
Private Function PrintPages(ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long, ByVal openIt As Boolean) As Boolean
    Dim parts As Variant, a As String, i As Long, rg As Range, pa As Range, addr As String, was As String, r As Long, nm As Name, own As Name
    parts = Split(Replace(ws.PageSetup.PrintArea, ";", ","), ",")
    For i = LBound(parts) To UBound(parts)
        a = Trim$(parts(i))
        If InStr(a, "!") > 0 Then a = mid$(a, InStrRev(a, "!") + 1)
        If a <> "" Then
            Set rg = ws.Range(a)
            was = was & "," & rg.Address
            If rg.Row < r1 Then
                If rg.Row + rg.Rows.Count - 1 >= r1 Then Err.Raise vbObjectError + 71, , ws.Name & U(": yazd\u0131rma alan\u0131 par\u00E7as\u0131 KKZE sayfalar\u0131na ta\u015F\u0131yor: ") & rg.Address(False, False)
                addr = addr & "," & rg.Address
                If pa Is Nothing Then Set pa = rg Else Set pa = Union(pa, rg)
            End If
        End If
    Next i
    If pa Is Nothing Then Err.Raise vbObjectError + 71, , ws.Name & U(": yazd\u0131rma alan\u0131 yok.")
    If openIt Then
        For r = r1 To r2 Step PG
            Set rg = ws.Range(ws.Cells(r, 2), ws.Cells(r + PG - 2, 24))
            addr = addr & "," & rg.Address
            Set pa = Union(pa, rg)
        Next r
    End If
    If addr = was Then Exit Function
    addr = mid$(addr, 2)
    If Len(addr) <= 255 Then
        ws.PageSetup.PrintArea = addr
    Else
        ws.PageSetup.PrintArea = pa.Areas(1).Address
        For Each nm In ThisWorkbook.Names
            If Right$(nm.Name, 11) = "!Print_Area" Then
                If TypeOf nm.Parent Is Worksheet Then
                    If nm.Parent.Name = ws.Name Then
                        If own Is Nothing Or nm.NameLocal <> nm.Name Then Set own = nm
                    End If
                End If
            End If
        Next nm
        If own Is Nothing Then Err.Raise vbObjectError + 71, , ws.Name & ": print-area name not found."
        own.RefersTo = pa
    End If
    PrintPages = True
End Function

Private Function BookName(ByVal nm As String) As Range
    On Error Resume Next
    Set BookName = ThisWorkbook.Names(nm).RefersToRange.Cells(1, 1)
    On Error GoTo 0
End Function

Private Function RebuildLists() As String
    Dim r As Variant
    On Error Resume Next
    r = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!RAPOR_LISTE.LISTELERI_AYARLA_SESSIZ")
    If Err.Number <> 0 Then
        RebuildLists = U("Listeler yenilenemedi: ") & Err.Description & vbLf
        Err.Clear
    Else
        RebuildLists = U("\u0130\u00E7indekiler ve \u015Fekil / tablo listeleri yenilendi.") & vbLf
        If Len(CStr(r)) > 0 Then RebuildLists = RebuildLists & CStr(r)
    End If
    On Error GoTo 0
End Function

' Foundation type in capitals without Turkish dots: KAZIKLI, YUZEYSEL, or the text found
Private Function TemelTipi() As String
    Dim v As Variant, s As String, nm As Variant, found As Boolean
    For Each nm In Split(TYPE_NAMES, "|")
        On Error Resume Next
        v = ThisWorkbook.Names(CStr(nm)).RefersToRange.Cells(1, 1).Value
        found = (Err.Number = 0)
        Err.Clear
        On Error GoTo 0
        If found Then Exit For
    Next nm
    If Not found Then TemelTipi = U("(ad yok: ") & Replace(TYPE_NAMES, "|", " / ") & ")": Exit Function
    If IsError(v) Then TemelTipi = U("(hata de\u011Feri)"): Exit Function
    s = UCase$(Trim$(CStr(v)))
    s = Replace(s, ChrW(220), "U"): s = Replace(s, ChrW(252), "U")
    s = Replace(s, ChrW(304), "I"): s = Replace(s, ChrW(305), "I")
    TemelTipi = s
End Function

Private Function SetVisible(ByVal setList As String, ByVal vis As Boolean) As String
    Dim nm As Variant, ws As Worksheet, lg As String
    For Each nm In Split(setList, "|")
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(nm))
        On Error GoTo 0
        If ws Is Nothing Then
            ' not in this workbook (the sets cover the abutment and the foundation workbooks)
        ElseIf vis Then
            If ws.Visible <> xlSheetVisible Then ws.Visible = xlSheetVisible
            lg = lg & U("g\u00F6r\u00FCn\u00FCr: ") & nm & vbLf
        Else
            If ws.Visible = xlSheetVisible Then ws.Visible = xlSheetHidden
            lg = lg & U("gizli: ") & nm & vbLf
        End If
    Next nm
    SetVisible = lg
End Function

' The macro window (module PANEL) is optional: without it, a plain message box.
Private Sub ShowMsg(msg As String, icon As VbMsgBoxStyle)
    Dim title As String
    title = U("Temel tipine g\u00F6re sayfalar")
    On Error Resume Next
    Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PANEL.UiMsg", msg, icon, title
    If Err.Number <> 0 Then
        Err.Clear
        MsgBox msg, icon, title
    End If
End Sub

Private Function U(ByVal s As String) As String
    Dim p As Long
    p = InStr(s, "\u")
    Do While p > 0
        s = Left$(s, p - 1) & ChrW(CLng("&H" & mid$(s, p + 2, 4))) & mid$(s, p + 6)
        p = InStr(p + 1, s, "\u")
    Loop
    U = s
End Function
