Attribute VB_Name = "KA_PY"
Option Explicit
' ============================================================================
'  KA_PY - staging module, abutment gate stage S2 (owner 2026-12-04, docs/global-input/bridge-abutment-gate-plan.md,
'  decision Q6: one PY band per KA workbook in the 8'8 PY layout, with the 8'8 import tool).
' ----------------------------------------------------------------------------
'  Lives in the KA workbook (8'6_GEN_..._KA1 / _KA2). Sheet PY right after INPUT with ONE band at column 1 (header
'  row 2 = 1, label 'Kenar ayak' + KA_SECIM), workbook name M_PY_GRUP = PY!$2:$2, the same rows and blocks as the 8'8
'  PY sheet (tools/foundation_build/PY_SAYFA.bas = THE ONE PLACE of the layout; TEMEL_GRUP PyWriteBand, MIDAS_TEMEL and
'  MIDAS_KOPRU read the same cells; change them together): block A pile-group factors (D = KA_KAZIK_CAP, sX =
'  KA_KAZIK_ARALIK_BOYUNA, sY = KA_KAZIK_ARALIK_ENINE: X along the bridge as 8'8's X = Boy, to be confirmed by the
'  owner), block B p-y curves, block C t-z layers, block D Q-z. The pull tool KA_YAY_CEK of the main workbook copies
'  the band into its hidden sheet KA_YAY.
'  Import = port of TEMEL_GRUP PyImportTop / PyReadSource (file in the A1_Py-Tz-Qz.xlsx layout, opened read-only and
'  closed without saving): points, curve depths (P-Y row 2) and t-z top / bottom ('a - b m arasi') are written; the
'  typed y_ST / y_EQ, z_ST / z_EQ and Pm cells are never touched; points already there are replaced after one Yes.
'  Entries: KA_PY_AKTAR (macro window; makes the sheet first when it is missing, after a Yes), KA_PY_AKTAR_SESSIZ
'  srcPath [, overwrite] and KA_PY_AKTAR_RUN reportFile, srcPath [, overwrite] (scripted, no dialog; they make the
'  sheet when it is missing), KA_PY_KUR_SESSIZ / KA_PY_KUR_RUN reportFile (the sheet only; refused when PY or
'  M_PY_GRUP exists).
'  Not in the manifest (tools/bridge_py/ until S6).
' ============================================================================

Private Const SCRIPT_ID As String = "ka-py-band"
Private Const SCRIPT_VERSION As String = "2026-12-04a"
Private Const SCRIPT_CHANGELOG As String = "New: PY sheet with one p-y / t-z / Q-z band (8'8 layout) in the KA workbook and the import of an A1_Py-Tz-Qz.xlsx file into it, for the abutment gate of the bridge seismic model"
' macro-window row(s) of this module (PANEL reads them): order|group|title|macro|sheet|text|fields[|modules]
'@TOOL 46|Girdiler|PY e\u011Frilerini i\u00E7e aktar|KA_PY.KA_PY_AKTAR||A1_Py-Tz-Qz.xlsx d\u00FCzenindeki bir dosyan\u0131n p-y e\u011Frilerini, t-z tabakalar\u0131n\u0131 ve Q-z e\u011Frisini (derinlikler ve tabaka \u00FCst / alt\u0131 ile) PY sayfas\u0131ndaki kenar ayak band\u0131na yazar; y / z ve Pm h\u00FCcrelerine dokunmaz. PY sayfas\u0131 yoksa \u00F6nce onu kurar (sorar). K\u00F6pr\u00FC genel modelinin kenar ayak kaz\u0131klar\u0131 bu band\u0131 okur (ana dosyada 'Kenar ayak yaylar\u0131 (KA'dan \u00E7ek)').|

Private Const MSG_TITLE As String = "KA_PY"
Private Const SH As String = "PY"
Private Const SH_IN As String = "INPUT"
Private Const N_PY As String = "M_PY_GRUP"
Private Const FONT_CELL As String = "A85"       ' INPUT cell whose font the PY sheet takes (the geometry block)
' ---- band layout: copy of tools/foundation_build/PY_SAYFA.bas (THE ONE PLACE); change them together ----
Private Const PY_HDR As Long = 2
Private Const PY_BW As Long = 11
Private Const PY_A0 As Long = 4
Private Const PY_NC As Long = 40
Private Const PY_CR As Long = 28
Private Const PY_NPT As Long = 25
Private Const PY_B0 As Long = 15
Private Const PY_NL As Long = 10
Private Const PY_LR As Long = 15
Private Const PY_NTZ As Long = 12
Private Const PY_C0 As Long = PY_B0 + 1 + PY_NC * PY_CR + 1   ' 1137
Private Const PY_D0 As Long = PY_C0 + 1 + PY_NL * PY_LR + 1   ' 1289
Private Const PY_NQZ As Long = 12
Private Const PY_LAST As Long = PY_D0 + 3 + PY_NQZ             ' 1304
Private Const PY_PMAVG As Long = 6
Private Const BAND_NO As Long = 1                               ' the one band of a KA workbook
' ---- source file of the import (owner's A1_Py-Tz-Qz.xlsx layout): copy of TEMEL_GRUP's PY_SRC_ constants ----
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

Private scripted As Boolean

' ============================================================================
'  entries
' ============================================================================
' macro window: the file is asked; the sheet is made first when it is missing (after a Yes)
Public Sub KA_PY_AKTAR()
    Dim s As String
    scripted = False
    s = ImportTop("", False)
    If Left$(s, 4) = "OK: " Then ShowMsg Mid$(s, 5), vbInformation Else ShowMsg Replace(s, "STOPPED: ", "", 1, 1), vbExclamation
End Sub

' scripted: srcPath = the curve file; overwrite False stops (nothing written) when the band holds points / depths, True
' empties them first; the sheet is made when it is missing; returns 'OK: ...' or 'STOPPED: ...'
Public Function KA_PY_AKTAR_SESSIZ(ByVal srcPath As String, Optional ByVal overwrite As Boolean = False) As String
    scripted = True
    KA_PY_AKTAR_SESSIZ = ImportTop(srcPath, overwrite)
End Function

Public Sub KA_PY_AKTAR_RUN(ByVal reportFile As String, ByVal srcPath As String, Optional ByVal overwrite As Boolean = False)
    scripted = True
    WriteReport reportFile, ImportTop(srcPath, overwrite)
End Sub

' scripted: the PY sheet only (refused when the sheet PY or the name M_PY_GRUP exists)
Public Function KA_PY_KUR_SESSIZ() As String
    scripted = True
    KA_PY_KUR_SESSIZ = InstallTop()
End Function

Public Sub KA_PY_KUR_RUN(ByVal reportFile As String)
    scripted = True
    WriteReport reportFile, InstallTop()
End Sub

' ============================================================================
'  the sheet
' ============================================================================
Private Function InstallTop() As String
    Dim ws As Worksheet, eTx As String, calc As Long
    On Error GoTo Bad
    calc = Application.Calculation
    Application.ScreenUpdating = False
    Set ws = MakeSheet(ThisWorkbook)
    Application.Calculation = calc
    ws.Calculate
    Application.ScreenUpdating = True
    InstallTop = "OK: " & U("PY sayfas\u0131 kuruldu (") & ws.Name & U(", bant s\u00FCtun A, ad ") & N_PY & " = " & ThisWorkbook.Names(N_PY).RefersTo & U("). Sat\u0131rlar: A ") & PY_A0 & ", B " & PY_B0 & "-" & PY_C0 - 2 & ", C " & PY_C0 & "-" & PY_D0 - 2 & ", D " & PY_D0 & "-" & PY_LAST & "."
    Exit Function
Bad:
    eTx = Err.Description
    On Error Resume Next
    Application.Calculation = calc
    Application.ScreenUpdating = True
    InstallTop = "STOPPED: " & eTx
End Function

' sheet PY after INPUT with the one band; raises when the sheet or the name exists or INPUT is missing
Private Function MakeSheet(wb As Workbook) As Worksheet
    Dim ws As Worksheet, wi As Worksheet, nm As Name
    On Error Resume Next
    Set ws = wb.Worksheets(SH)
    Set wi = wb.Worksheets(SH_IN)
    On Error GoTo 0
    Set nm = WbName(wb, N_PY)
    If Not ws Is Nothing Then Err.Raise vbObjectError + 1, , U("Bu dosyada ") & SH & U(" sayfas\u0131 zaten var.")
    If Not nm Is Nothing Then Err.Raise vbObjectError + 2, , U("Bu dosyada ") & N_PY & U(" ad\u0131 zaten var (") & nm.RefersTo & ")."
    If wi Is Nothing Then Err.Raise vbObjectError + 3, , U("Bu dosyada ") & SH_IN & U(" sayfas\u0131 yok.")
    Application.Calculation = xlCalculationManual
    Set ws = wb.Worksheets.Add(After:=wi)
    ws.Name = SH
    ws.Cells.Font.Name = wi.Range(FONT_CELL).Font.Name
    ws.Cells.Font.Size = wi.Range(FONT_CELL).Font.Size
    ws.Cells.VerticalAlignment = -4108
    ws.Cells(1, 1).Value = U("p-y / t-z / Q-z YAYLARI (k\u00F6pr\u00FC genel modeli, Kenar ayak = Kaz\u0131kl\u0131 model)")
    ws.Cells(1, 1).Font.Bold = True
    ws.Cells(1, 1).Font.Size = wi.Range(FONT_CELL).Font.Size + 2
    WriteBand ws, 1, BAND_NO
    wb.Names.Add Name:=N_PY, RefersTo:="='" & SH & "'!$" & PY_HDR & ":$" & PY_HDR
    Set MakeSheet = ws
End Function

' ============================================================================
'  the import (port of TEMEL_GRUP PyImportTop for one band)
' ============================================================================
Private Function ImportTop(ByVal srcPath As String, ByVal overwrite As Boolean) As String
    Dim wb As Workbook, ws As Worksheet, c As Long, p As String, v As Variant, made As Boolean, calc As Long
    Dim ob As Workbook, wasOpen As Boolean, ev As Boolean, evSet As Boolean, w As Workbook, fn As String
    Dim nC As Long, cPts() As Variant, cLab() As String, nL As Long, lPts() As Variant, lLab() As String, qPts As Variant, nQ As Long
    Dim nOld As Long, i As Long, r0 As Long, np As Long, s As String, ptC As Long, ptL As Long, labs As String, eTx As String
    Dim cDep() As Variant, lTop() As Variant, lBot() As Variant, warn As String, why As String
    On Error GoTo Bad
    Set wb = ThisWorkbook
    calc = Application.Calculation
    Set ws = PySheet(wb, why)
    If ws Is Nothing Then
        If Len(why) > 0 Then Err.Raise vbObjectError + 80, , why
        If Not scripted Then
            If Ask(U("Bu dosyada PY sayfas\u0131 yok.") & vbLf & vbLf & U("Evet: INPUT'tan sonra PY sayfas\u0131 (tek kenar ayak band\u0131, 8'8 d\u00FCzeni) kurulur, sonra dosya sorulur.") & vbLf & U("Hay\u0131r: hi\u00E7bir \u015Fey yap\u0131lmaz.")) <> vbYes Then Err.Raise vbObjectError + 80, , U("PY sayfas\u0131 kurulmad\u0131; hi\u00E7bir \u015Fey yaz\u0131lmad\u0131.")
        End If
        Application.ScreenUpdating = False
        Set ws = MakeSheet(wb)
        Application.Calculation = calc
        made = True
    End If
    c = PyBandCol(ws, BAND_NO)
    If c = 0 Then Err.Raise vbObjectError + 80, , ws.Name & U(" sayfas\u0131nda kenar ayak band\u0131 yok (") & PY_HDR & U(". sat\u0131rda ") & BAND_NO & U(" yok).")
    ' the file
    p = srcPath
    If Len(p) = 0 Then
        If scripted Then Err.Raise vbObjectError + 80, , U("Dosya verilmedi.")
        On Error Resume Next
        If Len(wb.Path) > 0 Then ChDrive wb.Path: ChDir wb.Path
        On Error GoTo Bad
        Application.ScreenUpdating = True
        v = Application.GetOpenFilename(U("Excel (*.xlsx;*.xlsm),*.xlsx;*.xlsm"), , U("Kenar ayak i\u00E7in p-y / t-z / Q-z dosyas\u0131n\u0131 se\u00E7in"))
        If VarType(v) = vbBoolean Then Err.Raise vbObjectError + 80, , U("Dosya se\u00E7ilmedi; e\u011Friler yaz\u0131lmad\u0131.") & IIf(made, U(" (PY sayfas\u0131 kuruldu.)"), "")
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
    ' points, depths and tops / bottoms already in the band: asked once (window), overwrite (scripted)
    nOld = PyBandData(ws, c) + PyDepthCnt(ws, c)
    If nOld > 0 Then
        If scripted Then
            If Not overwrite Then Err.Raise vbObjectError + 80, , U("Kenar ayak band\u0131nda ") & nOld & U(" nokta / derinlik / \u00FCst / alt h\u00FCcresi dolu; hi\u00E7bir \u015Fey yaz\u0131lmad\u0131 (overwrite = True ile de\u011Fi\u015Ftirilir).")
        Else
            Application.ScreenUpdating = True
            If Ask(U("Kenar ayak band\u0131nda (") & ws.Name & ") " & nOld & U(" nokta / derinlik / \u00FCst / alt h\u00FCcresi dolu.") & vbLf & vbLf & _
                U("Evet: band\u0131n b\u00FCt\u00FCn p-y, t-z ve Q-z noktalar\u0131, e\u011Fri derinlikleri ve tabaka \u00FCst / alt\u0131 silinir ve ") & fn & U(" dosyas\u0131ndakiler yaz\u0131l\u0131r (y, z ve Pm h\u00FCcrelerine dokunulmaz).") & vbLf & _
                U("Hay\u0131r: hi\u00E7bir \u015Fey yaz\u0131lmaz.")) <> vbYes Then Err.Raise vbObjectError + 80, , U("Hi\u00E7bir \u015Fey yaz\u0131lmad\u0131 (bantta noktalar / derinlikler var).")
            Application.ScreenUpdating = False
        End If
        PyClearPoints ws, c
        PyClearDepths ws, c
    End If
    For i = 1 To nC
        r0 = PY_B0 + 1 + (i - 1) * PY_CR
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
        r0 = PY_C0 + 1 + (i - 1) * PY_LR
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
    ws.Cells(PY_D0 + 4, c + 1).Resize(nQ, 2).Value = qPts
    ws.Calculate
    s = U("Kenar ayak band\u0131na yaz\u0131ld\u0131 (") & ws.Name & U(", s\u00FCtun A), dosya ") & fn & vbLf
    If made Then s = U("PY sayfas\u0131 kuruldu (ad ") & N_PY & ")." & vbLf & s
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
    ImportTop = "OK: " & s
    Exit Function
Bad:
    eTx = Err.Description
    On Error Resume Next
    If evSet Then Application.EnableEvents = ev
    If Not ob Is Nothing And Not wasOpen Then ob.Close SaveChanges:=False
    Application.Calculation = calc
    Application.ScreenUpdating = True
    If made Then eTx = eTx & U(" (PY sayfas\u0131 kuruldu.)")
    ImportTop = "STOPPED: " & eTx
End Function

' the three sheets of the source (names holding P-Y, T-Z, Q-Z) read into point arrays (1..n, 1..2) as m / kN; raises with
' the reason when a count is above what a band holds, a point is not a number or y / z does not increase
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
    If nC > PY_NC Then Err.Raise vbObjectError + 81, , sP.Name & ": " & nC & U(" p-y e\u011Frisi var; bant en \u00E7ok ") & PY_NC & U(" e\u011Fri al\u0131r. Hi\u00E7bir \u015Fey yaz\u0131lmad\u0131.")
    ReDim cPts(1 To nC): ReDim cLab(1 To nC): ReDim cDep(1 To nC)
    For i = 1 To nC
        sc = PY_SRC_C1 + PY_SRC_BW * (i - 1)
        x = PySV(v, PY_SRC_HDR, sc)
        cLab(i) = PyLabel(x)
        If Not IsError(x) Then
            If VarType(x) = vbDouble Then cDep(i) = CDbl(x)
        End If
        cPts(i) = PySrcPoints(v, sP, PY_SRC_R1, sc + PY_SRC_Y, sc + PY_SRC_Y + 1, 1#, PY_NPT, U("p-y e\u011Fri ") & i)
    Next i
    v = PySrcArr(sT)
    nL = 0
    Do
        sr = TZ_SRC_R1 + TZ_SRC_LR * nL
        If PyBlank(PySV(v, sr, TZ_SRC_CZ)) Then Exit Do
        nL = nL + 1
    Loop
    If nL = 0 Then Err.Raise vbObjectError + 81, , sT.Name & U(": t-z tabakas\u0131 yok (") & TZ_SRC_R1 & U(". sat\u0131rda z yok).")
    If nL > PY_NL Then Err.Raise vbObjectError + 81, , sT.Name & ": " & nL & U(" t-z tabakas\u0131 var; bant en \u00E7ok ") & PY_NL & U(" tabaka al\u0131r. Hi\u00E7bir \u015Fey yaz\u0131lmad\u0131.")
    ReDim lPts(1 To nL): ReDim lLab(1 To nL): ReDim lTop(1 To nL): ReDim lBot(1 To nL)
    For i = 1 To nL
        sr = TZ_SRC_R1 + TZ_SRC_LR * (i - 1)
        lLab(i) = Trim$(PyLabel(PySV(v, sr - 6, TZ_SRC_CZ)) & " " & PyLabel(PySV(v, sr - TZ_SRC_RNG, TZ_SRC_CZ)))
        If PyRangeTx(PyLabel(PySV(v, sr - TZ_SRC_RNG, TZ_SRC_CZ)), a, b) Then lTop(i) = a: lBot(i) = b
        lPts(i) = PySrcPoints(v, sT, sr, TZ_SRC_CZ, TZ_SRC_CZ + 1, 1#, PY_NTZ, U("t-z tabaka ") & i)
    Next i
    v = PySrcArr(sQ)
    qPts = PySrcPoints(v, sQ, QZ_SRC_R1, QZ_SRC_CZ, QZ_SRC_CZ + 1, 0.001, PY_NQZ, "Q-z")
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

' 'a - b m arasi' (a, b with a decimal point or comma) -> a, b; False unless two numbers with a < b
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

' ============================================================================
'  band cells
' ============================================================================
' the sheet of M_PY_GRUP; Nothing with why = "" when the name is missing (the sheet can be made), why <> "" when the
' name is there but wrong, or a sheet PY exists without the name
Private Function PySheet(wb As Workbook, ByRef why As String) As Worksheet
    Dim nm As Name, r As Range, ws As Worksheet
    why = ""
    Set nm = WbName(wb, N_PY)
    If nm Is Nothing Then
        On Error Resume Next
        Set ws = wb.Worksheets(SH)
        On Error GoTo 0
        If Not ws Is Nothing Then why = U("Bu dosyada ") & SH & U(" sayfas\u0131 var ama ") & N_PY & U(" ad\u0131 yok: sayfa bu ara\u00E7la kurulmam\u0131\u015F. Sayfay\u0131 silin veya ad\u0131n\u0131 de\u011Fi\u015Ftirin.")
        Exit Function
    End If
    On Error Resume Next
    Set r = nm.RefersToRange
    On Error GoTo 0
    If r Is Nothing Then why = N_PY & U(" bir sat\u0131r g\u00F6stermiyor: ") & nm.RefersTo: Exit Function
    If r.Row <> PY_HDR Then why = N_PY & " = " & nm.RefersTo & U(": bant ba\u015Fl\u0131k sat\u0131r\u0131 ") & PY_HDR & U(". sat\u0131r olmal\u0131 (PY_SAYFA d\u00FCzeni)."): Exit Function
    Set PySheet = r.Worksheet
End Function

Private Function PyBandCol(ws As Worksheet, ByVal k As Long) As Long
    Dim c As Long, v As Variant, last As Long
    With ws.UsedRange
        last = .Column + .Columns.Count - 1
    End With
    For c = 1 To last Step PY_BW
        v = ws.Cells(PY_HDR, c).Value
        If PyIsNum(v) Then
            If CDbl(v) = k Then PyBandCol = c: Exit Function
        End If
    Next c
End Function

' filled point cells of blocks B / C / D
Private Function PyBandData(ws As Worksheet, ByVal c As Long) As Long
    Dim f As Variant, i As Long, r0 As Long, n As Long
    f = ws.Range(ws.Cells(1, c), ws.Cells(PY_LAST, c + 9)).Formula
    For i = 1 To PY_NC
        r0 = PY_B0 + 1 + (i - 1) * PY_CR
        n = n + PyCnt(f, r0 + 3, r0 + 2 + PY_NPT, 1, 2)
    Next i
    For i = 1 To PY_NL
        r0 = PY_C0 + 1 + (i - 1) * PY_LR
        n = n + PyCnt(f, r0 + 3, r0 + 2 + PY_NTZ, 1, 2)
    Next i
    r0 = PY_D0 + 1
    n = n + PyCnt(f, r0 + 3, r0 + 2 + PY_NQZ, 1, 2)
    PyBandData = n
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
    f = ws.Range(ws.Cells(1, c), ws.Cells(PY_LAST, c + 9)).Formula
    For i = 1 To PY_NC
        r0 = PY_B0 + 1 + (i - 1) * PY_CR
        PyDepthCnt = PyDepthCnt + PyCnt(f, r0 + 1, r0 + 1, 1, 1)
    Next i
    For i = 1 To PY_NL
        r0 = PY_C0 + 1 + (i - 1) * PY_LR
        PyDepthCnt = PyDepthCnt + PyCnt(f, r0 + 1, r0 + 1, 1, 2)
    Next i
End Function

Private Sub PyClearPoints(ws As Worksheet, ByVal c As Long)
    Dim i As Long, r0 As Long
    For i = 1 To PY_NC
        r0 = PY_B0 + 1 + (i - 1) * PY_CR
        ws.Range(ws.Cells(r0 + 3, c + 1), ws.Cells(r0 + 2 + PY_NPT, c + 2)).ClearContents
    Next i
    For i = 1 To PY_NL
        r0 = PY_C0 + 1 + (i - 1) * PY_LR
        ws.Range(ws.Cells(r0 + 3, c + 1), ws.Cells(r0 + 2 + PY_NTZ, c + 2)).ClearContents
    Next i
    r0 = PY_D0 + 1
    ws.Range(ws.Cells(r0 + 3, c + 1), ws.Cells(r0 + 2 + PY_NQZ, c + 2)).ClearContents
End Sub

Private Sub PyClearDepths(ws As Worksheet, ByVal c As Long)
    Dim i As Long, r0 As Long
    For i = 1 To PY_NC
        r0 = PY_B0 + 1 + (i - 1) * PY_CR
        ws.Cells(r0 + 1, c + 1).ClearContents
    Next i
    For i = 1 To PY_NL
        r0 = PY_C0 + 1 + (i - 1) * PY_LR
        ws.Range(ws.Cells(r0 + 1, c + 1), ws.Cells(r0 + 1, c + 2)).ClearContents
    Next i
End Sub

' typed cells still empty after an import, and typed curves / layers left without points
Private Function PyMissing(ws As Worksheet, ByVal c As Long, ByVal nC As Long, ByVal nL As Long) As String
    Dim f As Variant, i As Long, j As Long, r0 As Long, miss(1 To 4) As Collection, st As Collection, s As String, w As String, nm As Variant
    f = ws.Range(ws.Cells(1, c), ws.Cells(PY_LAST, c + 9)).Formula
    nm = Array(U("Derinlik (m)"), "y_ST (m)", "y_EQ (m)")
    For j = 1 To 3
        Set miss(j) = New Collection
    Next j
    Set st = New Collection
    For i = 1 To PY_NC
        r0 = PY_B0 + 1 + (i - 1) * PY_CR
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
    For i = 1 To PY_NL
        r0 = PY_C0 + 1 + (i - 1) * PY_LR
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
        If Len(f(PY_D0 + 2, j + 1)) = 0 Then s = s & "  Q-z " & nm(j - 1) & vbLf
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

' ============================================================================
'  band builder: PY_SAYFA WriteBand with the KA_ names in block A (keep the rest equal)
' ============================================================================
Private Sub WriteBand(ByVal ws As Worksheet, ByVal c As Long, ByVal g As Long)
    Dim k As Long, r As Long, n As Long, yR As String, pR As String, sx As String, sy As String
    Dim t As Variant, bg1 As Variant
    With ws.Cells(PY_HDR, c)
        .Value = g
        .Font.Bold = True
        .HorizontalAlignment = -4108
        .Interior.Color = RGB(217, 225, 242)
    End With
    ws.Cells(PY_HDR, c + 1).Formula = "=IFERROR(""" & U("Kenar ayak ") & """&KA_SECIM,"""")"
    ws.Cells(PY_HDR, c + 1).Font.Bold = True
    ws.Range(ws.Cells(PY_HDR, c), ws.Cells(PY_HDR, c + 9)).Interior.Color = RGB(217, 225, 242)
    ws.Columns(c).ColumnWidth = 9
    For k = 1 To 9
        ws.Columns(c + k).ColumnWidth = 11
    Next k
    ws.Columns(c + 10).ColumnWidth = 2

    ' block A: group factors (TKDY 7.2.3.4 Eq. 7.1); X = boyuna (along the bridge), Y = enine, as 8'8's X = Boy
    ws.Cells(PY_A0, c).Value = U("Grup etkisi (TKDY 7.2.3.4, Denk. 7.1): \u03B2G = 0.2[(1-\u03B2G1) s - (1-6\u03B2G1)], s >= 6 i\u00E7in 1. X = boyuna (k\u00F6pr\u00FC ekseni), Y = enine. \u00D6n s\u0131ra = en b\u00FCy\u00FCk X / Y (tek y\u00FCk y\u00F6n\u00FC).")
    ws.Cells(PY_A0, c).Font.Bold = True
    Lab ws, PY_A0 + 1, c, "D (m)"
    ws.Cells(PY_A0 + 1, c + 1).Formula = "=IFERROR(N(KA_KAZIK_CAP),"""")"
    Lab ws, PY_A0 + 1, c + 2, "sX (m) boyuna"
    ws.Cells(PY_A0 + 1, c + 3).Formula = "=IFERROR(N(KA_KAZIK_ARALIK_BOYUNA),"""")"
    Lab ws, PY_A0 + 1, c + 4, "sY (m) enine"
    ws.Cells(PY_A0 + 1, c + 5).Formula = "=IFERROR(N(KA_KAZIK_ARALIK_ENINE),"""")"
    Lab ws, PY_A0 + 1, c + 6, "s/D X"
    ws.Cells(PY_A0 + 1, c + 7).Formula = "=IFERROR(" & A(ws, PY_A0 + 1, c + 3) & "/" & A(ws, PY_A0 + 1, c + 1) & ","""")"
    Lab ws, PY_A0 + 1, c + 8, "s/D Y"
    ws.Cells(PY_A0 + 1, c + 9).Formula = "=IFERROR(" & A(ws, PY_A0 + 1, c + 5) & "/" & A(ws, PY_A0 + 1, c + 1) & ","""")"
    t = Array("S\u0131ra 1 (\u00F6n)", "S\u0131ra 2", "S\u0131ra 3", "S\u0131ra 4+")
    bg1 = Array(0.7, 0.45, 0.3, 0.2)
    Lab ws, PY_A0 + 2, c, ""
    Lab ws, PY_A0 + 3, c, "\u03B2G1"
    Lab ws, PY_A0 + 4, c, "\u03B2G X"
    Lab ws, PY_A0 + 5, c, "Pm X"
    Lab ws, PY_A0 + 6, c, "\u03B2G Y"
    Lab ws, PY_A0 + 7, c, "Pm Y"
    sx = A(ws, PY_A0 + 1, c + 7): sy = A(ws, PY_A0 + 1, c + 9)
    For k = 0 To 3
        Lab ws, PY_A0 + 2, c + 1 + k, CStr(t(k))
        ws.Cells(PY_A0 + 3, c + 1 + k).Value = bg1(k)
        ws.Cells(PY_A0 + 4, c + 1 + k).Formula = "=IF(N(" & sx & ")<=0,"""",IF(" & sx & ">=6,1,0.2*((1-" & A(ws, PY_A0 + 3, c + 1 + k) & ")*" & sx & "-(1-6*" & A(ws, PY_A0 + 3, c + 1 + k) & "))))"
        ws.Cells(PY_A0 + 5, c + 1 + k).Formula = "=" & A(ws, PY_A0 + 4, c + 1 + k)
        ws.Cells(PY_A0 + 6, c + 1 + k).Formula = "=IF(N(" & sy & ")<=0,"""",IF(" & sy & ">=6,1,0.2*((1-" & A(ws, PY_A0 + 3, c + 1 + k) & ")*" & sy & "-(1-6*" & A(ws, PY_A0 + 3, c + 1 + k) & "))))"
        ws.Cells(PY_A0 + 7, c + 1 + k).Formula = "=" & A(ws, PY_A0 + 6, c + 1 + k)
    Next k
    ws.Cells(PY_A0 + 8, c).Value = U("Pm X / Pm Y: form\u00FCl = \u03B2G; farkl\u0131 bir de\u011Fer yaz\u0131labilir. Yanal p-y yaylar\u0131na uygulan\u0131r (t-z / Q-z'ye de\u011Fil). Ort.: k\u00F6pr\u00FC genel modelinin penceresinde Pm = Ortalama se\u00E7ilirse t\u00FCm kenar ayak kaz\u0131klar\u0131na bu X / Y de\u011Ferleri uygulan\u0131r (bo\u015Fsa model durur).")
    ws.Range(ws.Cells(PY_A0 + 1, c + 1), ws.Cells(PY_A0 + 1, c + 9)).NumberFormat = "0.000"
    ws.Range(ws.Cells(PY_A0 + 3, c + 1), ws.Cells(PY_A0 + 7, c + 4)).NumberFormat = "0.000"
    Typed ws.Range(ws.Cells(PY_A0 + 5, c + 1), ws.Cells(PY_A0 + 5, c + 4))
    Typed ws.Range(ws.Cells(PY_A0 + 7, c + 1), ws.Cells(PY_A0 + 7, c + 4))
    Box ws.Range(ws.Cells(PY_A0 + 1, c), ws.Cells(PY_A0 + 1, c + 9))
    Box ws.Range(ws.Cells(PY_A0 + 2, c), ws.Cells(PY_A0 + 7, c + 4))
    Lab ws, PY_A0 + 2, c + PY_PMAVG, "Ort."
    Box ws.Cells(PY_A0 + 2, c + PY_PMAVG)
    For r = PY_A0 + 5 To PY_A0 + 7 Step 2
        ws.Cells(r, c + PY_PMAVG).NumberFormat = "0.000"
        Typed ws.Cells(r, c + PY_PMAVG)
        Box ws.Cells(r, c + PY_PMAVG)
    Next r

    ' block B: p-y curves (static)
    ws.Cells(PY_B0, c).Value = U("p-y e\u011Frileri (statik). Derinlik temel alt\u0131ndan (kaz\u0131k ba\u015F\u0131); y m, p kN/m; k = p(y) / y kN/m\u00B2 (kaz\u0131k boyu ba\u015F\u0131na).")
    ws.Cells(PY_B0, c).Font.Bold = True
    For n = 1 To PY_NC
        r = PY_B0 + 1 + (n - 1) * PY_CR
        t = Array("E\u011Fri", "Derinlik (m)", "y_ST (m)", "y_EQ (m)", "p(y_ST) (kN/m)", "p(y_EQ) (kN/m)", "k_ST (kN/m\u00B2)", "k_EQ (kN/m\u00B2)", "Not")
        For k = 0 To 8
            Lab ws, r, c + k, CStr(t(k))
        Next k
        ws.Cells(r + 1, c).Value = n
        yR = Rg(ws, r + 3, c + 1, r + 2 + PY_NPT): pR = Rg(ws, r + 3, c + 2, r + 2 + PY_NPT)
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
        ws.Range(ws.Cells(r + 3, c + 1), ws.Cells(r + 2 + PY_NPT, c + 1)).NumberFormat = "0.00000"
        ws.Range(ws.Cells(r + 3, c + 2), ws.Cells(r + 2 + PY_NPT, c + 2)).NumberFormat = "0.000"
        Typed ws.Range(ws.Cells(r + 1, c + 1), ws.Cells(r + 1, c + 3))
        Typed ws.Range(ws.Cells(r + 3, c + 1), ws.Cells(r + 2 + PY_NPT, c + 2))
        Box ws.Range(ws.Cells(r, c), ws.Cells(r + 1, c + 8))
        Box ws.Range(ws.Cells(r + 2, c + 1), ws.Cells(r + 2 + PY_NPT, c + 2))
    Next n

    ' block C: t-z layers
    ws.Cells(PY_C0, c).Value = U("t-z tabakalar\u0131. \u00DCst / Alt temel alt\u0131ndan (m); z m, t kN/m (kaz\u0131k boyu ba\u015F\u0131na); kz = t(z) / z kN/m\u00B2.")
    ws.Cells(PY_C0, c).Font.Bold = True
    For n = 1 To PY_NL
        r = PY_C0 + 1 + (n - 1) * PY_LR
        t = Array("Tabaka", "\u00DCst (m)", "Alt (m)", "z_ST (m)", "z_EQ (m)", "t(z_ST) (kN/m)", "t(z_EQ) (kN/m)", "kz_ST (kN/m\u00B2)", "kz_EQ (kN/m\u00B2)", "Not")
        For k = 0 To 9
            Lab ws, r, c + k, CStr(t(k))
        Next k
        ws.Cells(r + 1, c).Value = n
        yR = Rg(ws, r + 3, c + 1, r + 2 + PY_NTZ): pR = Rg(ws, r + 3, c + 2, r + 2 + PY_NTZ)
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
        ws.Range(ws.Cells(r + 3, c + 1), ws.Cells(r + 2 + PY_NTZ, c + 1)).NumberFormat = "0.00000"
        ws.Range(ws.Cells(r + 3, c + 2), ws.Cells(r + 2 + PY_NTZ, c + 2)).NumberFormat = "0.000"
        Typed ws.Range(ws.Cells(r + 1, c + 1), ws.Cells(r + 1, c + 4))
        Typed ws.Range(ws.Cells(r + 3, c + 1), ws.Cells(r + 2 + PY_NTZ, c + 2))
        Box ws.Range(ws.Cells(r, c), ws.Cells(r + 1, c + 9))
        Box ws.Range(ws.Cells(r + 2, c + 1), ws.Cells(r + 2 + PY_NTZ, c + 2))
    Next n

    ' block D: Q-z at the tip
    ws.Cells(PY_D0, c).Value = U("Q-z (kaz\u0131k ucu). z m, Q kN; K = Q(z) / z kN/m.")
    ws.Cells(PY_D0, c).Font.Bold = True
    r = PY_D0 + 1
    t = Array("", "z_ST (m)", "z_EQ (m)", "Q(z_ST) (kN)", "Q(z_EQ) (kN)", "K_ST (kN/m)", "K_EQ (kN/m)", "Not")
    For k = 0 To 7
        Lab ws, r, c + k, CStr(t(k))
    Next k
    ws.Cells(r + 1, c).Value = U("U\u00E7")
    yR = Rg(ws, r + 3, c + 1, r + 2 + PY_NQZ): pR = Rg(ws, r + 3, c + 2, r + 2 + PY_NQZ)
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
    ws.Range(ws.Cells(r + 3, c + 1), ws.Cells(r + 2 + PY_NQZ, c + 1)).NumberFormat = "0.00000"
    ws.Range(ws.Cells(r + 3, c + 2), ws.Cells(r + 2 + PY_NQZ, c + 2)).NumberFormat = "0.0"
    Typed ws.Range(ws.Cells(r + 1, c + 1), ws.Cells(r + 1, c + 2))
    Typed ws.Range(ws.Cells(r + 3, c + 1), ws.Cells(r + 2 + PY_NQZ, c + 2))
    Box ws.Range(ws.Cells(r, c), ws.Cells(r + 1, c + 7))
    Box ws.Range(ws.Cells(r + 2, c + 1), ws.Cells(r + 2 + PY_NQZ, c + 2))
End Sub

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

' ============================================================================
'  small helpers
' ============================================================================
Private Function PyIsNum(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbLong, vbInteger, vbCurrency, vbSingle: PyIsNum = True
    End Select
End Function

Private Function WbName(wb As Workbook, ByVal nm As String) As Name
    Dim n As Name
    For Each n In wb.Names
        If StrComp(n.Name, nm, vbTextCompare) = 0 Then
            If TypeOf n.Parent Is Workbook Then Set WbName = n: Exit Function
        End If
    Next n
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

' The macro window (module PANEL) is optional: without it, a plain message box.
Private Sub ShowMsg(ByVal msg As String, ByVal icon As Long)
    If scripted Then Exit Sub
    On Error Resume Next
    Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PANEL.UiMsg", msg, icon, MSG_TITLE
    If Err.Number <> 0 Then
        Err.Clear
        MsgBox msg, icon, MSG_TITLE
    End If
End Sub

Private Function Ask(ByVal msg As String) As Long
    Dim r As Variant
    If scripted Then Ask = vbYes: Exit Function
    On Error Resume Next
    r = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PANEL.UiMsg", msg, vbYesNo + vbExclamation + vbDefaultButton2, MSG_TITLE)
    If Err.Number <> 0 Then
        Err.Clear
        r = MsgBox(msg, vbYesNo + vbExclamation + vbDefaultButton2, MSG_TITLE)
    End If
    Ask = CLng(r)
End Function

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
