Attribute VB_Name = "TDTH_OKU"
Option Explicit
' ============================================================================
'  TDTH_OKU - AFAD seismic hazard map (TDTH) values at a coordinate.
'  Grid: the very hidden sheet TDTH_VERI (name M_TDTH_VERI), AFAD's 0.1 degree grid from
'  docs/TDTH_PARAMETRE_VERILERI.xlsx (installed once by tools/tdth/TDTH_KUR.bas). Columns:
'  Boylam, Enlem, PGA 2/10/50/68 %, SS 2/10/50/68 %, S1 2/10/50/68 %, PGV 2/10/50/68 %
'  (PGV put in the same order as the others by the installer; the source has it reversed).
'  Levels: DD1 = 2 %, DD2 = 10 %, DD3 = 50 %, DD4 = 68 % in 50 years.
'  Method (owner 2026-12-03): bicubic convolution (Keys, a = -0.5) on the 4 x 4 grid nodes
'  around the point. Measured against 42 AFAD reports at 14 points and the current bridge:
'  -0.5..+0.8 % of AFAD (AFAD's own app uses denser data, so no method on this grid is exact).
'  When one of the 16 nodes is missing (coast, border) the 4 nodes of the cell are used
'  bilinearly and the log says so; a missing cell corner stops.
'  DD2a (Ss, S1 only) = TBDY Eq. 2A.5 from DD2 and DD3 as the SPECTRUM sheet does;
'  SDS = Fs Ss, SD1 = F1 S1 with Fs / F1 read from the SPECTRUM tables (M_TDTH_FS, M_TDTH_F1)
'  for the soil class G_ZEMIN_SINIFI.
'  Window (owner 2026-12-03, layout D): its own form frmTdth, built in code like PANEL builds
'  its forms (emptied and reused, never removed and added again: error 75), version on line 1.
'  Enlem / Boylam boxes (filled from G_KOORDINAT when the window opens), INPUT'tan al, Hesapla,
'  a grid DD1 / DD2 / DD2a / DD3 / DD4 x Ss, S1, PGA, PGV, SDS, SD1, a line with the INPUT
'  values and the difference, INPUT'a yaz and Kapat.
'  Typed coordinate (not equal to G_KOORDINAT): check only, INPUT'a yaz stays off (owner: check
'  any coordinate without touching INPUT). Coordinate = G_KOORDINAT: INPUT'a yaz asks with
'  old -> new before Ss, S1, PGA of DD1-DD3 (3 decimals, as AFAD prints) are written into
'  G_DEPREM_TDTH. G_KOORDINAT is never written. Editing a box turns INPUT'a yaz off until Hesapla.
'  Button macro: TDTH_AC (window row 'TDTH deprem parametreleri', or Alt+F8).
'  Scripted form test: TDTH_FORMTEST lat, lon, reportFile, doWrite (no Show: the form is built
'  twice, loaded, filled, read back; lat = lon = 0 = INPUT'tan al; doWrite = INPUT'a yaz, Yes).
'  Picture test: TDTH_SHOWTEST lat, lon opens the window modeless for a screenshot.
'  Scripted: TDTH_RUN lat, lon, reportFile, writeIt[, level] (no boxes; lat = 0 and lon = 0
'  = INPUT mode, writeIt = write without asking; any other coordinate = check only, never
'  writes; level 0 = all, 1..4 = DD1..DD4, 5 = DD2a).
' ============================================================================

Private Const SCRIPT_ID As String = "tdth-coordinate"
Private Const SCRIPT_VERSION As String = "2026-12-03d"
Private Const SCRIPT_CHANGELOG As String = "New: AFAD TDTH values (Ss, S1, PGA, PGV of DD1-DD4, DD2a, SDS, SD1) at a coordinate from the hidden 0.1 degree grid sheet TDTH_VERI by bicubic interpolation, in its own window (Enlem / Boylam, INPUT'tan al, Hesapla, results grid, INPUT values and difference, INPUT'a yaz, Kapat); a typed coordinate is check only, INPUT'a yaz asks before writing G_DEPREM_TDTH"
Private Const SCRIPT_NEEDS As String = "midas-core"   ' UPDATE adds this module when the workbook lacks it
' macro-window row(s) of this module (PANEL reads them): order|group|title|macro|sheet|text|fields[|modules]
'@TOOL 15|Girdiler|TDTH deprem parametreleri|TDTH_OKU.TDTH_AC||Kendi penceresini a\u00E7ar: Enlem / Boylam yaz\u0131n, Hesapla'ya bas\u0131n; AFAD TDTH de\u011Ferleri (Ss, S1, PGA, PGV; DD1-DD4, DD2a, SDS, SD1) gizli 0.1 derece grid sayfas\u0131ndan (TDTH_VERI) bik\u00FCbik enterpolasyonla bulunur. Elle yaz\u0131lan koordinat yaln\u0131z kontrol edilir, INPUT de\u011Fi\u015Fmez. Koordinat INPUT'takiyle (G_KOORDINAT) ayn\u0131ysa INPUT'taki de\u011Ferlerle fark g\u00F6sterilir ve INPUT'a yaz, eski / yeni de\u011Ferleri g\u00F6sterip G_DEPREM_TDTH'ye yazmay\u0131 sorar. AFAD raporu ile fark yakla\u015F\u0131k %1'in alt\u0131ndad\u0131r.|

Private Const MSG_TITLE As String = "TDTH_OKU"
Private Const DATA_SHEET As String = "TDTH_VERI"
Private Const STEP As Double = 0.1          ' grid spacing (degrees)
Private Const ORIGIN As Double = 0.05       ' grid nodes at x.x5
Private Const KEYS_A As Double = -0.5

' own window (layout D)
Private Const F_TDTH As String = "frmTdth"
Private Const TFORM_VERSION As String = "2026-12-03c"
Private Const FW As Double = 548            ' form width (pt)
Private Const FH As Double = 452            ' form inside height (pt)
Private Const C_BACK As Long = 16777215     ' RGB(255, 255, 255)   colours as PANEL 2026-11-30b
Private Const C_LINE As Long = 15393500     ' RGB(220, 226, 234)
Private Const C_DARK As Long = 5059095      ' RGB(23, 50, 77)
Private Const C_TEXT As Long = 3945517      ' RGB(45, 52, 60)
Private Const C_MUTED As Long = 9470067     ' RGB(115, 128, 144)
Private Const C_ACC As Long = 10841885      ' RGB(29, 111, 165)
Private Const C_PILL As Long = 15788258     ' RGB(226, 232, 240)
Private Const C_STRIPE As Long = 16513269   ' RGB(245, 248, 251)
Private Const C_GREEN As Long = 5081622     ' RGB(22, 138, 77)
Private Const C_AMBER As Long = 23464
Private Const C_RED As Long = 2039992
Private Const C_AMBERBG As Long = 14808574  ' RGB(254, 245, 225)
Private Const C_BLUEBG As Long = 16445668   ' RGB(228, 240, 250)
Private Const C_REDBG As Long = 15395325    ' RGB(253, 233, 234)
Private Const GX As Double = 16             ' grid left
Private Const GY As Double = 150            ' grid top
Private Const GRH As Double = 22            ' grid row height
Private Const GC0 As Double = 58            ' width of the level column
Private Const GCW As Double = 77            ' width of a value column

Private grid As Object        ' key -> row of dat
Private dat As Variant        ' data block incl. header row
Private scripted As Boolean
Private usedBilinear As Boolean
Private fm As Object          ' the open TDTH window
Private filling As Boolean    ' boxes being filled by code (no Change reaction)
Private fNew(1 To 3, 1 To 3) As Double   ' last result for G_DEPREM_TDTH (DD1..DD3 x Ss, S1, PGA)
Private fCanWrite As Boolean
Private testYes As Boolean    ' TDTH_FORMTEST: answer Yes without a box

' ---------------------------------------------------------------------------
'  Entries
' ---------------------------------------------------------------------------
Public Sub TDTH_AC()
    On Error GoTo Fail
    scripted = False
    testYes = False
    LoadGrid ThisWorkbook
    OpenForm
    FromInput
    fm.Show vbModal
    CloseForm
    Exit Sub
Fail:
    CloseForm
    UiMsg "TDTH_OKU: " & Err.Description, vbExclamation, MSG_TITLE
End Sub

' scripted test of the window, never shown: builds the form twice (the second build empties and
' reuses it), loads it, fills it like the window does and writes what it shows to reportFile
Public Sub TDTH_FORMTEST(ByVal lat As Double, ByVal lon As Double, ByVal reportFile As String, ByVal doWrite As Boolean)
    Dim s As String, r As Long, c As Long, ln As String
    On Error GoTo Fail
    scripted = True
    testYes = True
    LoadGrid ThisWorkbook
    BuildForm
    BuildForm
    OpenForm
    If lat = 0 And lon = 0 Then
        FromInput
    Else
        SetBoxes lat, lon
        TdthEvCalc
    End If
    If doWrite Then TdthEvWrite
    s = "OK" & vbCrLf & "FORM " & FormVersion(F_TDTH) & vbCrLf
    s = s & "BOXES " & fm.Controls("txtLat").Text & " " & fm.Controls("txtLon").Text & vbCrLf
    For r = 0 To 5
        ln = "GRID"
        For c = 0 To 6
            ln = ln & " | " & fm.Controls("g" & r & "_" & c).Caption
        Next c
        s = s & ln & vbCrLf
    Next r
    s = s & "MODE " & Replace(fm.Controls("lblMode").Caption, vbLf, " / ") & vbCrLf
    s = s & "INP " & Replace(fm.Controls("lblInp").Caption, vbLf, " / ") & vbCrLf
    s = s & "WRITE_ENABLED " & fm.Controls("cmdWrite").Enabled & vbCrLf
    TdthEvEdit
    s = s & "AFTER_EDIT_WRITE_ENABLED " & fm.Controls("cmdWrite").Enabled & vbCrLf
    s = s & "AFTER_EDIT_MODE " & Replace(fm.Controls("lblMode").Caption, vbLf, " / ") & vbCrLf
    CloseForm
    WriteReport reportFile, s
    testYes = False
    Exit Sub
Fail:
    CloseForm
    testYes = False
    WriteReport reportFile, "FAIL: " & Err.Description
End Sub

' picture test: opens the window without waiting (modeless), filled from INPUT (lat = lon = 0)
' or from the coordinate given, so a script can take a screenshot of it
Public Sub TDTH_SHOWTEST(ByVal lat As Double, ByVal lon As Double)
    scripted = False
    testYes = False
    LoadGrid ThisWorkbook
    OpenForm
    If lat = 0 And lon = 0 Then
        FromInput
    Else
        SetBoxes lat, lon
        TdthEvCalc
    End If
    fm.Show vbModeless
End Sub

' ---------------------------------------------------------------------------
'  Window events (called from the code of frmTdth)
' ---------------------------------------------------------------------------
Public Sub TdthEvCalc()
    Dim lat As Double, lon As Double
    If fm Is Nothing Then Exit Sub
    If Not ParseDeg(fm.Controls("txtLat").Text, lat) Or Not ParseDeg(fm.Controls("txtLon").Text, lon) Then
        ClearGrid
        SetMode U("Enlem ve Boylam'\u0131 ondal\u0131k derece olarak yaz\u0131n (\u00F6rnek 39.925 ve 32.866)."), C_RED, C_REDBG
        Exit Sub
    End If
    Calc lat, lon
End Sub

Public Sub TdthEvInput()
    If fm Is Nothing Then Exit Sub
    FromInput
End Sub

Public Sub TdthEvEdit()
    If fm Is Nothing Or filling Then Exit Sub
    fCanWrite = False
    fm.Controls("cmdWrite").Enabled = False
    SetMode U("Koordinat de\u011Fi\u015Fti: Hesapla'ya bas\u0131n."), C_AMBER, C_AMBERBG
End Sub

Public Sub TdthEvWrite()
    Dim wb As Workbook, rng As Range, cur As Variant, q As String, r As Long, ans As Long
    On Error GoTo Fail
    If fm Is Nothing Or Not fCanWrite Then Exit Sub
    Set wb = ThisWorkbook
    Set rng = NmRange(wb, "G_DEPREM_TDTH")
    cur = rng.Value
    For r = 1 To 3
        q = q & "DD" & r & ":  Ss " & OldNew(cur(r, 1), fNew(r, 1)) & "   S1 " & OldNew(cur(r, 2), fNew(r, 2)) & "   PGA " & OldNew(cur(r, 3), fNew(r, 3)) & vbCrLf
    Next r
    If testYes Then
        ans = vbYes
    Else
        ans = UiMsg(U("G_DEPREM_TDTH (INPUT) yaz\u0131ls\u0131n m\u0131? (eski -> yeni)") & vbCrLf & vbCrLf & q & vbCrLf & _
                    U("SPECTRUM (SDS, SD1) ve De\u011Ferleri \u00E7a\u011F\u0131r ile di\u011Fer dosyalar bunlar\u0131 izler."), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE)
    End If
    If ans <> vbYes Then Exit Sub
    WriteValues rng, fNew
    TdthEvCalc
    SetMode U("Yaz\u0131ld\u0131: G_DEPREM_TDTH. SPECTRUM ve SDS / SD1 g\u00FCncellendi."), C_GREEN, C_BLUEBG
    Exit Sub
Fail:
    SetMode "TDTH_OKU: " & Err.Description, C_RED, C_REDBG
End Sub

' ---------------------------------------------------------------------------
'  Window: fill
' ---------------------------------------------------------------------------
Private Sub FromInput()
    Dim lat As Double, lon As Double
    ReadCoordinate ThisWorkbook, lat, lon
    SetBoxes lat, lon
    If lat = 0 Or lon = 0 Then
        ClearGrid
        SetMode U("INPUT'ta koordinat yok (G_KOORDINAT bo\u015F): Enlem ve Boylam yaz\u0131p Hesapla'ya bas\u0131n."), C_AMBER, C_AMBERBG
        Exit Sub
    End If
    Calc lat, lon
End Sub

Private Sub SetBoxes(ByVal lat As Double, ByVal lon As Double)
    filling = True
    fm.Controls("txtLat").Text = IIf(lat = 0, "", Str6(lat))
    fm.Controls("txtLon").Text = IIf(lon = 0, "", Str6(lon))
    filling = False
End Sub

Private Sub Calc(ByVal lat As Double, ByVal lon As Double)
    Dim wb As Workbook, val4(1 To 4, 1 To 4) As Double, ss2a As Double, s12a As Double, soil As String
    Dim lv As Long, row As Long, sds As Double, sd1 As Double, ok As Boolean
    Dim rng As Range, cur As Variant, r As Long, c As Long, changed As Boolean, t As String
    Dim curLat As Double, curLon As Double, isInput As Boolean
    On Error GoTo Bad
    Set wb = ThisWorkbook
    fCanWrite = False
    fm.Controls("cmdWrite").Enabled = False
    Compute lat, lon, val4, ss2a, s12a
    soil = UCase$(Trim$(CStr(NmRange(wb, "G_ZEMIN_SINIFI").Cells(1, 1).Value)))
    fm.Controls("lblSub").Caption = U("AFAD 0.1 derece grid, bik\u00FCbik enterpolasyon  \u00B7  zemin ") & soil
    ' rows 1..5 = DD1, DD2, DD2a, DD3, DD4
    For lv = 1 To 4
        row = Choose(lv, 1, 2, 4, 5)
        SetCell row, 1, F3(val4(lv, 2)): SetCell row, 2, F3(val4(lv, 3))
        SetCell row, 3, F3(val4(lv, 1)): SetCell row, 4, F3(val4(lv, 4))
        ok = SdPair(wb, soil, Round(val4(lv, 2), 3), Round(val4(lv, 3), 3), sds, sd1)
        SetCell row, 5, IIf(ok, F3(sds), "-"): SetCell row, 6, IIf(ok, F3(sd1), "-")
    Next lv
    SetCell 3, 1, F3(ss2a): SetCell 3, 2, F3(s12a): SetCell 3, 3, "-": SetCell 3, 4, "-"
    ok = SdPair(wb, soil, ss2a, s12a, sds, sd1)
    SetCell 3, 5, IIf(ok, F3(sds), "-"): SetCell 3, 6, IIf(ok, F3(sd1), "-")

    ReadCoordinate wb, curLat, curLon
    isInput = (Abs(curLat - lat) < 0.0000005 And Abs(curLon - lon) < 0.0000005)
    If Not isInput Then
        fm.Controls("lblInp").Caption = U("Elle yaz\u0131lan koordinat: yaln\u0131z kontrol, INPUT'a yaz\u0131lmaz.") & vbLf & _
            U("INPUT koordinat\u0131 (G_KOORDINAT): Enlem ") & Str6(curLat) & ", Boylam " & Str6(curLon)
        t = U("Elle yaz\u0131lan koordinat  \u00B7  yaln\u0131z kontrol, INPUT de\u011Fi\u015Fmez")
        If usedBilinear Then t = t & vbLf & U("Grid kenar\u0131: 4 x 4 nokta yok, bilineer enterpolasyon kullan\u0131ld\u0131.")
        SetMode t, C_AMBER, C_AMBERBG
        Exit Sub
    End If

    Set rng = NmRange(wb, "G_DEPREM_TDTH")
    If rng.Rows.Count <> 3 Or rng.Columns.Count <> 3 Then Err.Raise vbObjectError + 1, , "G_DEPREM_TDTH is not 3 x 3 (" & rng.Address(False, False) & ")."
    CheckLabels rng
    cur = rng.Value
    t = U("INPUT'ta (G_DEPREM_TDTH)   Ss / S1 / PGA   \u00B7   fark")
    For r = 1 To 3
        fNew(r, 1) = Round(val4(r, 2), 3): fNew(r, 2) = Round(val4(r, 3), 3): fNew(r, 3) = Round(val4(r, 1), 3)
        For c = 1 To 3
            If Not IsNumeric(cur(r, c)) Or IsEmpty(cur(r, c)) Then
                changed = True
            ElseIf Abs(CDbl(cur(r, c)) - fNew(r, c)) > 0.0000001 Then
                changed = True
            End If
        Next c
        t = t & vbLf & "DD" & r & ":   " & OldV(cur(r, 1)) & " / " & OldV(cur(r, 2)) & " / " & OldV(cur(r, 3)) & _
            "     " & Pct(cur(r, 1), fNew(r, 1)) & " / " & Pct(cur(r, 2), fNew(r, 2)) & " / " & Pct(cur(r, 3), fNew(r, 3))
    Next r
    fm.Controls("lblInp").Caption = t
    fCanWrite = changed
    fm.Controls("cmdWrite").Enabled = changed
    t = U("INPUT koordinat\u0131 (G_KOORDINAT)")
    If Not changed Then t = t & U("  \u00B7  INPUT'taki de\u011Ferler bunlarla ayn\u0131")
    If usedBilinear Then t = t & vbLf & U("Grid kenar\u0131: 4 x 4 nokta yok, bilineer enterpolasyon kullan\u0131ld\u0131.")
    SetMode t, C_ACC, C_BLUEBG
    Exit Sub
Bad:
    ClearGrid
    SetMode "TDTH_OKU: " & Err.Description, C_RED, C_REDBG
End Sub

Private Sub SetCell(ByVal r As Long, ByVal c As Long, ByVal txt As String)
    fm.Controls("g" & r & "_" & c).Caption = txt
End Sub

Private Sub ClearGrid()
    Dim r As Long, c As Long
    fCanWrite = False
    fm.Controls("cmdWrite").Enabled = False
    For r = 1 To 5
        For c = 1 To 6
            SetCell r, c, ""
        Next c
    Next r
    fm.Controls("lblInp").Caption = ""
End Sub

Private Sub SetMode(ByVal txt As String, ByVal fore As Long, ByVal back As Long)
    With fm.Controls("lblMode")
        .Caption = txt
        .ForeColor = fore
        .BackColor = back
    End With
End Sub

' decimal degrees with a dot or a comma
Private Function ParseDeg(ByVal s As String, ByRef v As Double) As Boolean
    Dim t As String, i As Long, ch As String, dots As Long
    t = Replace(Trim$(s), ",", ".")
    If Len(t) = 0 Then Exit Function
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch = "." Then
            dots = dots + 1
        ElseIf ch < "0" Or ch > "9" Then
            Exit Function
        End If
    Next i
    If dots > 1 Then Exit Function
    v = Val(t)
    ParseDeg = (v > 0)
End Function

Private Function OldV(ByVal v As Variant) As String
    If IsNumeric(v) And Not IsEmpty(v) Then OldV = F3(CDbl(v)) Else OldV = U("(bo\u015F)")
End Function

' ---------------------------------------------------------------------------
'  Window: build, open, close
' ---------------------------------------------------------------------------
Private Sub OpenForm()
    If FormVersion(F_TDTH) <> TFORM_VERSION Then BuildForm
    Set fm = VBA.UserForms.Add(F_TDTH)
    fm.Caption = U("TDTH deprem parametreleri")
    fm.Controls("lblTitle").Caption = U("TDTH deprem parametreleri")
    fm.Controls("lblSub").Caption = U("AFAD 0.1 derece grid, bik\u00FCbik enterpolasyon")
    fm.Controls("lblVer").Caption = "v" & SCRIPT_VERSION
    fm.Controls("lblLat").Caption = U("Enlem (derece)")
    fm.Controls("lblLon").Caption = U("Boylam (derece)")
    fm.Controls("cmdInput").Caption = U("INPUT'tan al")
    fm.Controls("cmdCalc").Caption = U("Hesapla")
    fm.Controls("cmdWrite").Caption = U("INPUT'a yaz")
    fm.Controls("cmdClose").Caption = U("Kapat")
    fm.Controls("lblNote").Caption = U("DD1 %2, DD2 %10, DD3 %50, DD4 %68 (50 y\u0131lda a\u015F\u0131lma). DD2a: TBDY Denk. 2A.5 (SPECTRUM gibi), PGA / PGV yok. ") & _
        U("SDS / SD1: SPECTRUM'daki Fs / F1 tablolar\u0131. AFAD raporu ile fark yakla\u015F\u0131k %1'in alt\u0131nda.")
    HeadCells
    fm.Controls("cmdWrite").Enabled = False
End Sub

Private Sub HeadCells()
    Dim hd As Variant, lvN As Variant, c As Long, r As Long
    hd = Array("", "Ss", "S" & "1", "PGA", "PGV", "SDS", "SD" & "1")
    lvN = Array("", "DD" & 1, "DD" & 2, "DD" & "2a", "DD" & 3, "DD" & 4)
    For c = 0 To 6: SetCell 0, c, CStr(hd(c)): Next c
    For r = 1 To 5: SetCell r, 0, CStr(lvN(r)): Next r
End Sub

Private Sub CloseForm()
    On Error Resume Next
    If Not fm Is Nothing Then Unload fm
    Set fm = Nothing
End Sub

Private Function FormVersion(ByVal nm As String) As String
    Dim c As Object
    On Error Resume Next
    Set c = ThisWorkbook.VBProject.VBComponents(nm)
    If Not c Is Nothing Then FormVersion = Mid$(c.CodeModule.Lines(1, 1), 3)
End Function

Private Function Ctl(d As Object, ByVal typ As String, ByVal nm As String, ByVal l As Double, ByVal t As Double, ByVal w As Double, ByVal h As Double) As Object
    Set Ctl = d.Controls.Add("Forms." & typ & ".1", nm, True)
    Ctl.Left = l: Ctl.Top = t: Ctl.Width = w: Ctl.Height = h
    On Error Resume Next
    Ctl.Font.Name = "Segoe UI"
    Ctl.Font.Size = 10
End Function

' the form to build into: a form that is there is emptied (controls and code) and reused, because
' removing a form and adding one of the same name in one Excel session fails with error 75 (PANEL)
Private Function PrepForm(ByVal nm As String, ByVal w As Double, ByVal h As Double) As Object
    Dim c As Object, d As Object, x As Object, n As Long, guard As Long
    On Error Resume Next
    Set c = ThisWorkbook.VBProject.VBComponents(nm)
    On Error GoTo 0
    If c Is Nothing Then
        Set c = ThisWorkbook.VBProject.VBComponents.Add(3)
        c.Name = nm
    Else
        Set d = c.Designer
        Do While d.Controls.Count > 0
            n = d.Controls.Count
            Set x = d.Controls(0)
            On Error Resume Next
            d.Controls.Remove x.Name
            If d.Controls.Count = n Then x.Parent.Controls.Remove x.Name
            On Error GoTo 0
            guard = guard + 1
            If d.Controls.Count = n Or guard > 5000 Then Err.Raise 514, , "The form " & nm & " could not be emptied"
        Loop
        If c.CodeModule.CountOfLines > 0 Then c.CodeModule.DeleteLines 1, c.CodeModule.CountOfLines
    End If
    c.Properties("Width") = w
    c.Properties("Height") = h
    c.Properties("BackColor") = C_BACK
    c.Properties("ShowModal") = True
    Set PrepForm = c
End Function

Private Sub BuildForm()
    Dim c As Object, d As Object, x As Object, s As String, r As Long, k As Long, l As Double, w As Double
    Set c = PrepForm(F_TDTH, FW, FH + 24)
    Set d = c.Designer
    ' header: title, subtitle, version pill, hairline
    Set x = Ctl(d, "Label", "lblTitle", 16, 8, 380, 22)
    x.BackStyle = 0: x.ForeColor = C_DARK: x.Font.Bold = True: x.Font.Size = 14
    Set x = Ctl(d, "Label", "lblSub", 16, 30, 400, 15)
    x.BackStyle = 0: x.ForeColor = C_MUTED: x.Font.Size = 9.5
    Set x = Ctl(d, "Label", "lblVerBack", FW - 122, 14, 104, 20)
    x.BackColor = C_PILL: x.Caption = ""
    Set x = Ctl(d, "Label", "lblVer", FW - 122, 17, 104, 15)
    x.BackStyle = 0: x.ForeColor = C_TEXT: x.Font.Size = 9: x.TextAlign = 2
    Set x = Ctl(d, "Label", "lblHeadLine", 0, 52, FW, 1)
    x.BackColor = C_LINE: x.Caption = ""
    ' coordinate boxes and buttons
    Set x = Ctl(d, "Label", "lblLat", 16, 62, 150, 15)
    x.BackStyle = 0: x.ForeColor = C_MUTED: x.Font.Size = 9.5
    Set x = Ctl(d, "TextBox", "txtLat", 16, 78, 150, 24)
    x.BorderStyle = 1: x.BorderColor = C_LINE: x.SpecialEffect = 0: x.Font.Size = 11
    Set x = Ctl(d, "Label", "lblLon", 176, 62, 150, 15)
    x.BackStyle = 0: x.ForeColor = C_MUTED: x.Font.Size = 9.5
    Set x = Ctl(d, "TextBox", "txtLon", 176, 78, 150, 24)
    x.BorderStyle = 1: x.BorderColor = C_LINE: x.SpecialEffect = 0: x.Font.Size = 11
    Set x = Ctl(d, "CommandButton", "cmdInput", 338, 77, 96, 26)
    x.BackColor = C_BACK: x.ForeColor = C_TEXT: x.Font.Size = 9.5
    Set x = Ctl(d, "CommandButton", "cmdCalc", 440, 77, 92, 26)
    x.BackColor = C_ACC: x.ForeColor = C_BACK: x.Font.Bold = True: x.Font.Size = 10.5: x.Default = True
    ' mode line
    Set x = Ctl(d, "Label", "lblMode", 16, 112, FW - 32, 30)
    x.BackColor = C_BLUEBG: x.ForeColor = C_ACC: x.Font.Size = 9.5: x.WordWrap = True: x.Caption = ""
    ' results grid: g<row>_<col>, row 0 = heading, col 0 = level
    For r = 0 To 5
        For k = 0 To 6
            If k = 0 Then l = GX: w = GC0 Else l = GX + GC0 + (k - 1) * GCW: w = GCW
            Set x = Ctl(d, "Label", "g" & r & "_" & k, l, GY + r * GRH, w, GRH)
            x.Caption = "": x.WordWrap = False
            x.BorderStyle = 1: x.BorderColor = C_LINE
            If r = 0 Then
                x.BackColor = C_PILL: x.Font.Bold = True: x.ForeColor = C_TEXT: x.TextAlign = IIf(k = 0, 1, 3)
            Else
                x.BackColor = IIf(r Mod 2 = 0, C_STRIPE, C_BACK): x.ForeColor = C_TEXT
                x.TextAlign = IIf(k = 0, 1, 3)
                If k = 0 Then x.Font.Bold = True
                If k > 0 Then x.Font.Name = "Consolas": x.Font.Size = 10.5
            End If
        Next k
    Next r
    ' INPUT values and difference, note
    Set x = Ctl(d, "Label", "lblInp", 16, GY + 6 * GRH + 10, FW - 32, 64)
    x.BackStyle = 0: x.ForeColor = C_TEXT: x.Font.Name = "Consolas": x.Font.Size = 9.5: x.WordWrap = True: x.Caption = ""
    Set x = Ctl(d, "Label", "lblNote", 16, GY + 6 * GRH + 78, FW - 32, 40)
    x.BackStyle = 0: x.ForeColor = C_MUTED: x.Font.Size = 8.5: x.WordWrap = True: x.Caption = ""
    ' footer
    Set x = Ctl(d, "Label", "lblFootLine", 0, FH - 46, FW, 1)
    x.BackColor = C_LINE: x.Caption = ""
    Set x = Ctl(d, "CommandButton", "cmdWrite", FW - 222, FH - 36, 108, 28)
    x.BackColor = C_BACK: x.ForeColor = C_TEXT: x.Font.Size = 10
    Set x = Ctl(d, "CommandButton", "cmdClose", FW - 108, FH - 36, 92, 28)
    x.BackColor = C_BACK: x.ForeColor = C_TEXT: x.Font.Size = 10: x.Cancel = True
    d.Controls("txtLat").TabIndex = 0
    d.Controls("txtLon").TabIndex = 1
    d.Controls("cmdCalc").TabIndex = 2

    s = "' " & TFORM_VERSION & vbCrLf & _
        "Private Sub cmdCalc_Click(): TDTH_OKU.TdthEvCalc: End Sub" & vbCrLf & _
        "Private Sub cmdInput_Click(): TDTH_OKU.TdthEvInput: End Sub" & vbCrLf & _
        "Private Sub cmdWrite_Click(): TDTH_OKU.TdthEvWrite: End Sub" & vbCrLf & _
        "Private Sub cmdClose_Click(): Me.Hide: End Sub" & vbCrLf & _
        "Private Sub txtLat_Change(): TDTH_OKU.TdthEvEdit: End Sub" & vbCrLf & _
        "Private Sub txtLon_Change(): TDTH_OKU.TdthEvEdit: End Sub" & vbCrLf & _
        "Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)" & vbCrLf & _
        "    If CloseMode = 0 Then Cancel = True: Me.Hide" & vbCrLf & _
        "End Sub" & vbCrLf
    c.CodeModule.AddFromString s
End Sub

Private Function U(ByVal s As String) As String
    Dim p As Long
    p = InStr(s, "\u")
    Do While p > 0
        s = Left$(s, p - 1) & ChrW(CLng("&H" & Mid$(s, p + 2, 4))) & Mid$(s, p + 6)
        p = InStr(p + 1, s, "\u")
    Loop
    U = s
End Function

' Ss, S1, PGA, PGV of DD1..DD4 at a point, DD2a Ss / S1 by Eq. 2A.5 (3 decimals, as SPECTRUM)
Private Sub Compute(ByVal lat As Double, ByVal lon As Double, val4() As Double, ByRef ss2a As Double, ByRef s12a As Double)
    Dim lv As Long, p As Long
    If lat < 30 Or lat > 50 Or lon < 20 Or lon > 50 Then _
        Err.Raise vbObjectError + 4, , "Enlem " & Str6(lat) & ", Boylam " & Str6(lon) & " is not in Turkey (Enlem about 36-42, Boylam about 26-45; check the order)."
    usedBilinear = False
    For lv = 1 To 4
        For p = 1 To 4
            val4(lv, p) = Interp(lon, lat, p, lv)
        Next p
    Next lv
    ss2a = Round(10 ^ (0.633 * Log10(Round(val4(3, 2), 3)) + 0.367 * Log10(Round(val4(2, 2), 3))), 3)
    s12a = Round(10 ^ (0.633 * Log10(Round(val4(3, 3), 3)) + 0.367 * Log10(Round(val4(2, 3), 3))), 3)
End Sub

Private Function SdPair(wb As Workbook, ByVal soil As String, ByVal ss As Double, ByVal s1 As Double, ByRef sds As Double, ByRef sd1 As Double) As Boolean
    Dim fs As Double, f1 As Double
    fs = SoilFactor(wb, "M_TDTH_FS", "A64:G69", soil, ss)
    f1 = SoilFactor(wb, "M_TDTH_F1", "A72:G77", soil, s1)
    If fs < 0 Or f1 < 0 Then Exit Function
    sds = fs * ss: sd1 = f1 * s1
    SdPair = True
End Function

' scripted test entry: no boxes; report to a text file. lat = lon = 0: INPUT mode (writeIt =
' write without asking); any other coordinate: check only, never writes.
Public Sub TDTH_RUN(ByVal lat As Double, ByVal lon As Double, ByVal reportFile As String, ByVal writeIt As Boolean, _
                    Optional ByVal level As Long = 0)
    Dim wb As Workbook, manual As Boolean
    On Error GoTo Fail
    scripted = True
    Set wb = ThisWorkbook
    manual = Not (lat = 0 And lon = 0)
    If Not manual Then ReadCoordinate wb, lat, lon
    RunAt wb, lat, lon, reportFile, writeIt And Not manual, manual, level
    Exit Sub
Fail:
    WriteReport reportFile, "FAIL: " & Err.Description
End Sub

' ---------------------------------------------------------------------------
'  Run
' ---------------------------------------------------------------------------
Private Sub RunAt(wb As Workbook, ByVal lat As Double, ByVal lon As Double, ByVal reportFile As String, _
                  ByVal writeIt As Boolean, ByVal manual As Boolean, ByVal level As Long)
    Dim lv As Long, p As Long, val4(1 To 4, 1 To 4) As Double
    Dim ss2a As Double, s12a As Double, soil As String, txt As String, ln As String
    Dim rng As Range, cur As Variant, newV(1 To 3, 1 To 3) As Double
    Dim changed As Boolean, q As String, d As String, r As Long, c As Long
    On Error GoTo Fail
    LoadGrid wb
    Compute lat, lon, val4, ss2a, s12a
    soil = UCase$(Trim$(CStr(NmRange(wb, "G_ZEMIN_SINIFI").Cells(1, 1).Value)))

    txt = IIf(manual, "Elle girilen koordinat (yalniz kontrol, INPUT degismez)", "INPUT koordinati (G_KOORDINAT)") & _
          ": Enlem " & Str6(lat) & ", Boylam " & Str6(lon) & "   (zemin " & soil & ")" & vbCrLf
    If usedBilinear Then txt = txt & "! Grid kenari: 4 x 4 nokta yok, bilineer enterpolasyon kullanildi." & vbCrLf
    txt = txt & "Duzey   Ss      S1      PGA     PGV      SDS     SD1" & vbCrLf
    For lv = 1 To 4
        If level = 0 Or level = lv Then
            ln = "DD" & lv & "    " & F3(val4(lv, 2)) & "  " & F3(val4(lv, 3)) & "  " & F3(val4(lv, 1)) & "  " & Pad(F3(val4(lv, 4)), 7)
            ln = ln & "  " & SdText(wb, soil, Round(val4(lv, 2), 3), Round(val4(lv, 3), 3))
            txt = txt & ln & vbCrLf
        End If
        If lv = 2 And (level = 0 Or level = 5) Then
            txt = txt & "DD2a   " & F3(ss2a) & "  " & F3(s12a) & "  -       -        " & SdText(wb, soil, ss2a, s12a) & vbCrLf
        End If
    Next lv
    txt = txt & "DD1 %2, DD2 %10, DD3 %50, DD4 %68 (50 yilda asilma). DD2a: TBDY Denk. 2A.5 (SPECTRUM gibi)." & vbCrLf & _
          "Yontem: bikubik (Keys a = -0.5), 0.1 derece AFAD gridi; AFAD raporundan fark ~%1'in altinda."

    If manual Then
        ' check only: the workbook is not read beyond the grid, soil tables and soil class
        If scripted Then
            WriteReport reportFile, "OK" & vbCrLf & txt & vbCrLf & "MODE manual" & vbCrLf & "WRITE no" & vbCrLf & RawLines(val4, ss2a, s12a)
        Else
            UiMsg txt, vbInformation, MSG_TITLE
        End If
        Exit Sub
    End If

    ' INPUT mode: compare with G_DEPREM_TDTH rows DD1..DD3 x Ss, S1, PGA
    Set rng = NmRange(wb, "G_DEPREM_TDTH")
    If rng.Rows.Count <> 3 Or rng.Columns.Count <> 3 Then Err.Raise vbObjectError + 1, , "G_DEPREM_TDTH is not 3 x 3 (" & rng.Address(False, False) & ")."
    CheckLabels rng
    cur = rng.Value
    For r = 1 To 3
        newV(r, 1) = Round(val4(r, 2), 3): newV(r, 2) = Round(val4(r, 3), 3): newV(r, 3) = Round(val4(r, 1), 3)
        For c = 1 To 3
            If Not IsNumeric(cur(r, c)) Or IsEmpty(cur(r, c)) Then
                changed = True
            ElseIf Abs(CDbl(cur(r, c)) - newV(r, c)) > 0.0000001 Then
                changed = True
            End If
        Next c
        q = q & "DD" & r & ":  Ss " & OldNew(cur(r, 1), newV(r, 1)) & "   S1 " & OldNew(cur(r, 2), newV(r, 2)) & "   PGA " & OldNew(cur(r, 3), newV(r, 3)) & vbCrLf
        d = d & "DD" & r & ":  Ss " & Pct(cur(r, 1), newV(r, 1)) & "   S1 " & Pct(cur(r, 2), newV(r, 2)) & "   PGA " & Pct(cur(r, 3), newV(r, 3)) & vbCrLf
    Next r
    txt = txt & vbCrLf & "INPUT'taki degerlere gore fark (grid / INPUT - 1):" & vbCrLf & d

    If scripted Then
        If writeIt And changed Then WriteValues rng, newV
        WriteReport reportFile, "OK" & vbCrLf & txt & vbCrLf & "MODE input" & vbCrLf & "WRITE " & IIf(writeIt And changed, "yes", "no") & vbCrLf & q & RawLines(val4, ss2a, s12a)
        Exit Sub
    End If

    UiMsg txt, vbInformation, MSG_TITLE
    If Not changed Then
        UiMsg "INPUT'taki G_DEPREM_TDTH degerleri bunlarla ayni; bir sey yazilmadi.", vbInformation, MSG_TITLE
        Exit Sub
    End If
    If UiMsg("G_DEPREM_TDTH (INPUT) yazilsin mi? (eski -> yeni)" & vbCrLf & vbCrLf & q & vbCrLf & _
             "SPECTRUM (SDS, SD1) ve Degerleri cagir ile diger dosyalar bunlari izler.", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE) <> vbYes Then
        UiMsg "Bir sey yazilmadi.", vbInformation, MSG_TITLE
        Exit Sub
    End If
    WriteValues rng, newV
    UiMsg "Yazildi: G_DEPREM_TDTH." & vbCrLf & SpectralNow(wb), vbInformation, MSG_TITLE
    Exit Sub
Fail:
    If scripted Then
        WriteReport reportFile, "FAIL: " & Err.Description
    Else
        UiMsg "TDTH_OKU: " & Err.Description, vbExclamation, MSG_TITLE
    End If
End Sub

Private Sub WriteValues(rng As Range, newV() As Double)
    Dim r As Long, c As Long
    For r = 1 To 3
        For c = 1 To 3
            rng.Cells(r, c).Value = newV(r, c)
        Next c
    Next r
    Application.Calculate
End Sub

Private Function Pct(ByVal oldV As Variant, ByVal newV As Double) As String
    If Not IsNumeric(oldV) Or IsEmpty(oldV) Then Pct = "(bos)": Exit Function
    If CDbl(oldV) = 0 Then Pct = "-": Exit Function
    Pct = Replace(Format$((newV / CDbl(oldV) - 1) * 100, "+0.0;-0.0;0.0"), ",", ".") & " %"
End Function

' the INPUT block must still be DD1..DD3 x SS, S1, PGA (labels left of and above the name)
Private Sub CheckLabels(rng As Range)
    Dim r As Long, hd As Variant, c As Long
    hd = Array("SS", "S1", "PGA")
    For c = 1 To 3
        If UCase$(Trim$(CStr(rng.Cells(0, c).Value))) <> hd(c - 1) Then _
            Err.Raise vbObjectError + 2, , "G_DEPREM_TDTH heading " & rng.Cells(0, c).Address(False, False) & " is '" & rng.Cells(0, c).Value & "', expected " & hd(c - 1) & "."
    Next c
    For r = 1 To 3
        If UCase$(Replace(Trim$(CStr(rng.Cells(r, 0).Value)), "-", "")) <> "DD" & r Then _
            Err.Raise vbObjectError + 2, , "G_DEPREM_TDTH row label " & rng.Cells(r, 0).Address(False, False) & " is '" & rng.Cells(r, 0).Value & "', expected DD" & r & "."
    Next r
End Sub

Private Sub ReadCoordinate(wb As Workbook, ByRef lat As Double, ByRef lon As Double)
    Dim k As Range
    Set k = NmRange(wb, "G_KOORDINAT")
    lat = 0: lon = 0
    If IsNumeric(k.Cells(1, 1).Value) And Not IsEmpty(k.Cells(1, 1).Value) Then lat = CDbl(k.Cells(1, 1).Value)
    If IsNumeric(k.Cells(1, 2).Value) And Not IsEmpty(k.Cells(1, 2).Value) Then lon = CDbl(k.Cells(1, 2).Value)
End Sub

Private Function SpectralNow(wb As Workbook) As String
    Dim r As Range, i As Long, s As String
    On Error GoTo NoSp
    Set r = NmRange(wb, "G_DEPREM_SPEKTRAL")
    For i = 1 To r.Rows.Count
        s = s & CStr(r.Cells(i, 0).Value) & ":  SDS " & F3(NumOr0(r.Cells(i, 1).Value)) & "   SD1 " & F3(NumOr0(r.Cells(i, 2).Value)) & vbCrLf
    Next i
    SpectralNow = "G_DEPREM_SPEKTRAL simdi:" & vbCrLf & s
    Exit Function
NoSp:
    SpectralNow = ""
End Function

' ---------------------------------------------------------------------------
'  Grid and interpolation
' ---------------------------------------------------------------------------
Private Sub LoadGrid(wb As Workbook)
    Dim ws As Worksheet, rng As Range, i As Long
    Set grid = Nothing
    On Error Resume Next
    Set ws = wb.Worksheets(DATA_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then Err.Raise vbObjectError + 3, , "This workbook has no TDTH grid (sheet " & DATA_SHEET & "). It is installed once with the grid; ask for it."
    Set rng = McAnchor(ws, "M_TDTH_VERI", "A1:R14037")
    If rng.Columns.Count <> 18 Then Err.Raise vbObjectError + 3, , "M_TDTH_VERI must have 18 columns (" & rng.Address(False, False) & ")."
    If UCase$(CStr(rng.Cells(1, 1).Value)) <> "BOYLAM" Or UCase$(CStr(rng.Cells(1, 2).Value)) <> "ENLEM" Then _
        Err.Raise vbObjectError + 3, , "M_TDTH_VERI must start with the headings Boylam, Enlem."
    dat = rng.Value
    Set grid = CreateObject("Scripting.Dictionary")
    For i = 2 To UBound(dat, 1)
        If IsNumeric(dat(i, 1)) And Not IsEmpty(dat(i, 1)) Then grid(NodeKey(IdxOf(CDbl(dat(i, 1))), IdxOf(CDbl(dat(i, 2))))) = i
    Next i
    If grid.Count < 100 Then Err.Raise vbObjectError + 3, , "M_TDTH_VERI holds only " & grid.Count & " grid points."
End Sub

' grid index of a node coordinate (x.x5 -> integer)
Private Function IdxOf(ByVal deg As Double) As Long
    IdxOf = CLng(Round((deg - ORIGIN) / STEP, 0))
End Function

Private Function NodeKey(ByVal i As Long, ByVal j As Long) As String
    NodeKey = i & ":" & j
End Function

' column of dat: parameter p (1 PGA, 2 SS, 3 S1, 4 PGV), level lv (1..4 = 2, 10, 50, 68 %)
Private Function NodeVal(ByVal i As Long, ByVal j As Long, ByVal p As Long, ByVal lv As Long, ByRef ok As Boolean) As Double
    Dim k As String
    k = NodeKey(i, j)
    If Not grid.Exists(k) Then ok = False: Exit Function
    NodeVal = CDbl(dat(grid(k), 2 + (p - 1) * 4 + lv))
End Function

Private Function Interp(ByVal lon As Double, ByVal lat As Double, ByVal p As Long, ByVal lv As Long) As Double
    Dim i0 As Long, j0 As Long, tx As Double, ty As Double, di As Long, dj As Long
    Dim s As Double, ok As Boolean, v As Double
    i0 = Int((lon - ORIGIN) / STEP + 0.000000001)
    j0 = Int((lat - ORIGIN) / STEP + 0.000000001)
    tx = (lon - (ORIGIN + i0 * STEP)) / STEP
    ty = (lat - (ORIGIN + j0 * STEP)) / STEP
    ok = True
    For di = -1 To 2
        For dj = -1 To 2
            v = NodeVal(i0 + di, j0 + dj, p, lv, ok)
            s = s + Keys(tx - di) * Keys(ty - dj) * v
        Next dj
    Next di
    If ok Then Interp = s: Exit Function
    ' edge of the grid: the 4 nodes of the cell, bilinear
    ok = True
    s = (1 - tx) * (1 - ty) * NodeVal(i0, j0, p, lv, ok) + tx * (1 - ty) * NodeVal(i0 + 1, j0, p, lv, ok) + _
        (1 - tx) * ty * NodeVal(i0, j0 + 1, p, lv, ok) + tx * ty * NodeVal(i0 + 1, j0 + 1, p, lv, ok)
    If Not ok Then Err.Raise vbObjectError + 4, , "Coordinate Enlem " & Str6(lat) & ", Boylam " & Str6(lon) & " is outside the TDTH grid (a corner of its 0.1 degree cell is missing). Check the order: Enlem about 36-42, Boylam about 26-45."
    usedBilinear = True
    Interp = s
End Function

Private Function Keys(ByVal t As Double) As Double
    t = Abs(t)
    If t <= 1 Then
        Keys = (KEYS_A + 2) * t ^ 3 - (KEYS_A + 3) * t ^ 2 + 1
    ElseIf t < 2 Then
        Keys = KEYS_A * t ^ 3 - 5 * KEYS_A * t ^ 2 + 8 * KEYS_A * t - 4 * KEYS_A
    Else
        Keys = 0
    End If
End Function

' ---------------------------------------------------------------------------
'  Soil factors from the SPECTRUM tables (same rule as its FORECAST / MEDIAN cells)
' ---------------------------------------------------------------------------
Private Function SdText(wb As Workbook, ByVal soil As String, ByVal ss As Double, ByVal s1 As Double) As String
    Dim fs As Double, f1 As Double
    fs = SoilFactor(wb, "M_TDTH_FS", "A64:G69", soil, ss)
    f1 = SoilFactor(wb, "M_TDTH_F1", "A72:G77", soil, s1)
    If fs < 0 Or f1 < 0 Then SdText = "(zemin " & soil & " tabloda yok)": Exit Function
    SdText = F3(fs * ss) & "   " & F3(f1 * s1)
End Function

' table: first row = Ss (or S1) values in columns 2..7, first column = soil class; -1 when not found
Private Function SoilFactor(wb As Workbook, ByVal nm As String, ByVal defAddr As String, ByVal soil As String, ByVal x As Double) As Double
    Dim t As Variant, r As Long, c As Long, nC As Long, xs As Double, row As Long
    t = McAnchor(wb.Worksheets("SPECTRUM"), nm, defAddr).Value
    nC = UBound(t, 2)
    For r = 2 To UBound(t, 1)
        If UCase$(Trim$(CStr(t(r, 1)))) = soil Then row = r: Exit For
    Next r
    If row = 0 Then SoilFactor = -1: Exit Function
    xs = x
    If xs < t(1, 2) Then xs = t(1, 2)
    If xs > t(1, nC) Then xs = t(1, nC)
    For c = 2 To nC - 1
        If xs <= t(1, c + 1) Then
            SoilFactor = t(row, c) + (t(row, c + 1) - t(row, c)) * (xs - t(1, c)) / (t(1, c + 1) - t(1, c))
            Exit Function
        End If
    Next c
    SoilFactor = t(row, nC)
End Function

' ---------------------------------------------------------------------------
'  Text helpers (numbers with a dot whatever the Excel locale)
' ---------------------------------------------------------------------------
Private Function F3(ByVal x As Double) As String
    F3 = Replace(Format$(Round(x, 3), "0.000"), ",", ".")
End Function

Private Function Str6(ByVal x As Double) As String
    Str6 = Replace(Format$(x, "0.000000"), ",", ".")
End Function

Private Function Pad(ByVal s As String, ByVal n As Long) As String
    Pad = s
    If Len(s) < n Then Pad = s & Space$(n - Len(s))
End Function

Private Function OldNew(ByVal oldV As Variant, ByVal newV As Double) As String
    Dim o As String
    If IsNumeric(oldV) And Not IsEmpty(oldV) Then o = F3(CDbl(oldV)) Else o = "(bos)"
    OldNew = o & " -> " & F3(newV)
End Function

Private Function Log10(ByVal x As Double) As Double
    Log10 = Log(x) / Log(10#)
End Function

' full-precision lines for the test report
Private Function RawLines(val4() As Double, ByVal ss2a As Double, ByVal s12a As Double) As String
    Dim lv As Long, p As Long, s As String
    For lv = 1 To 4
        s = s & "RAW DD" & lv
        For p = 1 To 4
            s = s & " " & Trim$(Str(val4(lv, p)))
        Next p
        s = s & vbCrLf
    Next lv
    RawLines = s & "RAW DD2a " & Trim$(Str(ss2a)) & " " & Trim$(Str(s12a)) & vbCrLf & "BILINEAR " & IIf(usedBilinear, "yes", "no") & vbCrLf
End Function

Private Sub WriteReport(ByVal reportFile As String, ByVal txt As String)
    Dim f As Integer
    If reportFile = "" Then Exit Sub
    f = FreeFile
    Open reportFile For Output As #f
    Print #f, txt
    Close #f
End Sub
