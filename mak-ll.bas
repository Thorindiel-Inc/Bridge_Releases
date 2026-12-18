Attribute VB_Name = "MAK_LL"
Option Explicit
Private Declare PtrSafe Function GetWindow Lib "user32" (ByVal h As LongPtr, ByVal c As Long) As LongPtr
Private Declare PtrSafe Function GetDesktopWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetWindowTextW Lib "user32" (ByVal h As LongPtr, ByVal s As LongPtr, ByVal n As Long) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal h As LongPtr) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal h As LongPtr, ByVal n As Long) As Long
' ============================================================================
'  MAK_LL - live-load envelope of the girders for 4-7 Tablo 27, read from MIDAS
'
'  Button on sheet LL (OnAction MAK_LL.MAK_LL). Reads the model OPEN in Civil NX
'  through the MAPI (read only - nothing is written to the model):
'    - girder elements = elements with a COMPOSITE section, girder nodes at Z = 0
'    - one moving-load case, picked in a pop-up from the model's cases
'    - beam forces (MV:max) and (MV:min) at both ends of every girder element
'  For each Tablo 27 station (4-7 1_RAPOR, column K, m FROM THE BEARING) the
'  girder node at x = bearing + K and the mirrored node (L - bearing - K) are used
'  on every girder (owner 2026-11-03: all girders, one envelope, both halves):
'    M = max(|My max|, |My min|), V = max(|Vz max|, |Vz min|) over both element
'    ends that meet at the node. No interpolation: a station without a node stops
'    the run (MIDAS_USTYAPI 2026-11-03s adds the station nodes).
'  Writes M to LL!X4.. and V to LL!Y4.. (read by 1_RAPOR Tablo 27) and a detail
'  table + run info on sheet LL. The old pasted MIDAS table and its helper
'  columns are cleared on the first run (owner 2026-11-03: new clean layout).
'  Bearing x = 4-7 G_SARKIKLIK (cm from the girder end).
'  MAPI key: read by MIDAS_CORE (name G_MAPI_KEY, then INPUT!T3, then MIDAS_MAPI_KEY, then asked; memory only).
'
'  Live-load pictures (owner 2026-12-18): after a finished run a Yes / No question offers the two pictures
'  of 4<letter>_KDME page 5: Sekil 25 'Hareketli Yuk Analiz Sonuclari (Moment)' = My of the picked case, max;
'  Sekil 26 '... (Kesme)' = Fz, max and min. Girder elements only, PostCS, beam diagram with contour and
'  values, no legend. The caption rows are found by sheet-level names M_LL_SEKIL_M / M_LL_SEKIL_V (created at
'  the caption cell when missing; the owner can move them in the Name Manager). The largest picture above a
'  caption (below the one before) is its frame: the new picture is cut to that frame and the old one deleted.
'  Only the view changes (POST view/CAPTURE): nothing is written to the model.
' ============================================================================

Private Const SCRIPT_ID As String = "mak-ll"
Private Const SCRIPT_VERSION As String = "2026-12-18a"
Private Const SCRIPT_CHANGELOG As String = "2026-12-18a: after a finished run a question offers the live-load pictures of 4<letter>_KDME page 5 (Sekil 25 moment, Sekil 26 shear) from Civil NX; Its macro-window row is declared in this module ('@TOOL line), so a changed or new tool needs no PANEL release; Shared helpers (key, HTTP, JSON, files) are in the module MIDAS_CORE, which UPDATE adds; MAPI key order: G_MAPI_KEY, INPUT!T3, MIDAS_MAPI_KEY, prompt; Refuses the DYNAMIC model; Syntax error in the last table line fixed; Moving-load case from a drop-down of the model cases, default LM71; Inputs and messages through the macro window; Span sheets named 4A_, 4B_ ...; Table below the strand tables on 4<letter>_KILIF, reads 4<letter>_KDME"
Private Const SCRIPT_NEEDS As String = "midas-core"   ' UPDATE adds this module when the workbook lacks it
' macro-window row(s) of this module (PANEL reads them): order|group|title|macro|sheet|text|fields[|modules]
'@TOOL 100|Kiri\u015F tasar\u0131m\u0131|MIDAS'tan hareketli y\u00FCk|MAK_LL.MAK_LL|4?_KILIF|Civil NX'te a\u00E7\u0131k a\u015Famal\u0131 modelden hareketli y\u00FCk kuvvetlerini okur, a\u00E7\u0131kl\u0131\u011F\u0131n LL tablosuna yazar (Tablo 27); istenirse KDME sayfa 5 hareketli y\u00FCk \u015Fekillerini (moment, kesme) al\u0131r.|

Private Const MSG_TITLE As String = "MAK_LL"
Private Const LL_TOP As Long = 72          ' title row of the table on the 4<letter>_KILIF sheet
Private Const OUT_ROW As Long = 75          ' first station row of X (M) / Y (V), read by 1_RAPOR
Private Const COL_M As Long = 15           ' X
Private Const COL_V As Long = 16           ' Y
Private Const TOL As Double = 0.001        ' node position tolerance (m)
Private Const DEF_CASE As String = "LM71"  ' preselected moving-load case
' live-load pictures
Private Const PIC_STAGE As String = "PostCS"
Private Const PIC_CAM_H As Double = 0       ' camera at plan bearing 270 - H from +X: 0 = on the -Y side
Private Const PIC_CAM_V As Double = 60      ' camera elevation (deg); owner 2026-12-18 after live probes (45 overlapped, 90 edge-on)
Private Const PIC_W As Long = 3000          ' capture width (px); height from the frame shape
Private Const PIC_FILL As Double = 0.92     ' share of the frame the girders fill
Private Const PIC_SCALE As Double = 1       ' diagram scale
Private Const N_COLOR As Long = 12
Private Const FIT_MARGIN As Double = 1.605  ' zoom 100 = projected girder box x 1.605 (measured 2026-12-18 on the KDME model, V 60 / 75 / 90 alike; MIDAS_DYN 1.15)
Private Const ZOOM_RATE As Double = 0.0203
Private Const MAX_PX As Long = 8000
Private Const WAIT_S As Long = 30
Private Const NM_PIC_M As String = "M_LL_SEKIL_M"
Private Const NM_PIC_V As String = "M_LL_SEKIL_V"


' station data
Private nSt As Long, stName() As String, stK() As Double, stX1() As Double, stX2() As Double
Private resM() As Double, resV() As Double
Private govM() As String, govV() As String
' kept from the last finished run for the pictures
Private mCase As String, mElist As String, mNodes As Object, mGirdN As Object, mScripted As Boolean, mResized As Boolean
Private mWm As Double, mHm As Double
Private mPrevSheet As Object

' ============================================================================
Public Sub MAK_LL()
    Dim ws As Worksheet, wb As Workbook, calcWas As Long, msg As String
    On Error GoTo Fail
    Set wb = ThisWorkbook
    Set ws = ActiveSheet
    If UCase$(Right$(ws.Name, 6)) <> "_KILIF" Then Err.Raise vbObjectError + 9, , "Run MAK_LL from a span sheet such as 4A_KILIF."
    calcWas = Application.Calculation
    mScripted = False
    msg = RunEnvelope(wb, ws, "", "")
    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    If Left$(msg, 4) = "Done" And mElist <> "" Then
        If UiMsg(msg & vbCrLf & vbCrLf & "Also put the live-load pictures on " & KdmeName(ws) & " page 5?" & vbCrLf & _
                 "  " & ChrW(&H15E) & "ekil 25 (Moment): My, " & mCase & " max" & vbCrLf & _
                 "  " & ChrW(&H15E) & "ekil 26 (Kesme): Fz, " & mCase & " max and min" & vbCrLf & _
                 "Civil NX shows the girders and captures 2 views. The two pictures now on the page are replaced, in the same frames. Nothing is written to the model.", _
                 vbYesNo + vbQuestion, MSG_TITLE) = vbYes Then
            msg = LivePictures(wb, ws)
            UiMsg msg, IIf(Left$(msg, 4) = "Done", vbInformation, vbExclamation), MSG_TITLE
        End If
    ElseIf msg <> "" Then
        UiMsg msg, IIf(Left$(msg, 4) = "Done", vbInformation, vbExclamation), MSG_TITLE
    End If
    Exit Sub
Fail:
    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    UiMsg "Stopped: " & Err.Description & vbCrLf & "The LL table was not changed.", vbCritical, MSG_TITLE
End Sub

' Scripted entry (tests): no dialogs; caseName given; report written to reportFile.
' pictures = True: also the live-load pictures of the KDME sheet after a finished run (no question)
Public Sub MAK_LL_RUN(ByVal caseName As String, ByVal reportFile As String, Optional ByVal apiKey As String = "", Optional ByVal llSheet As String = "4A_KILIF", Optional ByVal pictures As Boolean = False)
    Dim msg As String
    On Error GoTo Fail
    mScripted = True
    If apiKey <> "" Then McSetKey apiKey
    msg = RunEnvelope(ThisWorkbook, ThisWorkbook.Worksheets(llSheet), caseName, reportFile)
    If pictures And Left$(msg, 4) = "Done" And mElist <> "" Then msg = msg & vbCrLf & LivePictures(ThisWorkbook, ThisWorkbook.Worksheets(llSheet))
    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    WriteText reportFile, msg
    Exit Sub
Fail:
    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    WriteText reportFile, "FAIL: " & Err.Description
End Sub

Public Sub MAK_LL_FORGET_KEY()
    McForgetKey
End Sub

' test without Civil NX: image file img into both picture frames of the KDME sheet through the path of a capture
Public Sub MAK_LL_PLACETEST(ByVal img As String, ByVal reportFile As String, Optional ByVal llSheet As String = "4A_KILIF")
    Dim kd As Worksheet, shM As Shape, shV As Shape, why As String, s As String
    On Error GoTo Fail
    mScripted = True
    Set kd = ThisWorkbook.Worksheets(KdmeName(ThisWorkbook.Worksheets(llSheet)))
    If Not FindFrames(kd, shM, shV, why) Then s = why: GoTo Quit
    s = "frames " & shM.Name & " " & shM.TopLeftCell.Address(False, False) & " " & Format(shM.Width, "0.0") & " x " & Format(shM.Height, "0.0") & _
        " | " & shV.Name & " " & shV.TopLeftCell.Address(False, False) & " " & Format(shV.Width, "0.0") & " x " & Format(shV.Height, "0.0")
    UseSheet kd
    s = s & vbCrLf & "M: " & IIf(ReplacePicture(shM, img) = "", "placed", "FAIL") & vbCrLf & "V: " & IIf(ReplacePicture(shV, img) = "", "placed", "FAIL")
    RestoreSheet
Quit:
    WriteText reportFile, s
    Exit Sub
Fail:
    RestoreSheet
    WriteText reportFile, "FAIL: " & Err.Description
End Sub

' ============================================================================
Private Function RunEnvelope(wb As Workbook, ws As Worksheet, ByVal caseName As String, ByVal reportFile As String) As String
    Dim scripted As Boolean, resp As String, sark As Double
    Dim nodes As Object, elems As Object, sects As Object, compSect As Object
    Dim gElem As Collection, gNodeX As Object, gLines As Object, Lg As Double
    Dim k As Variant, e As Object, nd As Variant, i As Long, j As Long
    Dim ni As Long, nj As Long, xi As Double, xj As Double, yi As Double
    Dim cases As Collection, keys As String, rowsMax As Variant, rowsMin As Variant

    scripted = (reportFile <> "")
    mCase = "": mElist = ""
    ReadStations wb, ws
    sark = Num(NmRange(wb, "G_SARKIKLIK").Cells(1).Value, "4-7 G_SARKIKLIK") / 100#
    If sark <= 0 Or sark > 2 Then Err.Raise vbObjectError + 1, , "4-7 G_SARKIKLIK = " & sark * 100 & " cm is out of range."

    If Not GetKey(wb) Then RunEnvelope = "Stopped: no MAPI key (G_MAPI_KEY, INPUT!T3, MIDAS_MAPI_KEY or the prompt).": Exit Function
    McCloseHttp
    Application.StatusBar = "MAK_LL: reading the model from Civil NX..."
    If IsDynamicModel() Then
        RunEnvelope = "Stopped: the model open in Civil NX is the DYNAMIC model. Its supports hold X at slab level and give false moments at the bearings." & vbCrLf & "Open the staged model and run MAK_LL again. The table was not changed."
        Exit Function
    End If
    Set nodes = TableGet("NODE")
    If nodes Is Nothing Then RunEnvelope = "Stopped: Civil NX does not answer or the model has no nodes (is the API connected?).": Exit Function
    Set elems = TableGet("ELEM")
    Set sects = TableGet("SECT")
    If elems Is Nothing Or sects Is Nothing Then RunEnvelope = "Stopped: could not read elements / sections from Civil NX.": Exit Function

    ' girder elements: COMPOSITE sections, both nodes at Z = 0, along X
    Set compSect = CreateObject("Scripting.Dictionary")
    For Each k In sects.keys
        If UCase$(CStr(GetField(sects(k), "SECTTYPE"))) = "COMPOSITE" Then compSect(CStr(k)) = True
    Next k
    If compSect.Count = 0 Then RunEnvelope = "Stopped: the model has no COMPOSITE section - is this the USTYAPI superstructure model?": Exit Function
    Set gElem = New Collection
    Set gNodeX = CreateObject("Scripting.Dictionary")      ' node -> x of girder nodes
    Set gLines = CreateObject("Scripting.Dictionary")      ' girder line y -> count
    For Each k In elems.keys
        Set e = elems(k)
        If compSect.Exists(CStr(GetField(e, "SECT"))) Then
            nd = GetField(e, "NODE")
            ni = CLng(nd(1)): nj = CLng(nd(2))
            If Abs(NodeVal(nodes, ni, "Z")) < TOL And Abs(NodeVal(nodes, nj, "Z")) < TOL Then
                gElem.Add CLng(k)
                xi = NodeVal(nodes, ni, "X"): xj = NodeVal(nodes, nj, "X"): yi = NodeVal(nodes, ni, "Y")
                gNodeX(ni) = xi: gNodeX(nj) = xj
                gLines(Format(yi, "0.000")) = 1
                If xi > Lg Then Lg = xi
                If xj > Lg Then Lg = xj
            End If
        End If
    Next k
    If gElem.Count = 0 Then RunEnvelope = "Stopped: no girder elements (COMPOSITE sections at Z = 0) found.": Exit Function

    ' station x in the model, both halves
    For i = 1 To nSt
        stX1(i) = sark + stK(i)
        stX2(i) = Lg - sark - stK(i)
        If stX1(i) > Lg / 2 + TOL Then Err.Raise vbObjectError + 2, , "Station " & stName(i) & " (" & stK(i) & " m from the bearing) lies beyond midspan (girder " & Lg & " m)."
    Next i

    ' moving-load case
    If caseName = "" Then
        Set cases = MovingCases()
        If cases.Count = 0 Then RunEnvelope = "Stopped: the model has no moving-load case.": Exit Function
        caseName = PickCase(wb, cases)
        If caseName = "" Then RunEnvelope = "": Exit Function
    End If

    ' beam forces of all girder elements, both ends
    For i = 1 To gElem.Count: keys = keys & IIf(i = 1, "", ",") & gElem(i): Next i
    Application.StatusBar = "MAK_LL: reading " & caseName & " (max)..."
    rowsMax = ForceRows(keys, caseName & "(MV:max)")
    Application.StatusBar = "MAK_LL: reading " & caseName & " (min)..."
    rowsMin = ForceRows(keys, caseName & "(MV:min)")

    ' envelope per station
    Dim hits As Long, missTxt As String, lineCnt As Object, y As Double
    For i = 1 To nSt
        resM(i) = -1: resV(i) = -1: govM(i) = "": govV(i) = ""
        Set lineCnt = CreateObject("Scripting.Dictionary")
        For Each k In gNodeX.keys
            If Abs(gNodeX(k) - stX1(i)) < TOL Or Abs(gNodeX(k) - stX2(i)) < TOL Then
                y = NodeVal(nodes, CLng(k), "Y")
                lineCnt(Format(y, "0.000")) = 1
                Envelope rowsMax, CLng(k), "max", i, gNodeX(k), y
                Envelope rowsMin, CLng(k), "min", i, gNodeX(k), y
            End If
        Next k
        If lineCnt.Count < gLines.Count Then
            missTxt = missTxt & "  " & stName(i) & " (x = " & Format(stX1(i), "0.000") & " m): node on " & lineCnt.Count & " of " & gLines.Count & " girders" & vbCrLf
        ElseIf resM(i) < 0 Then
            missTxt = missTxt & "  " & stName(i) & ": no " & caseName & " result at its nodes" & vbCrLf
        End If
    Next i
    If missTxt <> "" Then
        RunEnvelope = "Stopped - LL table not changed. Stations without a girder node / result:" & vbCrLf & missTxt & _
            "Rebuild the model with MIDAS_USTYAPI 2026-11-03s or later (it adds nodes at the Tablo 27 stations) and run the analysis."
        Exit Function
    End If

    WriteSheet ws, caseName, gLines.Count, gElem.Count, Lg, sark
    mCase = caseName: mElist = keys
    Set mNodes = nodes: Set mGirdN = gNodeX
    RunEnvelope = "Done: " & caseName & ", " & gLines.Count & " girders, " & nSt & " stations." & vbCrLf & _
        "M max " & Format(MaxOf(resM), "0.0") & " kNm, V max " & Format(MaxOf(resV), "0.0") & " kN written to O" & OUT_ROW & ":P" & (OUT_ROW + nSt - 1) & "." & vbCrLf & _
        SCRIPT_ID & " " & SCRIPT_VERSION
End Function

' rows: array of Variant(Elem, Load, Part, ..., Shear-z, ..., Moment-y); Part "I[41]" / "J[42]" = node
Private Sub Envelope(rows As Variant, ByVal nodeNo As Long, ByVal sideTxt As String, ByVal i As Long, ByVal x As Double, ByVal y As Double)
    Dim r As Long, tag As String, v As Double, m As Double, part As String
    If IsEmpty(rows) Then Exit Sub
    tag = "[" & nodeNo & "]"
    For r = LBound(rows) To UBound(rows)
        part = CStr(rows(r)(2))
        If InStr(1, part, tag, vbBinaryCompare) > 0 Then
            v = Abs(rows(r)(4)): m = Abs(rows(r)(5))
            If m > resM(i) Then resM(i) = m: govM(i) = "girder y " & Format(y, "0.000") & ", x " & Format(x, "0.000") & ", elem " & rows(r)(0) & " " & Left$(part, 1) & ", " & sideTxt
            If v > resV(i) Then resV(i) = v: govV(i) = "girder y " & Format(y, "0.000") & ", x " & Format(x, "0.000") & ", elem " & rows(r)(0) & " " & Left$(part, 1) & ", " & sideTxt
        End If
    Next r
End Sub

' ---- sheet ----
Private Sub WriteSheet(ws As Worksheet, ByVal caseName As String, ByVal nGird As Long, ByVal nEl As Long, ByVal Lg As Double, ByVal sark As Double)
    Dim i As Long, r As Long, wasProt As Boolean
    Application.Calculation = xlCalculationManual
    ' clean layout (owner 2026-11-03): clear everything except the button; X/Y rewritten below
    ws.Range(ws.Cells(LL_TOP, 2), ws.Cells(LL_TOP + 36, COL_V)).ClearContents
    ws.Cells(LL_TOP, 2).Value = "MAK_LL - live-load envelope of the girders (read from MIDAS)"
    ws.Cells(LL_TOP, 2).Font.Bold = True
    ws.Cells(LL_TOP + 1, 2).Value = "Case: " & caseName & "   |   " & nGird & " girders, " & nEl & " girder elements, girder " & Format(Lg, "0.000") & " m, bearing at " & Format(sark, "0.000") & " m   |   " & Format(Now, "yyyy-mm-dd hh:nn") & "   |   " & SCRIPT_ID & " " & SCRIPT_VERSION
    r = OUT_ROW - 1
    ws.Cells(r, 2).Resize(1, 7).Value = Array("Station", "x from bearing (m)", "Model x (m)", "Model x mirror (m)", "|M| max (kNm)", "|V| max (kN)", "")
    ws.Cells(r, 9).Value = "Governing M"
    ws.Cells(r, 14).Value = "Governing V"
    ws.Cells(r, COL_M).Value = "M"
    ws.Cells(r, COL_V).Value = "V"
    ws.Range(ws.Cells(r, 2), ws.Cells(r, COL_V)).Font.Bold = True
    For i = 1 To nSt
        r = OUT_ROW + i - 1
        ws.Cells(r, 2).Value = stName(i)
        ws.Cells(r, 3).Value = stK(i)
        ws.Cells(r, 4).Value = Round(stX1(i), 4)
        ws.Cells(r, 5).Value = Round(stX2(i), 4)
        ws.Cells(r, 6).Value = Round(resM(i), 2)
        ws.Cells(r, 7).Value = Round(resV(i), 2)
        ws.Cells(r, 9).Value = govM(i)
        ws.Cells(r, 14).Value = govV(i)
        ws.Cells(r, COL_M).Value = Round(resM(i), 2)
        ws.Cells(r, COL_V).Value = Round(resV(i), 2)
    Next i
    r = OUT_ROW + nSt + 1
    ws.Cells(r, 2).Value = "M = max(|My(MV:max)|, |My(MV:min)|), V = max(|Vz(MV:max)|, |Vz(MV:min)|) at the station nodes of every girder, both element ends, both halves (x and L - x)."
    ws.Cells(r + 1, 2).Value = "O" & OUT_ROW & ":P" & (OUT_ROW + nSt - 1) & " are read by the report Tablo 27. Stations = 1_RAPOR Tablo 27 column K (m from the bearing)."
    Application.Calculation = xlCalculationAutomatic
End Sub

' ---- 4-7 1_RAPOR Tablo 27 stations: header 'Yeri' (H) + 'V (kN)' (N); rows below until D is empty ----
Private Sub ReadStations(wb As Workbook, ll As Worksheet)
    Dim ws As Worksheet, r As Long, hdr As Long, last As Long
    Set ws = wb.Worksheets(KdmeName(ll))
    last = ws.Cells(ws.Rows.Count, 8).End(xlUp).Row
    For r = 1 To last
        If Left$(Txt(ws.Cells(r, 8).Value), 4) = "Yeri" And Left$(Txt(ws.Cells(r, 14).Value), 6) = "V (kN)" Then hdr = r: Exit For
    Next r
    If hdr = 0 Then Err.Raise vbObjectError + 3, , "4-7 1_RAPOR: Tablo 27 header ('Yeri' in column H, 'V (kN)' in column N) not found."
    nSt = 0
    ReDim stName(1 To 30): ReDim stK(1 To 30): ReDim stX1(1 To 30): ReDim stX2(1 To 30)
    ReDim resM(1 To 30): ReDim resV(1 To 30): ReDim govM(1 To 30): ReDim govV(1 To 30)
    For r = hdr + 1 To hdr + 30
        If Txt(ws.Cells(r, 4).Value) = "" Then Exit For
        nSt = nSt + 1
        stName(nSt) = Txt(ws.Cells(r, 4).Value)
        stK(nSt) = Num(ws.Cells(r, 11).Value, "4-7 1_RAPOR Tablo 27 station x (K" & r & ")")
    Next r
    If nSt = 0 Then Err.Raise vbObjectError + 3, , "4-7 1_RAPOR: Tablo 27 has no stations."
    ReDim Preserve resM(1 To nSt): ReDim Preserve resV(1 To nSt)
End Sub

' ---- live-load pictures (Sekil 25 / 26 of the KDME sheet) ----
Private Function KdmeName(ll As Worksheet) As String
    KdmeName = Left$(ll.Name, Len(ll.Name) - 6) & "_KDME"
End Function

Private Function LivePictures(wb As Workbook, ll As Worksheet) As String
    Dim kd As Worksheet, shM As Shape, shV As Shape, why As String, folder As String, r1 As String, r2 As String
    On Error GoTo Fail
    Set kd = wb.Worksheets(KdmeName(ll))
    If Not FindFrames(kd, shM, shV, why) Then LivePictures = why: Exit Function
    folder = Environ$("TEMP") & "\Bridge_MAK_LL"
    MakeDir folder
    PicExtents PIC_CAM_H, PIC_CAM_V
    UseSheet kd
    Application.StatusBar = "MAK_LL: Sekil 25 (moment) from Civil NX..."
    r1 = CapturePic(shM, "My", "Max", folder & "\LL_M.png", True)
    Application.StatusBar = "MAK_LL: Sekil 26 (shear) from Civil NX..."
    r2 = CapturePic(shV, "Fz", "All", folder & "\LL_V.png", False)
    RestoreSheet
    If mResized Then MaximizeCivil: mResized = False
    KillFile folder & "\LL_M.png": KillFile folder & "\LL_V.png"
    Application.StatusBar = False
    If r1 = "" And r2 = "" Then
        LivePictures = "Done: 2 live-load pictures (" & mCase & ") replaced on " & kd.Name & " page 5." & vbCrLf & SCRIPT_ID & " " & SCRIPT_VERSION
    Else
        LivePictures = "Pictures on " & kd.Name & ":" & vbCrLf & "  Sekil 25 (moment): " & IIf(r1 = "", "replaced", r1) & vbCrLf & _
                       "  Sekil 26 (shear): " & IIf(r2 = "", "replaced", r2) & vbCrLf & "The LL table is written; a picture that failed was left as it was."
    End If
    Exit Function
Fail:
    RestoreSheet
    If mResized Then MaximizeCivil: mResized = False
    Application.StatusBar = False
    LivePictures = "Pictures stopped: " & Err.Description & vbCrLf & "The LL table is written; the pictures were left as they were."
End Function

' the caption rows (by name, else by the caption text) and the largest picture above each caption
Private Function FindFrames(kd As Worksheet, ByRef shM As Shape, ByRef shV As Shape, ByRef why As String) As Boolean
    Dim rM As Long, rV As Long
    rM = CaptionRow(kd, NM_PIC_M, "(Moment)")
    rV = CaptionRow(kd, NM_PIC_V, "(Kesme)")
    If rM = 0 Or rV = 0 Then why = "Pictures stopped: " & kd.Name & " has no caption 'Hareketli ... (Moment)' / '(Kesme)' and no name " & NM_PIC_M & " / " & NM_PIC_V & ".": Exit Function
    If rV <= rM Then why = "Pictures stopped: on " & kd.Name & " the shear caption (row " & rV & ") is not below the moment caption (row " & rM & ").": Exit Function
    Set shM = LargestPictureBetween(kd, rM - (rV - rM) + 1, rM - 1)
    Set shV = LargestPictureBetween(kd, rM + 1, rV - 1)
    If shM Is Nothing Then why = "Pictures stopped: no picture above the moment caption (row " & rM & ") of " & kd.Name & ". Paste any picture there to set the frame.": Exit Function
    If shV Is Nothing Then why = "Pictures stopped: no picture between the moment and shear captions (rows " & rM & "-" & rV & ") of " & kd.Name & ". Paste any picture there to set the frame.": Exit Function
    FindFrames = True
End Function

Private Function CaptionRow(kd As Worksheet, ByVal nm As String, ByVal tail As String) As Long
    Dim n As Name, c As Range, t As String, last As Long, r As Long, col As Long
    On Error Resume Next
    Set n = kd.Names(nm)
    On Error GoTo 0
    If Not n Is Nothing Then CaptionRow = McAnchor(kd, nm, "A1", True).Row: Exit Function
    last = kd.UsedRange.Row + kd.UsedRange.Rows.Count - 1
    For r = 1 To last
        For col = 2 To 4
            t = Txt(kd.Cells(r, col).Value)
            If Len(t) > Len(tail) Then
                If InStr(1, t, "Hareketli", vbTextCompare) > 0 And Right$(t, Len(tail)) = tail Then Set c = kd.Cells(r, col): Exit For
            End If
        Next col
        If Not c Is Nothing Then Exit For
    Next r
    If c Is Nothing Then Exit Function
    CaptionRow = McAnchor(kd, nm, c.Address, True).Row
End Function

Private Function LargestPictureBetween(ws As Worksheet, ByVal rowLo As Long, ByVal rowHi As Long) As Shape
    Dim shp As Shape, r As Long, best As Shape
    For Each shp In ws.Shapes
        If shp.Type = msoPicture Or shp.Type = msoLinkedPicture Then
            r = shp.TopLeftCell.Row
            If r >= rowLo And r <= rowHi Then
                If best Is Nothing Then
                    Set best = shp
                ElseIf shp.Width * shp.Height > best.Width * best.Height Then
                    Set best = shp
                End If
            End If
        End If
    Next shp
    Set LargestPictureBetween = best
End Function

' one capture into the frame of shp; warm = send once first (Civil NX drops ZOOM_LEVEL on the capture that
' switches between pre and post, measured 2026-11-09)
Private Function CapturePic(shp As Shape, ByVal comp As String, ByVal minmax As String, ByVal f As String, ByVal warm As Boolean) As String
    Dim frameAsp As Double, w As Long, h As Long, zoom As Long, body As String, resp As String, pass As Long
    frameAsp = shp.Width / shp.Height
    w = PIC_W: h = CLng(w / frameAsp)
    If h > MAX_PX Then w = CLng(w * MAX_PX / h): h = MAX_PX
    zoom = ZoomFor(frameAsp)
    For pass = IIf(warm, 1, 2) To 2
        If Not KillFile(f) Then CapturePic = "cannot delete " & f: Exit Function
        body = PicBody(PathJ(f), w, h, zoom, comp, minmax)
        mResized = True
        If Not Api("POST", "view/CAPTURE", body, resp) Then
            Call MaximizeCivil: mResized = False
            CapturePic = "Civil NX: " & Left$(resp, 200)
            If InStr(1, resp, "Post Mode", vbTextCompare) > 0 Then CapturePic = CapturePic & " (run the analysis first)"
            Exit Function
        End If
        If Not WaitForFile(f, WAIT_S) Then MaximizeCivil: mResized = False: CapturePic = "Civil NX accepted the request, but no image appeared": Exit Function
        Call MaximizeCivil: mResized = False
    Next pass
    CapturePic = ReplacePicture(shp, f)
End Function

Private Function PicBody(ByVal pathJson As String, ByVal w As Long, ByVal h As Long, ByVal zoom As Long, ByVal comp As String, ByVal minmax As String) As String
    Dim b As String
    b = "{""Argument"":{""EXPORT_PATH"":""" & pathJson & """,""WIDTH"":" & w & ",""HEIGHT"":" & h & ","
    b = b & """ZOOM_LEVEL"":" & zoom & ",""ANGLE"":{""HORIZONTAL"":" & JNum(PIC_CAM_H) & ",""VERTICAL"":" & JNum(PIC_CAM_V) & "},"
    b = b & """ACTIVE"":{""ACTIVE_MODE"":""Active"",""E_LIST"":[" & mElist & "]},"
    b = b & """STAGE_NAME"":" & QS(PIC_STAGE) & ",""SET_MODE"":""post"",""SET_HIDDEN"":false,"
    b = b & """DISPLAY"":{""BOUNDARY"":{""SUPPORT"":false,""ELASTIC_LINK"":false},""NODE"":{""NODE_NUMBER"":false},""ELEMENT"":{""ELEM_NUMBER"":false,""ELEM_NUMBER_WITH_BORDER"":false}},"
    b = b & """RESULT_GRAPHIC"":{""CURRENT_MODE"":""BeamDiagrams"","
    b = b & """LOAD_CASE_COMB"":{""TYPE"":""MV"",""NAME"":" & QS(mCase) & ",""MINMAX"":" & QS(minmax) & "},"
    b = b & """COMPONENTS"":{""PART"":""Total"",""COMP"":" & QS(comp) & "},"
    b = b & """DISPLAY_OPTIONS"":{""FIDELITY"":""5Points"",""FILL"":""Solid"",""SCALE"":" & JNum(PIC_SCALE) & "},"
    b = b & """TYPE_OF_DISPLAY"":{""CONTOUR"":{""OPT_CHECK"":true,""NUM_OF_COLOR"":" & N_COLOR & ",""COLOR_TYPE"":""rgb""},"
    b = b & """VALUES"":{""OPT_CHECK"":true,""VALUE_EXP"":false,""DECIMAL_PT"":0,""SET_ORIENT"":0},""LEGEND"":{""OPT_CHECK"":false}},"
    b = b & """OUTPUT_SECT_LOCATION"":{""OPT_BY_MEMBER"":false,""OPT_MAX_MINMAX_ALL"":""AbsMax""}}"
    PicBody = b & "}}"
End Function

' projected size (m) of the girder nodes seen from the camera (as MIDAS_DYN ComputeExtents)
Private Sub PicExtents(ByVal hor As Double, ByVal vert As Double)
    Dim dg As Double, bt As Double, el As Double, rx As Double, ry As Double, ux As Double, uy As Double, uz As Double
    Dim k As Variant, x As Double, y As Double, z As Double, pr As Double, pu As Double
    Dim first As Boolean, r0 As Double, r1 As Double, u0 As Double, u1 As Double
    mWm = 0: mHm = 0
    dg = 4# * Atn(1#) / 180#
    bt = (270# - hor) * dg: el = vert * dg
    rx = -Sin(bt): ry = Cos(bt)
    ux = -Sin(el) * Cos(bt): uy = -Sin(el) * Sin(bt): uz = Cos(el)
    first = True
    For Each k In mGirdN.keys
        x = NodeVal(mNodes, CLng(k), "X"): y = NodeVal(mNodes, CLng(k), "Y"): z = NodeVal(mNodes, CLng(k), "Z")
        pr = x * rx + y * ry
        pu = x * ux + y * uy + z * uz
        If first Then
            r0 = pr: r1 = pr: u0 = pu: u1 = pu: first = False
        Else
            If pr < r0 Then r0 = pr
            If pr > r1 Then r1 = pr
            If pu < u0 Then u0 = pu
            If pu > u1 Then u1 = pu
        End If
    Next k
    mWm = r1 - r0: mHm = u1 - u0
End Sub

' zoom that makes the girders fill PIC_FILL of the frame (the capture has the frame's shape)
Private Function ZoomFor(ByVal frameAsp As Double) As Long
    Dim hv As Double, f As Double, zz As Double
    ZoomFor = 100
    If frameAsp <= 0 Or (mWm <= 0 And mHm <= 0) Then Exit Function
    hv = mHm
    If mWm / frameAsp > hv Then hv = mWm / frameAsp
    hv = hv * FIT_MARGIN
    f = mWm / (hv * frameAsp)
    If mHm / hv > f Then f = mHm / hv
    If f <= 0 Then Exit Function
    zz = 100# + Log(PIC_FILL / f) / ZOOM_RATE
    If zz < 25 Then zz = 25
    If zz > 200 Then zz = 200
    ZoomFor = CLng(zz)
End Function

' new picture in the frame of oldShp (cover crop, centred), thin black border, old one deleted (as MIDAS_DYN)
Private Function ReplacePicture(oldShp As Shape, ByVal f As String) As String
    Dim ws As Worksheet, newShp As Shape, nm As String
    Dim w0 As Double, h0 As Double, tW As Double, tH As Double, tL As Double, tT As Double, sc As Double
    Set ws = oldShp.Parent
    nm = oldShp.Name
    tW = oldShp.Width: tH = oldShp.Height: tL = oldShp.Left: tT = oldShp.Top
    On Error Resume Next
    Set newShp = ws.Shapes.AddPicture(f, msoFalse, msoTrue, tL, tT, -1, -1)
    If Err.Number <> 0 Or newShp Is Nothing Then
        ReplacePicture = "picture could not be inserted (" & Err.Description & "); old one kept"
        Exit Function
    End If
    On Error GoTo 0
    w0 = newShp.Width: h0 = newShp.Height
    sc = tW / w0
    If (tH / h0) > sc Then sc = tH / h0
    With newShp.PictureFormat.Crop
        .PictureWidth = w0 * sc
        .PictureHeight = h0 * sc
        .ShapeWidth = tW
        .ShapeHeight = tH
        .ShapeLeft = tL
        .ShapeTop = tT
        .PictureOffsetX = 0
        .PictureOffsetY = 0
    End With
    newShp.LockAspectRatio = msoTrue
    newShp.Placement = oldShp.Placement
    With newShp.Line
        .Visible = msoTrue: .ForeColor.RGB = RGB(0, 0, 0): .Weight = 0.75: .DashStyle = msoLineSolid
    End With
    oldShp.Delete
    newShp.Name = nm
End Function

' pictures are placed with their sheet active (they drifted down the page otherwise, MIDAS_KA_SEKIL 2026-12-10)
Private Sub UseSheet(ws As Worksheet)
    On Error Resume Next
    If mScripted Then Exit Sub
    If mPrevSheet Is Nothing Then Set mPrevSheet = ActiveSheet
    If Not ActiveSheet Is ws Then ws.Activate
End Sub

Private Sub RestoreSheet()
    On Error Resume Next
    If Not mPrevSheet Is Nothing Then
        If Not ActiveSheet Is mPrevSheet Then mPrevSheet.Activate
    End If
    Set mPrevSheet = Nothing
End Sub

Private Function PathJ(ByVal s As String) As String
    PathJ = Replace(s, "\", "\\")
End Function

Private Function KillFile(ByVal f As String) As Boolean
    If Len(Dir$(f)) > 0 Then
        On Error Resume Next
        Kill f
        On Error GoTo 0
    End If
    KillFile = (Len(Dir$(f)) = 0)
End Function

Private Sub MaximizeCivil()
    Dim hw As LongPtr, buf As String, n As Long
    On Error Resume Next
    hw = GetWindow(GetDesktopWindow(), 5)
    Do While hw <> 0
        If IsWindowVisible(hw) <> 0 Then
            buf = String$(512, vbNullChar)
            n = GetWindowTextW(hw, StrPtr(buf), 512)
            If n > 0 Then
                If InStr(1, Left$(buf, n), "MIDAS CIVIL NX", vbTextCompare) = 1 Then ShowWindow hw, 3: Exit Sub
            End If
        End If
        hw = GetWindow(hw, 2)
    Loop
End Sub

' ---- moving-load cases ----
Private Function MovingCases() As Collection
    Dim c As New Collection, t As Variant, d As Object, k As Variant, nm As String, seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    For Each t In Array("MVLDeu", "MVLD")
        Set d = TableGet(CStr(t))
        If Not d Is Nothing Then
            For Each k In d.keys
                nm = CStr(GetField(d(k), "LCNAME"))
                If nm <> "" And Not seen.Exists(nm) Then seen(nm) = True: c.Add nm
            Next k
        End If
    Next t
    Set MovingCases = c
End Function

Private Function PickCase(wb As Workbook, cases As Collection) As String
    ' drop-down of the moving-load cases found in the open model; default LM71 (owner 2026-11-06),
    ' else the third case, else the first
    Dim items() As String, i As Long, v As Long, def As Long
    ReDim items(0 To cases.Count - 1)
    def = IIf(cases.Count >= 3, 3, 1)
    For i = 1 To cases.Count
        items(i - 1) = cases(i)
        If cases(i) = DEF_CASE Then def = i
    Next i
    v = UiChoice("Moving-load case for the girder live-load envelope:", items, MSG_TITLE, def)
    If v > 0 Then PickCase = cases(v)
End Function

' ---- beam forces: rows (Elem, Load, Part, Axial-unused, Shear-z, Moment-y) ----
Private Function ForceRows(ByVal keys As String, ByVal lc As String) As Variant
    Dim body As String, resp As String, root As Object, tb As Object, head As Variant, data As Variant
    Dim iE As Long, iL As Long, iP As Long, iV As Long, iM As Long, j As Long, r As Long, out() As Variant
    body = "{""Argument"":{""TABLE_NAME"":""F"",""TABLE_TYPE"":""BEAMFORCE"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""}," & _
           """NODE_ELEMS"":{""KEYS"":[" & keys & "]},""LOAD_CASE_NAMES"":[" & QS(lc) & "],""PARTS"":[""PartI"",""PartJ""]}}"
    If Not Api("POST", "post/TABLE", body, resp) Then Err.Raise vbObjectError + 4, , "Beam forces " & lc & ": " & Left$(resp, 300)
    Set root = ParseJson(resp)
    If Not root.Exists("F") Then Err.Raise vbObjectError + 4, , "Beam forces " & lc & ": no table (has the moving-load analysis been run?). " & Left$(resp, 200)
    Set tb = root("F")
    head = tb("HEAD"): data = tb("DATA")
    For j = 1 To UBound(head)
        Select Case CStr(head(j))
            Case "Elem": iE = j
            Case "Load": iL = j
            Case "Part": iP = j
            Case "Shear-z": iV = j
            Case "Moment-y": iM = j
        End Select
    Next j
    If iE * iP * iV * iM = 0 Then Err.Raise vbObjectError + 4, , "Beam forces " & lc & ": unexpected columns."
    If IsEmpty(data) Then Exit Function
    ReDim out(1 To UBound(data))
    For r = 1 To UBound(data)
        out(r) = Array(CStr(data(r)(iE)), CStr(data(r)(iL)), CStr(data(r)(iP)), 0, Val(CStr(data(r)(iV))), Val(CStr(data(r)(iM))))
    Next r
    ForceRows = out
End Function

' ---- API ----
' MIDAS_USTYAPI ends the PJCF comment with DYNAMIC on the dynamic model (owner 2026-11-06: live load from the
' staged model only). An unreadable PJCF does not stop the macro.
Private Function IsDynamicModel() As Boolean
    Dim pj As Object, k As Variant
    On Error GoTo Done
    Set pj = TableGet("PJCF")
    If pj Is Nothing Then Exit Function
    For Each k In pj.keys
        If Right$(UCase$(Trim$(CStr(GetField(pj(k), "COMMENT")))), 7) = "DYNAMIC" Then IsDynamicModel = True
    Next k
Done:
End Function

Private Function TableGet(ByVal t As String) As Object
    Dim resp As String, root As Object, k As Variant
    If Not Api("GET", "db/" & t, "", resp) Then Exit Function
    Set root = ParseJson(resp)
    If root Is Nothing Then Exit Function
    For Each k In root.keys
        If UCase$(CStr(k)) = UCase$(t) Then Set TableGet = root(k): Exit Function
    Next k
End Function

Private Function Api(ByVal method As String, ByVal ep As String, ByVal body As String, ByRef resp As String) As Boolean
    Api = McApi(method, ep, body, resp)
    If McStatus() = 404 Then McForgetKey
End Function

Private Function GetKey(wb As Workbook) As Boolean
    GetKey = McGetKey(wb, True, MSG_TITLE)
End Function

' ---- helpers ----
Private Function GetField(o As Variant, ByVal f As String) As Variant
    If IsObject(o) Then
        If o.Exists(f) Then
            If IsObject(o(f)) Then Set GetField = o(f) Else GetField = o(f)
        End If
    End If
End Function

Private Function NodeVal(nodes As Object, ByVal n As Long, ByVal f As String) As Double
    If Not nodes.Exists(CStr(n)) Then Err.Raise vbObjectError + 5, , "Node " & n & " is not in the model."
    NodeVal = CDbl(nodes(CStr(n))(f))
End Function

Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    Txt = Trim$(CStr(v))
End Function

Private Function MaxOf(a() As Double) As Double
    Dim i As Long
    For i = 1 To nSt
        If a(i) > MaxOf Then MaxOf = a(i)
    Next i
End Function

Private Sub WriteText(ByVal path As String, ByVal txtOut As String)
    Dim f As Integer
    If path = "" Then Exit Sub
    f = FreeFile
    Open path For Output As #f
    Print #f, txtOut
    Close #f
End Sub
