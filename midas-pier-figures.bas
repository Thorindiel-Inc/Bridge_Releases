Attribute VB_Name = "MIDAS_OA_SEKIL"
Option Explicit
Private Declare PtrSafe Function GetWindow Lib "user32" (ByVal h As LongPtr, ByVal c As Long) As LongPtr
Private Declare PtrSafe Function GetDesktopWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetWindowTextW Lib "user32" (ByVal h As LongPtr, ByVal s As LongPtr, ByVal n As Long) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal h As LongPtr) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal h As LongPtr, ByVal n As Long) As Long
' ============================================================================
'  MIDAS_OA_SEKIL - force diagrams of the pier columns of the analysed seismic model open in Civil NX into the
'  figures of the pier group sheets of the 8'7 workbook: axial, moment (long, short), shear (long, short) and
'  torsion. Owner 2026-12-21 (plan: docs/plans/pier-figures-plan.md).
'
'  Macro window (MAKROLAR) > MIDAS sonuclari > Ayak sekilleri, or MIDAS_OA_SEKIL_AL. Fields: grup (all / ticked
'  groups), sekil (all / axial / moment / shear / torsion), res (picture width; automatic = PX_PT).
'  Reads db/PJCF, LCOM-GEN, GRUP, ELEM, NODE and the beam forces, and changes only the view: nothing is written to
'  the model.
'
'  Every figure shows every pier of its group side by side in one row, the pier name under each (owner, layout A).
'  Envelope ENV_DEP as MIDAS_KOPRU builds it (8 TKDY-EQ + 8 H-TKDY-EQ), Max and Min together (owner). Only the axial
'  figure of a pier with one column takes the Min side alone (owner 2026-12-29): both sides are normally compression, drawn on
'  the same side of the column, so the values were written over each other (SideOf). Its scale and its value in the
'  report are those of the Min side too.
'  Piers: MIDAS_AYAK.AyakKolonlari (group SG_KOLON against the pier table; a model that is not the one of the table
'  stops the run). Components as in MIDAS_AYAK: long direction My / Fz, short direction Mz / Fy.
'
'  Frames: found from the figure's caption (column AG of an open row, AE = S-cedilla) and the rows above it (FigList),
'  so the extra Tablo 63 pages need no fixed addresses and the workbook gets no new names or cells. A round section
'  and the other sections have their own shear and torsion pages: the page whose rows are open is used.
'  A figure of this module (group OS_<key>) keeps the place and size the owner gave it; else the frame is the
'  rows x columns B:X. The new figure is put in first; then the pictures whose centre is in the frame go. When one pier
'  cannot be captured the old figure stays and the report says so. Hidden objects are never touched: an object anchored
'  on a closed page has a position that can lie inside an open frame.
'
'  Camera: a column's local z lies in plan at -ANGLE. The My / Fz / Fx / Mx diagrams are looked at across z, the
'  Mz / Fy diagrams along z, both face-on. Plan bearing of the camera = 270 - HORIZONTAL (measured 2026-09-28).
'  Measured 2026-12-21 on an analysed MIDAS_KOPRU model (static, 14 m columns): Fx, My, Fz and Mx are drawn in the plane
'  of the local z axis, Mz and Fy across it (from the other side only the labels show). A column shown alone gets its own
'  full diagram width, DIAG_W0 x its length at scale 1, whatever its forces: the scale sent is therefore multiplied by
'  the largest value of the pier / largest value of the group (result table), so that the widths of one figure compare.
'  The colours are still those of each pier's own range. The value font has a fixed pixel size, so the capture is made
'  at PX_PT pixels per point of its panel, not at the size of the view (numbers about 2 pt high there). The report lists
'  the largest value of every pier from the result table, to compare with the figures.
'  Value font: the size set in Civil NX (Display Option) is used; the API has no font setting.
'  Test entries: MIDAS_OA_SEKIL_PLAN, MIDAS_OA_SEKIL_PLACETEST, MIDAS_OA_SEKIL_RUN.
' ============================================================================

Private Const SCRIPT_ID As String = "midas-pier-figures"
Private Const SCRIPT_VERSION As String = "2026-12-29a"
Private Const SCRIPT_CHANGELOG As String = "Axial figure of a pier with one column: only the Min side of ENV_DEP (Max and Min were written over each other); 2 or more columns keep both. 2026-12-21a: New: axial, moment, shear and torsion diagrams (ENV_DEP) of every pier of each group from the open seismic model into the figures of the group sheets"
Private Const SCRIPT_NEEDS As String = "midas-core,midas-pier-forces"   ' UPDATE adds these modules when the workbook lacks them
' macro-window row(s) of this module (PANEL reads them): order|group|title|macro|sheet|text|fields[|modules]
'@TOOL 89|MIDAS sonu\u00E7lar\u0131|Ayak \u015Fekilleri|MIDAS_OA_SEKIL_AL||Civil NX'te a\u00E7\u0131k, analizi yap\u0131lm\u0131\u015F sismik k\u00F6pr\u00FC modelinden her ayak grubunun b\u00FCt\u00FCn ayaklar\u0131n\u0131n bas\u0131n\u00E7, moment, kesme ve burulma diyagramlar\u0131n\u0131 (ENV_DEP) al\u0131r ve grup sayfas\u0131ndaki \u015Fekillere yerle\u015Ftirir. Modele bir \u015Fey yazmaz.|grup~Gruplar~c~T\u00FCm\u00FC/Se\u00E7ili gruplar;sekil~\u015Eekiller~c~Hepsi/Bas\u0131n\u00E7/Moment/Kesme/Burulma;res~\u00C7\u00F6z\u00FCn\u00FCrl\u00FCk (px)~c~Otomatik/4000 px/3000 px/2000 px

Private Const MSG_TITLE As String = "MIDAS_OA_SEKIL"
Private Const ENV_D As String = "ENV_DEP"
Private Const M_CHAIN As String = "M_AYAK_ZINCIR"
Private Const GROUP_TPL As String = "SABLON_AYAK"
Private Const PIC_PRE As String = "OS_"
Private Const COL_L As String = "B", COL_R As String = "X"     ' print columns of a figure
Private Const COL_KIND As Long = 31, COL_CAP As Long = 33      ' AE (figure / table), AG (caption text)
Private Const N_COLOR As Long = 12
Private Const DIAG_W0 As Double = 0.049         ' width of the largest value at scale 1 / column length (measured 2026-12-21)
Private Const DIAG_PANEL As Double = 0.7        ' largest value: share of half the panel width (the rest is for its number)
Private Const DIAG_LEN As Double = 0.3          ' and at most this share of the drawn column length
Private Const PX_PT As Double = 3               ' capture pixels per point of the frame, res = automatic
Private Const VAL_ANGLE As Long = 30                ' text angle of the values in degrees (owner 2026-12-21); Civil NX draws a negative angle as 0
Private Const CAM_TURN As Double = 0, CAM_V As Double = 0      ' camera off face-on (deg), elevation
Private Const FILL_H As Double = 0.9            ' share of the panel height the column fills
Private Const FIT_MARGIN As Double = 1.15       ' zoom 100 = projected box x 1.15 (measured 2026-11-20)
Private Const ZOOM_RATE As Double = 0.0203
Private Const GAP_PT As Double = 3              ' space around the panels
Private Const LABEL_PT As Double = 14           ' height of the pier names
Private Const WAIT_S As Long = 30
Private Const MAX_PX As Long = 8000
Private Const VIEW_OFF As String = """NODE"":{""NODE"":false},""LOAD"":{""NODAL_LOAD"":false,""PRESSURE_LOAD"":false,""NODAL_BODY_FORCE"":false,""BEAM_LOAD"":false},""BOUNDARY"":{""RIGID_LINK"":false,""ELASTIC_LINK"":false,""SUPPORT"":false,""POINT_SPRING"":false}"

Private Type TFig
    key As String           ' FX MY MZ VZ VY MX
    comp As String          ' component of the diagram
    ix As Long              ' its place in the arrays of mPeak
    alongZ As Boolean       ' camera along the local z axis (Mz, Fy), else across it
    cap As String           ' end of the caption text
    r1 As Long              ' rows of the frame, from the caption row
    r2 As Long
    part As Long            ' window field sekil: 2 axial, 3 moment, 4 shear, 5 torsion
    title As String
End Type

Private mFig(1 To 6) As TFig
Private mCols As Collection           ' columns: Array(group, pier no, name, column, columns, elements, length)
Private mRaw As Object, mPeak As Object, mTag As String, mAng As Object
Private mScripted As Boolean, mLog As String, mPrevSheet As Object, mResized As Boolean
Private mResW As Long, mAspect As Double, mWm As Double, mHm As Double

' ============================================================================
Public Sub MIDAS_OA_SEKIL_AL()
    Dim s As String, res As Long
    Select Case UiIdx("res", 1)
        Case 2: res = 4000
        Case 3: res = 3000
        Case 4: res = 2000
    End Select
    s = RunAll(IIf(UiIdx("grup", 1) = 2, "?", ""), UiIdx("sekil", 1), res, True, "", False)
    UiMsg s, IIf(Left$(s, 5) = "Done:", vbInformation, vbExclamation), MSG_TITLE
End Sub

' scripted: live captures without questions. grpList "" = every group, else "1,3"; part 1 all .. 5 torsion; resWidth 0 = view size
Public Sub MIDAS_OA_SEKIL_RUN(ByVal reportFile As String, Optional ByVal grpList As String = "", Optional ByVal part As Long = 1, Optional ByVal resWidth As Long = 0)
    WriteUtf8 reportFile, RunAll(grpList, part, resWidth, False, "", False)
End Sub

' the plan: frames, piers and request bodies; nothing is captured. tableDir "" = the open model, else a folder of saved db tables
Public Function MIDAS_OA_SEKIL_PLAN(Optional ByVal tableDir As String = "", Optional ByVal reportFile As String = "") As String
    MIDAS_OA_SEKIL_PLAN = RunAll("", 1, 0, False, tableDir, True)
    If Len(reportFile) > 0 Then WriteUtf8 reportFile, MIDAS_OA_SEKIL_PLAN
End Function

' test: the image file img as every pier of every figure, through the path of a capture
Public Function MIDAS_OA_SEKIL_PLACETEST(ByVal tableDir As String, ByVal img As String, Optional ByVal reportFile As String = "", Optional ByVal grpList As String = "", Optional ByVal part As Long = 1) As String
    Dim s As String, k As Long, i As Long, n As Long, ws As Worksheet, fr As Range, why As String, files() As String, piers As Collection, j As Long
    On Error GoTo Fail
    mScripted = True: mLog = ""
    FigList
    s = LoadModel(tableDir)
    If s <> "" Then GoTo Quit
    For k = 1 To GroupMax()
        Set piers = PiersOf(k)
        If piers.Count > 0 And InList(grpList, k) Then
            For i = 1 To 6
                If part = 1 Or part = mFig(i).part Then
                    Set ws = GroupSheetOf(ThisWorkbook, k)
                    Set fr = FrameOf(ws, i, why)
                    If Not fr Is Nothing Then
                        ReDim files(1 To piers.Count)
                        For j = 1 To piers.Count: files(j) = img: Next j
                        why = PlaceFigure(ws, fr, i, piers, files)
                    End If
                    If why = "" Then n = n + 1 Else s = s & vbCrLf & "  ! group " & k & " " & mFig(i).key & ": " & why
                End If
            Next i
        End If
    Next k
    s = "placed " & n & s
Quit:
    RestoreSheet
    MIDAS_OA_SEKIL_PLACETEST = s
    If Len(reportFile) > 0 Then WriteUtf8 reportFile, s
    Exit Function
Fail:
    s = "STOPPED: " & Err.Description
    Resume Quit
End Function

' ============================================================================
Private Function RunAll(ByVal grpList As String, ByVal part As Long, ByVal pxW As Long, ByVal ask As Boolean, ByVal tableDir As String, ByVal planOnly As Boolean) As String
    Dim msg As String, k As Long, i As Long, j As Long, nG As Long, nWant As Long, nOk As Long, nCap As Long, nDone As Long, s As String, rep As String
    Dim folder As String, ws As Worksheet, fr As Range, why As String, piers As Collection, files() As String, stopped As Boolean, resp As String, c As Variant, keys As String
    On Error GoTo Fail
    mScripted = Not ask: mLog = "": mResW = pxW: mAspect = 0: mResized = False
    Set mPeak = Nothing
    If part < 1 Or part > 5 Then part = 1
    FigList
    If Len(tableDir) = 0 Then
        If Not McGetKey(ThisWorkbook, ask, MSG_TITLE) Then RunAll = "STOPPED: no MAPI key: nothing was captured.": Exit Function
        Logp "Civil NX: model, combinations, pier columns"
    End If
    msg = LoadModel(tableDir)
    If msg <> "" Then RunAll = msg: Exit Function
    nG = GroupMax()
    If planOnly Then RunAll = PlanText(nG): Exit Function
    If Len(tableDir) > 0 Then RunAll = "STOPPED: a table folder only gives the plan (MIDAS_OA_SEKIL_PLAN).": Exit Function
    If grpList = "?" Then
        grpList = AskGroups(nG)
        If grpList = "" Then RunAll = "Stopped: no group was chosen, nothing was captured.": Exit Function
    End If
    For k = 1 To nG
        If InList(grpList, k) Then
            Set piers = PiersOf(k)
            If piers.Count > 0 Then
                For Each c In piers: keys = keys & IIf(keys = "", "", ",") & c(5): Next c
                For i = 1 To 6
                    If part = 1 Or part = mFig(i).part Then nWant = nWant + 1: nCap = nCap + piers.Count
                Next i
            End If
        End If
    Next k
    If nWant = 0 Then RunAll = "STOPPED: no pier group to make figures for.": Exit Function
    If ask Then
        s = "Model: " & mTag & vbCrLf & nWant & " figures, " & nCap & " views of Civil NX (envelope " & ENV_D & ")." & vbCrLf & _
            "The Civil NX window changes size for each view and is maximized again." & vbCrLf & _
            "The figures on the pier group sheets are replaced." & vbCrLf & vbCrLf & _
            "Set the font size of the values in Civil NX first (Display Option): the figures use it." & vbCrLf & vbCrLf & "Continue?"
        If UiMsg(s, vbOKCancel + vbQuestion, MSG_TITLE) <> vbOK Then RunAll = "Stopped: nothing was captured.": Exit Function
    End If
    folder = Environ$("TEMP") & "\Bridge_OA_SEKIL"
    MakeDir folder
    ' one result view first: its shape, and Civil NX drops the zoom of the capture that changes to the result view
    msg = FirstView(folder, keys)
    If msg <> "" Then RunAll = "STOPPED: " & msg & " No figure was changed.": GoTo Finish
    Logp "Civil NX: beam forces of " & ENV_D
    ReadPeaks keys
    For k = 1 To nG
        Set piers = PiersOf(k)
        If piers.Count > 0 And InList(grpList, k) Then
            Set ws = GroupSheetOf(ThisWorkbook, k)
            For i = 1 To 6
                If part = 1 Or part = mFig(i).part Then
                    If UiStopped() Then stopped = True: Exit For
                    why = ""
                    Set fr = FrameOf(ws, i, why)
                    If Not fr Is Nothing Then
                        ReDim files(1 To piers.Count)
                        For j = 1 To piers.Count
                            If UiStopped() Then stopped = True: why = "stopped by the user": Exit For
                            Prog 100 * nDone / (nCap + 1), ws.Name & ": " & mFig(i).key & " " & PierLabel(piers(j))
                            why = Capture(folder, ws, fr, i, k, piers, j, files(j))
                            nDone = nDone + 1
                            If why <> "" Then why = PierLabel(piers(j)) & ": " & why: Exit For
                        Next j
                        If why = "" Then why = PlaceFigure(ws, fr, i, piers, files)
                    End If
                    If why = "" Then nOk = nOk + 1 Else rep = rep & vbCrLf & "  ! group " & k & ", " & mFig(i).title & ": " & why & " (the old figure stays)"
                End If
                If stopped Then Exit For
            Next i
            rep = rep & PeakLine(k, piers, part)
        End If
        If stopped Then Exit For
    Next k
    RunAll = IIf(nOk = nWant And Not stopped, "Done: ", "Finished with problems: ") & nOk & " of " & nWant & " figures placed. Model: " & mTag & ", " & ENV_D & _
             IIf(stopped, vbCrLf & "  Stopped by the user.", "") & vbCrLf & "Largest values in the result table (kN, kN.m), to compare with the figures:" & rep
Finish:
    ' the whole model again; it stays in the result view (post/TABLE gives nothing after 'pre')
    Call Api("POST", "view/CAPTURE", "{""Argument"":{""EXPORT_PATH"":""" & PathJ(folder & "\_view.png") & """,""SET_MODE"":""post"",""SET_HIDDEN"":false," & _
             """ANGLE"":{""HORIZONTAL"":210,""VERTICAL"":25},""ACTIVE"":{""ACTIVE_MODE"":""All""}}}", resp)
    If mResized Then MaximizeCivil
    RestoreSheet
    Prog 100, "Done"
    Exit Function
Fail:
    RunAll = "STOPPED: " & Err.Description & rep
    On Error Resume Next
    If mResized Then MaximizeCivil
    RestoreSheet
End Function

' the six figures: rows of the frame counted from the caption row (the two shear diagrams share one caption)
Private Sub FigList()
    SetFig 1, "FX", "Fx", 0, False, U("Bas\u0131n\u00E7 De\u011Ferleri"), -15, -1, 2, "axial"
    SetFig 2, "MY", "My", 1, False, U("Uzun Y\u00F6n Moment De\u011Ferleri"), -15, -1, 3, "moment long"
    SetFig 3, "MZ", "Mz", 2, True, U("K\u0131sa Y\u00F6n Moment De\u011Ferleri"), -15, -1, 3, "moment short"
    SetFig 4, "VZ", "Fz", 4, False, U("K\u0131sa Y\u00F6n Kesme De\u011Ferleri"), -30, -16, 4, "shear long"
    SetFig 5, "VY", "Fy", 3, True, U("K\u0131sa Y\u00F6n Kesme De\u011Ferleri"), -15, -1, 4, "shear short"
    SetFig 6, "MX", "Mx", 5, False, U("Burulma De\u011Ferleri"), -14, -1, 5, "torsion"
End Sub

Private Sub SetFig(ByVal i As Long, ByVal key As String, ByVal comp As String, ByVal ix As Long, ByVal alongZ As Boolean, ByVal cap As String, ByVal r1 As Long, ByVal r2 As Long, ByVal part As Long, ByVal title As String)
    With mFig(i)
        .key = key: .comp = comp: .ix = ix: .alongZ = alongZ: .cap = cap: .r1 = r1: .r2 = r2: .part = part: .title = title
    End With
End Sub

' ---- the model ----
' project, envelope and pier columns; "" = ready
Private Function LoadModel(ByVal dirPath As String) As String
    Dim t As Object, k As Variant, found As Boolean, nm As Variant, c As Variant, e As Variant, a As Double, first As Boolean
    Set mRaw = CreateObject("Scripting.Dictionary")
    Set mAng = CreateObject("Scripting.Dictionary")
    Set t = Tbl("LCOM-GEN", dirPath)
    If t Is Nothing Then LoadModel = "STOPPED: no load combinations could be read (is Civil NX open, with the analysed seismic bridge model, and is the MAPI connected?).": Exit Function
    mTag = IIf(Len(dirPath) > 0, "tables from " & dirPath, "")
    If mTag = "" Then mTag = ModelTag(Tbl("PJCF", dirPath))
    For Each k In t.keys
        If UCase$(CStr(t(k)("NAME"))) = ENV_D Then found = True
    Next k
    If Not found Then LoadModel = "STOPPED: the open model (" & mTag & ") has no envelope " & ENV_D & ": open the seismic MIDAS_KOPRU model.": Exit Function
    For Each nm In Array("GRUP", "ELEM", "NODE")
        Set t = Tbl(CStr(nm), dirPath)
        If t Is Nothing Then LoadModel = "STOPPED: the table db/" & nm & " could not be read.": Exit Function
        Set mRaw(CStr(nm)) = t
    Next nm
    Set mCols = MIDAS_AYAK.AyakKolonlari(mRaw)
    ' the local axes of a column: one ANGLE for all its elements
    For Each c In mCols
        first = True
        For Each e In Split(c(5), ",")
            If first Then
                a = AngleOf(CStr(e)): first = False
            ElseIf Abs(AngleOf(CStr(e)) - a) > 0.01 Then
                LoadModel = "STOPPED: the elements of " & PierLabel(c) & " have different ANGLE values.": Exit Function
            End If
        Next e
        mAng(c(1) & "|" & c(3)) = a
    Next c
End Function

Private Function AngleOf(ByVal e As String) As Double
    Dim rec As Object
    Set rec = mRaw("ELEM")(e)
    If rec.Exists("ANGLE") Then AngleOf = NumOr0(rec("ANGLE"))
End Function

Private Function PiersOf(ByVal k As Long) As Collection
    Dim c As Variant, out As Collection
    Set out = New Collection
    For Each c In mCols
        If c(0) = k Then out.Add c
    Next c
    Set PiersOf = out
End Function

Private Function GroupMax() As Long
    Dim c As Variant, n As Long
    For Each c In mCols
        If c(0) > n Then n = c(0)
    Next c
    GroupMax = n
End Function

' "P4", with 2 or more columns "P4 K1"
Private Function PierLabel(c As Variant) As String
    PierLabel = CStr(c(2)) & IIf(c(4) >= 2, " K" & c(3), "")
End Function

' HORIZONTAL of the camera: across the local z axis or along it (0 .. 360)
Private Function CamHor(ByVal i As Long, c As Variant) As Double
    Dim h As Double
    h = mAng(c(1) & "|" & c(3)) + IIf(mFig(i).alongZ, 90#, 0#) + CAM_TURN
    CamHor = h - 360# * Int(h / 360#)
End Function

' side of the envelope figure i shows for column c: Min for the axial force of a pier with one column, else both
Private Function SideOf(ByVal i As Long, c As Variant) As String
    SideOf = IIf(mFig(i).ix = 0 And c(4) <= 1, "Min", "All")
End Function

' largest |value| of every element of the envelope: mPeak(elem) = Array(Fx, My, Mz, Fy, Fz, Mx, Fx of the Min side)
Private Sub ReadPeaks(ByVal keys As String)
    Dim side As Variant, body As String, resp As String, root As Object, head As Variant, data As Variant, col(0 To 5) As Long, iE As Long
    Dim j As Long, r As Long, e As String, v As Variant, x As Double, k As Variant
    Set mPeak = CreateObject("Scripting.Dictionary")
    For Each side In Array("max", "min")
        body = "{""Argument"":{""TABLE_NAME"":""F"",""TABLE_TYPE"":""BEAMFORCE"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""}," & _
               """NODE_ELEMS"":{""KEYS"":[" & keys & "]},""LOAD_CASE_NAMES"":[" & QS(ENV_D & "(CB:" & side & ")") & "],""PARTS"":[""PartI"",""PartJ""]}}"
        If Not Api("POST", "post/TABLE", body, resp) Then Err.Raise vbObjectError + 10, , "Beam forces of " & ENV_D & ": " & Left$(resp, 200)
        Set root = ParseJson(resp)
        If root Is Nothing Then Err.Raise vbObjectError + 10, , "Beam forces of " & ENV_D & ": no answer."
        If Not root.Exists("F") Then Err.Raise vbObjectError + 10, , "Beam forces of " & ENV_D & ": no table (has the analysis been run?). " & Left$(resp, 200)
        head = root("F")("HEAD"): data = root("F")("DATA")
        If IsEmpty(data) Then Err.Raise vbObjectError + 10, , "Beam forces of " & ENV_D & ": empty table (has the analysis been run?)."
        For j = 0 To 5: col(j) = 0: Next j
        iE = 0
        For j = 1 To UBound(head)
            Select Case CStr(head(j))
                Case "Elem": iE = j
                Case "Axial": col(0) = j
                Case "Moment-y": col(1) = j
                Case "Moment-z": col(2) = j
                Case "Shear-y": col(3) = j
                Case "Shear-z": col(4) = j
                Case "Torsion": col(5) = j
            End Select
        Next j
        For j = 0 To 5
            If col(j) = 0 Or iE = 0 Then Err.Raise vbObjectError + 10, , "Beam forces of " & ENV_D & ": unexpected columns."
        Next j
        For r = 1 To UBound(data)
            e = CStr(CLng(Val(CStr(data(r)(iE)))))
            If mPeak.Exists(e) Then v = mPeak(e) Else v = Array(0#, 0#, 0#, 0#, 0#, 0#, 0#)
            For j = 0 To 5
                x = Abs(Val(CStr(data(r)(col(j)))))
                If x > v(j) Then v(j) = x
                If j = 0 And side = "min" And x > v(6) Then v(6) = x
            Next j
            mPeak(e) = v
        Next r
    Next side
    For Each k In Split(keys, ",")
        If Not mPeak.Exists(CStr(k)) Then Err.Raise vbObjectError + 10, , "No " & ENV_D & " force for pier element " & k & ": is the model analysed?"
    Next k
End Sub

' largest |value| of figure i on column c, of the side it shows
Private Function PierPeak(c As Variant, ByVal i As Long) As Double
    Dim e As Variant, v As Variant, x As Double, ix As Long
    ix = IIf(SideOf(i, c) = "Min", 6, mFig(i).ix)
    For Each e In Split(c(5), ",")
        v = mPeak(CStr(e))
        If v(ix) > x Then x = v(ix)
    Next e
    PierPeak = x
End Function

Private Function PeakLine(ByVal k As Long, piers As Collection, ByVal part As Long) As String
    Dim i As Long, c As Variant, s As String
    For i = 1 To 6
        If part = 1 Or part = mFig(i).part Then
            s = s & vbCrLf & "  group " & k & ", " & mFig(i).title & " (" & mFig(i).comp & IIf(SideOf(i, piers(1)) = "Min", ", Min", "") & "):"
            For Each c In piers
                s = s & " " & PierLabel(c) & " " & Format$(PierPeak(c, i), "0") & ";"
            Next c
        End If
    Next i
    PeakLine = s
End Function

' ---- captures ----
' DISPLAY and RESULT_GRAPHIC of figure i, side = Min / Max / All of the envelope
Private Function DiagJ(ByVal i As Long, ByVal diagScale As Double, ByVal side As String) As String
    DiagJ = """DISPLAY"":{" & VIEW_OFF & "},""RESULT_GRAPHIC"":{""CURRENT_MODE"":""BeamDiagrams"",""LOAD_CASE_COMB"":{""TYPE"":""CB"",""MINMAX"":" & QS(side) & ",""NAME"":" & QS(ENV_D) & "}," & _
            """COMPONENTS"":{""PART"":""Total"",""COMP"":" & QS(mFig(i).comp) & "}," & _
            """DISPLAY_OPTIONS"":{""FIDELITY"":""5Points"",""FILL"":""Solid"",""SCALE"":" & JNum(diagScale) & "}," & _
            """TYPE_OF_DISPLAY"":{" & ContourJ() & ",""VALUES"":{""OPT_CHECK"":true,""VALUE_EXP"":false,""DECIMAL_PT"":0,""SET_ORIENT"":" & VAL_ANGLE & "},""LEGEND"":{""OPT_CHECK"":false}}," & _
            """OUTPUT_SECT_LOCATION"":{""OPT_BY_MEMBER"":false,""OPT_MAX_MINMAX_ALL"":""AbsMax""}}"
End Function

Private Function BodyOf(ByVal f As String, ByVal i As Long, ByVal hor As Double, ByVal eList As String, ByVal w As Long, ByVal h As Long, ByVal zoom As Long, ByVal diagScale As Double, ByVal side As String) As String
    BodyOf = "{""Argument"":{""EXPORT_PATH"":""" & PathJ(f) & """," & IIf(w > 0, """WIDTH"":" & w & ",""HEIGHT"":" & h & ",", "") & _
             """ZOOM_LEVEL"":" & zoom & ",""ANGLE"":{""HORIZONTAL"":" & JNum(hor) & ",""VERTICAL"":" & JNum(CAM_V) & "},""SET_MODE"":""post"",""SET_HIDDEN"":false," & _
             """ACTIVE"":{""ACTIVE_MODE"":""Active"",""E_LIST"":[" & eList & "]}," & DiagJ(i, diagScale, side) & "}}"
End Function

' the first result view: tells the shape of the Civil NX view and whether the model has results; "" = fine
Private Function FirstView(ByVal folder As String, ByVal keys As String) As String
    Dim f As String, resp As String, pw As Long, ph As Long
    f = folder & "\_view.png"
    Logp "Civil NX: first result view"
    MaximizeCivil
    If Not KillFile(f) Then FirstView = "cannot delete the old image " & f & ".": Exit Function
    If Not Api("POST", "view/CAPTURE", BodyOf(f, 2, 0, keys, 0, 0, 100, 1, "All"), resp) Then
        FirstView = "Civil NX refused the result view (" & Left$(resp, 200) & "): is the model analysed?": Exit Function
    End If
    If Not WaitForFile(f, WAIT_S) Then FirstView = "Civil NX accepted the request, but no image appeared.": Exit Function
    If PngSize(f, pw, ph) Then mAspect = pw / ph Else FirstView = "the image of Civil NX could not be read."
End Function

' pier j of figure i into a PNG file; "" = done
Private Function Capture(ByVal folder As String, ws As Worksheet, fr As Range, ByVal i As Long, ByVal k As Long, piers As Collection, ByVal j As Long, ByRef f As String) As String
    Dim lf As Double, tp As Double, wd As Double, ht As Double, pw As Double, ph As Double, w As Long, h As Long, asp As Double, zoom As Long, resp As String
    Dim c As Variant, q As Variant, sc As Double, mx As Double, x As Double
    c = piers(j)
    f = folder & "\" & PIC_PRE & k & "_" & mFig(i).key & "_" & c(1) & "_" & c(3) & ".png"
    FigureRect ws, fr, i, lf, tp, wd, ht
    PanelSize wd, ht, piers.Count, pw, ph
    CapSize wd, pw, ph, mAspect, w, h
    asp = w / h
    mWm = 0: mHm = c(6)
    zoom = ZoomFor(asp, pw / ph, FILL_H)
    For Each q In piers
        x = PierPeak(q, i)
        If x > mx Then mx = x
    Next q
    sc = BaseScale(pw, ph)
    If mx > 0 Then sc = sc * PierPeak(c, i) / mx
    If sc < 0.01 Then sc = 0.01
    Logp "Civil NX: group " & k & ", " & mFig(i).title & ", " & PierLabel(c) & ", zoom " & zoom
    If Not KillFile(f) Then Capture = "cannot delete the old image " & f: Exit Function
    If Not Api("POST", "view/CAPTURE", BodyOf(f, i, CamHor(i, c), CStr(c(5)), w, h, zoom, sc, SideOf(i, c)), resp) Then Capture = "Civil NX: " & Left$(resp, 200): Exit Function
    mResized = True
    If Not WaitForFile(f, WAIT_S) Then Capture = "Civil NX accepted the request, but no image appeared"
    MaximizeCivil
End Function

' capture size (px) of a panel pw x ph points in a figure wd points wide: never narrower than the Civil NX view, which
' would draw the column small (docs/state/picture-width.md)
Private Sub CapSize(ByVal wd As Double, ByVal pw As Double, ByVal ph As Double, ByVal viewAsp As Double, ByRef w As Long, ByRef h As Long)
    Dim f As Double, a As Double
    f = PX_PT
    If mResW > 0 Then f = mResW / wd
    a = pw / ph
    If viewAsp > a Then a = viewAsp
    h = CLng(ph * f)
    If h < 300 Then h = 300
    If h * a > MAX_PX Then h = CLng(MAX_PX / a)
    w = CLng(h * a)
End Sub

' diagram scale at which the largest value of the group takes its share of the panel
Private Function BaseScale(ByVal pw As Double, ByVal ph As Double) As Double
    Dim x As Double
    x = DIAG_PANEL * pw / 2#
    If x > DIAG_LEN * FILL_H * ph Then x = DIAG_LEN * FILL_H * ph
    BaseScale = x / (FILL_H * ph) / DIAG_W0
End Function

' ---- frames ----
' rows x print columns of figure i on the group sheet; Nothing = no frame (why)
Private Function FrameOf(ws As Worksheet, ByVal i As Long, ByRef why As String) As Range
    Dim r As Long, n As Long, v As Variant, t As String, hit As Long, k As Long
    why = ""
    If ws Is Nothing Then why = "the group has no sheet (ORTA_AYAK)": Exit Function
    If ws.Visible <> xlSheetVisible Then why = "the sheet is hidden": Exit Function
    n = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    v = ws.Range(ws.Cells(1, COL_KIND), ws.Cells(n, COL_CAP)).Value
    For r = 40 To n
        If Not IsError(v(r, 1)) And Not IsError(v(r, 3)) Then
            If CStr(v(r, 1)) = ChrW(&H15E) Then
                t = Trim$(CStr(v(r, 3)))
                If Right$(t, Len(mFig(i).cap)) = mFig(i).cap Then
                    If Not ws.Rows(r).Hidden Then hit = r: k = k + 1
                End If
            End If
        End If
    Next r
    If k = 0 Then why = "no open figure with the caption '..." & mFig(i).cap & "'": Exit Function
    If k > 1 Then why = k & " open figures with the caption '..." & mFig(i).cap & "'": Exit Function
    For r = hit + mFig(i).r1 To hit + mFig(i).r2
        If ws.Rows(r).Hidden Then why = "rows of the figure are hidden (row " & r & ")": Exit Function
    Next r
    Set FrameOf = ws.Range(COL_L & (hit + mFig(i).r1) & ":" & COL_R & (hit + mFig(i).r2))
End Function

' place and size of figure i: this module's own figure when it is there, else the frame. The sheet is active meanwhile
Private Sub FigureRect(ws As Worksheet, fr As Range, ByVal i As Long, ByRef lf As Double, ByRef tp As Double, ByRef wd As Double, ByRef ht As Double)
    Dim o As Shape
    UseSheet ws
    Set o = OwnFigure(ws, i)
    If o Is Nothing Then
        lf = fr.Left: tp = fr.Top: wd = fr.Width: ht = fr.Height
    Else
        lf = o.Left: tp = o.Top: wd = o.Width: ht = o.Height
    End If
End Sub

Private Function OwnFigure(ws As Worksheet, ByVal i As Long) As Shape
    Dim o As Shape
    For Each o In ws.Shapes
        If o.Name = PIC_PRE & mFig(i).key And o.Visible = msoTrue Then Set OwnFigure = o: Exit Function
    Next o
End Function

Private Sub PanelSize(ByVal wd As Double, ByVal ht As Double, ByVal n As Long, ByRef pw As Double, ByRef ph As Double)
    pw = (wd - GAP_PT * (n + 1)) / n
    ph = ht - LABEL_PT - 2 * GAP_PT
End Sub

' the pier pictures files(1..n) as figure i: white frame, one panel per pier with its name, all in one group OS_<key>;
' then the old figure goes. The parts are named by shape ID: the old figure's parts are still there, and equal names cannot
' be grouped. "" = placed; on an error the new parts are taken out again and the old figure stays
Private Function PlaceFigure(ws As Worksheet, fr As Range, ByVal i As Long, piers As Collection, files() As String) As String
    Dim lf As Double, tp As Double, wd As Double, ht As Double, pw As Double, ph As Double, x As Double, j As Long, n As Long, sh As Shape, o As Shape, g As Shape
    Dim nms() As Variant, made As Collection, old As Collection, w0 As Double, h0 As Double, sc As Double, cx As Double, cy As Double, tl As Long, it As Variant
    Set made = New Collection: Set old = New Collection
    On Error GoTo Fail
    FigureRect ws, fr, i, lf, tp, wd, ht
    n = piers.Count
    PanelSize wd, ht, n, pw, ph
    If pw < 10 Or ph < 20 Then PlaceFigure = "the frame is too small": Exit Function
    ' the pictures that go: visible, on an open row and with the centre in the frame, or this module's figure
    For Each o In ws.Shapes
        If o.Visible = msoTrue Then
            If o.Name = PIC_PRE & mFig(i).key Then
                old.Add o
            ElseIf o.Type = msoPicture Or o.Type = msoLinkedPicture Then
                cx = o.Left + o.Width / 2#: cy = o.Top + o.Height / 2#
                tl = o.TopLeftCell.Row
                If cx >= fr.Left And cx <= fr.Left + fr.Width And cy >= fr.Top And cy <= fr.Top + fr.Height And Not ws.Rows(tl).Hidden Then old.Add o
            End If
        End If
    Next o
    ReDim nms(0 To 2 * n)
    Set sh = ws.Shapes.AddShape(msoShapeRectangle, lf, tp, wd, ht)
    made.Add sh
    sh.Fill.ForeColor.RGB = RGB(255, 255, 255)
    sh.Line.ForeColor.RGB = RGB(0, 0, 0): sh.Line.Weight = 0.75
    sh.Shadow.Visible = msoFalse
    sh.Name = PIC_PRE & "T" & sh.ID: nms(0) = sh.Name
    For j = 1 To n
        x = lf + GAP_PT + (j - 1) * (pw + GAP_PT)
        Set sh = ws.Shapes.AddPicture(files(j), msoFalse, msoTrue, x, tp + GAP_PT, -1, -1)
        made.Add sh
        w0 = sh.Width: h0 = sh.Height
        sc = pw / w0                                             ' the panel is filled, the rest is cut off evenly
        If ph / h0 > sc Then sc = ph / h0
        With sh.PictureFormat.Crop
            .PictureWidth = w0 * sc: .PictureHeight = h0 * sc
            .ShapeWidth = pw: .ShapeHeight = ph
            .ShapeLeft = x: .ShapeTop = tp + GAP_PT
            .PictureOffsetX = 0: .PictureOffsetY = 0
        End With
        sh.Name = PIC_PRE & "T" & sh.ID: nms(2 * j - 1) = sh.Name
        Set sh = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, x, tp + GAP_PT + ph, pw, LABEL_PT)
        made.Add sh
        sh.Fill.Visible = msoFalse: sh.Line.Visible = msoFalse
        With sh.TextFrame2
            .MarginLeft = 0: .MarginRight = 0: .MarginTop = 1: .MarginBottom = 0
            .AutoSize = msoAutoSizeNone: .WordWrap = msoFalse
            .TextRange.Text = PierLabel(piers(j))
            .TextRange.Font.Size = 9: .TextRange.Font.Bold = msoTrue
            .TextRange.Font.Fill.ForeColor.RGB = RGB(0, 0, 0)
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        End With
        sh.Left = x: sh.Top = tp + GAP_PT + ph: sh.Width = pw: sh.Height = LABEL_PT
        sh.Name = PIC_PRE & "T" & sh.ID: nms(2 * j) = sh.Name
    Next j
    Set g = ws.Shapes.Range(nms).Group
    Set made = New Collection: made.Add g
    g.LockAspectRatio = msoTrue
    g.Placement = xlMoveAndSize
    g.AlternativeText = mFig(i).title & ", " & ENV_D & ", " & mTag & ", " & Format$(Now, "yyyy-mm-dd hh:nn")
    For Each it In old
        it.Delete
    Next it
    g.Name = PIC_PRE & mFig(i).key
    Exit Function
Fail:
    PlaceFigure = "could not be placed (" & Err.Description & ")"
    On Error Resume Next
    For Each it In made
        it.Delete
    Next it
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

' ---- groups ----
' ticked groups as "1,3"; "" on Cancel or nothing ticked
Private Function AskGroups(ByVal nG As Long) As String
    Dim items() As String, idx() As Long, n As Long, k As Long, s As String, c As Variant, t As String, out As String
    ReDim items(1 To nG): ReDim idx(1 To nG)
    For k = 1 To nG
        t = ""
        For Each c In PiersOf(k)
            If c(3) = 1 Then t = t & IIf(t = "", "", ", ") & c(2)
        Next c
        If t <> "" Then n = n + 1: idx(n) = k: items(n) = k & "   " & t
    Next k
    If n = 0 Then Exit Function
    ReDim Preserve items(1 To n)
    s = UiTicks(U("\u015Eekilleri al\u0131nacak ayak gruplar\u0131n\u0131 i\u015Faretleyin."), items, MSG_TITLE, String$(n, "0"))
    For k = 1 To n
        If Mid$(s, k, 1) = "1" Then out = out & IIf(out = "", "", ",") & idx(k)
    Next k
    AskGroups = out
End Function

Private Function InList(ByVal lst As String, ByVal k As Long) As Boolean
    InList = (Len(lst) = 0) Or (InStr("," & Replace(lst, " ", "") & ",", "," & k & ",") > 0)
End Function

' ---- the plan text ----
Private Function PlanText(ByVal nG As Long) As String
    Dim k As Long, i As Long, s As String, ws As Worksheet, fr As Range, why As String, piers As Collection, c As Variant, n As Long, nf As Long
    Dim lf As Double, tp As Double, wd As Double, ht As Double, pw As Double, ph As Double, zoom As Long, w As Long, h As Long
    s = "PLAN. Model: " & mTag & ", envelope " & ENV_D & vbCrLf
    For k = 1 To nG
        Set piers = PiersOf(k)
        If piers.Count > 0 Then
            Set ws = GroupSheetOf(ThisWorkbook, k)
            For i = 1 To 6
                Set fr = FrameOf(ws, i, why)
                If fr Is Nothing Then
                    s = s & "group " & k & " | " & mFig(i).key & " | NOT MADE: " & why & vbCrLf
                Else
                    FigureRect ws, fr, i, lf, tp, wd, ht
                    PanelSize wd, ht, piers.Count, pw, ph
                    nf = nf + 1
                    s = s & "group " & k & " | " & mFig(i).key & " | " & ws.Name & "!" & fr.Address(False, False) & " | " & Format$(wd, "0") & " x " & Format$(ht, "0") & " pt, " & piers.Count & " panels " & Format$(pw, "0") & " x " & Format$(ph, "0") & " pt" & vbCrLf
                    For Each c In piers
                        n = n + 1
                        mWm = 0: mHm = c(6)
                        CapSize wd, pw, ph, 1.725, w, h
                        zoom = ZoomFor(w / h, pw / ph, FILL_H)
                        s = s & "    " & PierLabel(c) & " " & Format$(c(6), "0.00") & " m, elements " & c(5) & vbCrLf & "    " & BodyShort(BodyOf("C:\T\x.png", i, CamHor(i, c), CStr(c(5)), w, h, zoom, BaseScale(pw, ph), SideOf(i, c))) & vbCrLf
                    Next c
                End If
            Next i
        End If
    Next k
    RestoreSheet
    PlanText = s & "Figures: " & nf & ", views: " & n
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

' ---- the same procedures as in MIDAS_KA_SEKIL ----
Private Function ContourJ() As String
    ContourJ = """CONTOUR"":{""OPT_CHECK"":true,""NUM_OF_COLOR"":" & N_COLOR & ",""COLOR_TYPE"":""rgb"",""OPTIONS"":{""CONTOUR_FILL"":true,""GRADIENT_FILL"":false}}"
End Function

Private Function KillFile(ByVal f As String) As Boolean
    If Len(Dir$(f)) > 0 Then
        On Error Resume Next
        Kill f
        On Error GoTo 0
    End If
    KillFile = (Len(Dir$(f)) = 0)
End Function

Private Function PathJ(ByVal s As String) As String
    PathJ = Replace(s, "\", "\\")
End Function

Private Sub UseSheet(ws As Worksheet)
    On Error Resume Next
    If mPrevSheet Is Nothing Then Set mPrevSheet = ActiveSheet
    If Not ActiveWorkbook Is ThisWorkbook Then ThisWorkbook.Activate
    If Not ActiveSheet Is ws Then ws.Activate
End Sub

Private Sub RestoreSheet()
    On Error Resume Next
    If Not mPrevSheet Is Nothing Then
        If Not ActiveSheet Is mPrevSheet Then mPrevSheet.Activate
    End If
    Set mPrevSheet = Nothing
End Sub

Private Function ZoomFor(ByVal aspect As Double, ByVal frameAsp As Double, ByVal share As Double) As Long
    Dim hv As Double, kw As Double, kh As Double, f As Double, zz As Double
    ZoomFor = 100
    If aspect <= 0 Or frameAsp <= 0 Or share <= 0 Then Exit Function
    If mWm <= 0 And mHm <= 0 Then Exit Function
    hv = mHm
    If mWm / aspect > hv Then hv = mWm / aspect
    hv = hv * FIT_MARGIN                         ' visible height of the whole image at zoom 100
    If aspect >= frameAsp Then                   ' image wider than the cell: the sides are cropped
        kh = hv: kw = hv * frameAsp
    Else                                         ' image taller: top and bottom are cropped
        kw = hv * aspect: kh = hv * aspect / frameAsp
    End If
    f = mWm / kw
    If mHm / kh > f Then f = mHm / kh            ' share of the kept part the box fills at zoom 100
    If f <= 0 Then Exit Function
    zz = 100 + Log(share / f) / ZOOM_RATE
    If zz < 25 Then zz = 25
    If zz > 200 Then zz = 200
    ZoomFor = CLng(zz)
End Function

Private Function PngSize(ByVal f As String, ByRef w As Long, ByRef h As Long) As Boolean
    Dim fn As Integer, b(0 To 23) As Byte
    On Error GoTo Bad
    fn = FreeFile
    Open f For Binary Access Read As #fn
    Get #fn, 1, b
    Close #fn
    If b(1) <> 80 Or b(2) <> 78 Or b(3) <> 71 Then Exit Function      ' "PNG"
    w = ((CLng(b(16)) * 256 + b(17)) * 256 + b(18)) * 256 + b(19)
    h = ((CLng(b(20)) * 256 + b(21)) * 256 + b(22)) * 256 + b(23)
    PngSize = (w > 0 And h > 0)
    Exit Function
Bad:
    On Error Resume Next
    Close #fn
End Function

Private Function Tbl(ByVal t As String, ByVal dirPath As String) As Object
    Dim resp As String, root As Object, k As Variant, f As String, out As Object, part As Object, kk As Variant, base As String
    If Len(dirPath) = 0 Then
        If Not Api("GET", "db/" & t, "", resp) Then Exit Function
        Set root = ParseJson(resp)
        If root Is Nothing Then Exit Function
        For Each k In root.keys
            If UCase$(CStr(k)) = UCase$(t) Then
                If IsObject(root(k)) Then Set Tbl = root(k)
                Exit Function
            End If
        Next k
        Exit Function
    End If
    f = Dir$(dirPath & "\*.json")
    Do While Len(f) > 0
        base = UCase$(Left$(f, Len(f) - 5))
        If base = UCase$(t) Or Right$(base, Len(t) + 1) = "_" & UCase$(t) Then
            Set root = ParseJson(ReadUtf8(dirPath & "\" & f))
            Set part = Nothing
            If Not root Is Nothing Then
                For Each k In root.keys
                    If UCase$(CStr(k)) = UCase$(t) Or UCase$(CStr(k)) = "ASSIGN" Then
                        If IsObject(root(k)) Then Set part = root(k)
                    End If
                Next k
            End If
            If Not part Is Nothing Then
                If out Is Nothing Then Set out = CreateObject("Scripting.Dictionary")
                For Each kk In part.keys
                    If IsObject(part(kk)) Then Set out(kk) = part(kk) Else out(kk) = part(kk)
                Next kk
            End If
        End If
        f = Dir$()
    Loop
    Set Tbl = out
End Function

Private Function ModelTag(t As Object) As String
    Dim k As Variant, rec As Object
    On Error GoTo Quit
    If t Is Nothing Then GoTo Quit
    For Each k In t.keys
        Set rec = t(k)
        If rec.Exists("FILE_NAME") Then ModelTag = CStr(rec("FILE_NAME"))
        If rec.Exists("COMMENT") Then ModelTag = IIf(ModelTag = "", CStr(rec("COMMENT")), ModelTag & " (" & CStr(rec("COMMENT")) & ")")
        Exit For
    Next k
Quit:
    If ModelTag = "" Then ModelTag = "model without project data"
End Function

Private Function Api(ByVal method As String, ByVal ep As String, ByVal body As String, ByRef resp As String) As Boolean
    Api = McApi(method, ep, body, resp)
    If McStatus() = 404 Then McForgetKey
End Function

Private Sub Logp(ByVal msgLine As String)
    If mScripted Then Exit Sub
    On Error Resume Next
    UiLog msgLine
End Sub

Private Sub Prog(ByVal pct As Double, ByVal txt As String)
    If mScripted Then Exit Sub
    On Error Resume Next
    UiProgress pct, txt
End Sub

Private Sub MaximizeCivil()
    Dim h As LongPtr, buf As String, n As Long
    On Error Resume Next
    h = GetWindow(GetDesktopWindow(), 5)          ' GW_CHILD: first top-level window
    Do While h <> 0
        If IsWindowVisible(h) <> 0 Then
            buf = String$(512, vbNullChar)
            n = GetWindowTextW(h, StrPtr(buf), 512)
            If n > 0 Then
                If InStr(1, Left$(buf, n), "MIDAS CIVIL NX", vbTextCompare) = 1 Then ShowWindow h, 3: Exit Sub
            End If
        End If
        h = GetWindow(h, 2)                       ' GW_HWNDNEXT
    Loop
End Sub

Private Function BodyShort(ByVal b As String) As String
    Dim a As Long, e As Long, n As Long
    a = InStr(b, """E_LIST"":[")
    If a > 0 Then
        e = InStr(a, b, "]")
        n = UBound(Split(Mid$(b, a + 10, e - a - 10), ",")) + 1
        b = Left$(b, a + 9) & "<" & n & " elements>" & Mid$(b, e)
    End If
    BodyShort = b
End Function
