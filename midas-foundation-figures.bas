Attribute VB_Name = "MIDAS_TEMEL_SEKIL"
Option Explicit
Private Declare PtrSafe Function GetWindow Lib "user32" (ByVal h As LongPtr, ByVal c As Long) As LongPtr
Private Declare PtrSafe Function GetDesktopWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetWindowTextW Lib "user32" (ByVal h As LongPtr, ByVal s As LongPtr, ByVal n As Long) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal h As LongPtr) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal h As LongPtr, ByVal n As Long) As Long
' ============================================================================
'  MIDAS_TEMEL_SEKIL - pictures of the foundation model open in Civil NX into the figures of the group sheets of the 8'8
'  workbook: the analysis model (page 2) and the footing moments and shears. Owner 2026-12-29
'  (plan: docs/plans/foundation-figures-plan.md).
'
'  Macro window (MAKROLAR) > MIDAS sonuclari > Temel sekilleri, or MIDAS_TEMEL_SEKIL_AL. Fields: sekil (all / model /
'  moments / shears), res (picture width; automatic = PX_PT / PX_RES pixels per point of the frame).
'  Reads db/PJCF, LCOM-GEN, GRUP, ELEM and NODE and changes only the view: nothing is written to the model.
'
'  The open model decides what is filled:
'    a MIDAS_TEMEL model: the sheet of ITS group only (group name in the project comment, compared with T_GRUP_TABLO):
'      foundation model and 12 result pictures. Two pictures per figure page: moments ALT above UST, shears across the
'      bridge above along the bridge.
'    a MIDAS_KOPRU bridge model with pile foundations: only the common model picture of page 2, on every group sheet, and
'      only when T_KKZE_SAYFA is not 0 (KKZE choice of AKIS row T-15). Shown: the part of the bridge within COMMON_R m of
'      the group's first pier found in the model (groups SG_KAZIK_<pier> / SG_TEMEL_<pier>).
'  Page 2 without KKZE: the foundation model takes the whole page (rows 36 to 1 above the caption); with KKZE the lower
'  part (23 to 1), the common model above it. TEMEL_GRUP shows / hides and fits the pictures when the choice changes.
'  The pile moment diagrams are not made: they are not in the first phase report of 8'8 (owner 2026-12-29).
'
'  Results: Dayanim = ENV_STR, Deprem = ENV_DEP, the envelopes over all piers of the group (MIDAS_TEMEL 2026-12-29a). A
'  model without them but with the envelopes of one pier only (ENV_STR_<pier>, critical pier) uses those; with several
'  piers the picture is not made and the report asks for a rebuild. Shown over the whole footing as in MIDAS_KA_SEKIL
'  (owner): contour + values, average nodal, local axes. Civil NX prints one value per plate, the largest of its nodes'
'  averages (compared with post/TABLE 2026-12-31). Left out: the plates on the pile heads (group KAZIK_RJT) and those under
'  the columns (AYAK_BAG); the value at a node on their edge still averages all its plates.
'  Components: along the bridge = X of the model (footing Boy), across = Y (En); Mxx / Vxx when that is the plates' local
'  x, else Myy / Vyy. Faces: local z is up; tension at the top (UST) = the Min side, at the bottom (ALT) = the Max side,
'  as measured for MIDAS_KA_SEKIL; plates with local z down turn it round. Shears: the largest absolute value.
'  Camera: footing from above, the bridge direction upwards, the cap direction across the page.
'
'  Frames: found from the figure's caption (column AG of an open row, AE = S-cedilla) and the rows above it (FigList); a
'  closed page is skipped. A picture of this module (TS_<key>) keeps the place and size the owner gave it, except the
'  model picture when it no longer fits its part of the page. The new picture is put in first, then the old ones whose
'  centre is in the frame go. A picture that cannot be made leaves the old one and is named in the report. Hidden objects
'  are never touched.
'  Value font: the size set in Civil NX (Display Option) is used, in pixels; the API has no font setting. A larger capture
'  therefore gives smaller numbers: PX_RES pixels per point, and at least PX_M per metre of footing, keep them apart beside
'  the pile squares, where the plates are about 0.4 m wide (strips of 0.2 m stay tight). A coarse footing mesh gives fewer values (mesh size field of the Temel modeli tool).
'  Result pictures stand PAD_X / PAD_Y pt inside their frame, as the pictures of the template did.
'  Test entries: MIDAS_TEMEL_SEKIL_PLAN, MIDAS_TEMEL_SEKIL_PLACETEST, MIDAS_TEMEL_SEKIL_RUN.
' ============================================================================

Private Const SCRIPT_ID As String = "midas-foundation-figures"
Private Const SCRIPT_VERSION As String = "2026-12-31a"
Private Const SCRIPT_CHANGELOG As String = "New: foundation model and footing moment / shear pictures (ENV_STR, ENV_DEP) of the open MIDAS_TEMEL model into the figures of its group sheet; common model picture from the bridge model when AKIS has KKZE"
Private Const SCRIPT_NEEDS As String = "midas-core"   ' UPDATE adds this module when the workbook lacks it
' macro-window row(s) of this module (PANEL reads them): order|group|title|macro|sheet|text|fields[|modules]
'@TOOL 87|MIDAS sonu\u00E7lar\u0131|Temel \u015Fekilleri|MIDAS_TEMEL_SEKIL_AL||Civil NX'te a\u00E7\u0131k, analizi yap\u0131lm\u0131\u015F temel modelinden (MIDAS_TEMEL) model g\u00F6r\u00FCnt\u00FCs\u00FCn\u00FC ve temel moment / kesme \u015Fekillerini (ENV_STR, ENV_DEP) al\u0131r, o grubun sayfas\u0131na yerle\u015Ftirir. KKZE varsa ve a\u00E7\u0131k model k\u00F6pr\u00FC modeliyse yaln\u0131z ortak model \u015Feklini al\u0131r. Modele bir \u015Fey yazmaz.|sekil~\u015Eekiller~c~Hepsi/Model/Momentler/Kesmeler;res~\u00C7\u00F6z\u00FCn\u00FCrl\u00FCk (px)~c~Otomatik/4000 px/3000 px/2000 px

Private Const MSG_TITLE As String = "MIDAS_TEMEL_SEKIL"
Private Const FND_ID As String = "MIDAS-FOUNDATION-BUILD"      ' PJCF comment of a MIDAS_TEMEL model (capitals)
Private Const BR_ID As String = "MIDAS-BRIDGE-BUILD"           ' and of a MIDAS_KOPRU model
Private Const ENV_S As String = "ENV_STR"                      ' Dayanim
Private Const ENV_D As String = "ENV_DEP"                      ' Deprem
Private Const N_GTAB As String = "T_GRUP_TABLO"
Private Const N_GROUP As String = "T_GRUP_NO"
Private Const N_PIERS As String = "G_AYAK_TABLOSU"
Private Const N_KKZE As String = "T_KKZE_SAYFA"                ' INPUT cell: 0 = no KKZE, page 2 without the common model
Private Const M_CHAIN As String = "M_TEMEL_ZINCIR"
Private Const GROUP_TPL As String = "SABLON_TEMEL"
Private Const PIC_PRE As String = "TS_"
Private Const KEY_MODEL As String = "MODEL"
Private Const KEY_COMMON As String = "ORTAK"
Private Const N_FIG As Long = 14
Private Const COL_L As String = "B", COL_R As String = "X"     ' print columns of a figure
Private Const COL_KIND As Long = 31, COL_CAP As Long = 33      ' AE (figure / table), AG (caption text)
Private Const N_COLOR As Long = 12
Private Const VAL_ANGLE As Long = 30                ' text angle of the values in degrees (owner 2026-12-22); Civil NX draws a negative angle as 0
Private Const PX_PT As Double = 3                   ' capture pixels per point of the frame, res = automatic: model pictures
Private Const PX_RES As Double = 5                  ' and result pictures (owner 2026-12-25: the numbers must not touch each other)
Private Const PX_M As Double = 100                  ' result pictures: at least this many pixels per metre of footing (measured 2026-12-31)
Private Const PAD_X As Double = 10, PAD_Y As Double = 13   ' pt free round a result picture in its frame
Private Const CAM_MODEL_H As Double = 210, CAM_MODEL_V As Double = 25
Private Const CAM_PLAN_H As Double = 90             ' from above: X (along the bridge) up the page, Y (cap) across it
Private Const FILL_RES As Double = 0.94             ' share of the frame the footing fills
Private Const FILL_MODEL As Double = 0.92
Private Const COMMON_R As Double = 40               ' m in plan round the pier shown in the common model picture
Private Const FIT_MARGIN As Double = 1.15           ' zoom 100 = projected box x 1.15 (measured 2026-11-20)
Private Const ZOOM_RATE As Double = 0.0203
Private Const WAIT_S As Long = 30
Private Const MAX_PX As Long = 8000
Private Const VIEW_OFF As String = """NODE"":{""NODE"":false},""LOAD"":{""NODAL_LOAD"":false,""PRESSURE_LOAD"":false,""NODAL_BODY_FORCE"":false,""BEAM_LOAD"":false},""BOUNDARY"":{""RIGID_LINK"":false,""ELASTIC_LINK"":false,""SUPPORT"":false,""POINT_SPRING"":false}"

Private Type TFig
    key As String           ' MODEL, ORTAK, BSA BSU ... (direction, state, face)
    kind As Long            ' 1 foundation model, 2 common model, 3 result
    cap As String           ' end of the caption text (without 'Durumu' and '(Ortak Model)')
    r1 As Long              ' rows of the frame, from the caption row
    r2 As Long
    part As Long            ' window field sekil: 2 model, 3 moments, 4 shears
    q As String             ' M or V
    alongX As Boolean       ' along the bridge
    top As Boolean          ' moment: tension at the top face
    env As String           ' ENV_S / ENV_D
    title As String
End Type

Private mFig(1 To N_FIG) As TFig
Private mRaw As Object, mXYZ As Object, mGrp As Object, mComb As Object, mSets As Object
Private mTag As String, mComment As String, mTitle As String, mBridge As Boolean, mGroupNo As Long
Private mLocX As String, mZUp As Boolean
Private mScripted As Boolean, mLog As String, mPrevSheet As Object, mResized As Boolean
Private mResW As Long, mAspect As Double, mWm As Double, mHm As Double, mD As Double, mCr As Double, mCu As Double

' ============================================================================
Public Sub MIDAS_TEMEL_SEKIL_AL()
    Dim s As String, res As Long
    Select Case UiIdx("res", 1)
        Case 2: res = 4000
        Case 3: res = 3000
        Case 4: res = 2000
    End Select
    s = RunAll(UiIdx("sekil", 1), res, True, "", False)
    UiMsg s, IIf(Left$(s, 5) = "Done:", vbInformation, vbExclamation), MSG_TITLE
End Sub

' scripted: live captures without questions. part 1 all, 2 model, 3 moments, 4 shears; resWidth 0 = automatic
Public Sub MIDAS_TEMEL_SEKIL_RUN(ByVal reportFile As String, Optional ByVal part As Long = 1, Optional ByVal resWidth As Long = 0)
    WriteUtf8 reportFile, RunAll(part, resWidth, False, "", False)
End Sub

' the plan: frames and request bodies; nothing is captured. tableDir "" = the open model, else a folder of saved db tables;
' grp > 0 = the sheet of that group whatever group the model names (test with the tables of another workbook)
Public Function MIDAS_TEMEL_SEKIL_PLAN(Optional ByVal tableDir As String = "", Optional ByVal reportFile As String = "", Optional ByVal grp As Long = 0) As String
    MIDAS_TEMEL_SEKIL_PLAN = RunAll(1, 0, False, tableDir, True, grp)
    If Len(reportFile) > 0 Then WriteUtf8 reportFile, MIDAS_TEMEL_SEKIL_PLAN
End Function

' test without a model: the image file img into every figure of the sheet of group grp, through the path of a capture
Public Function MIDAS_TEMEL_SEKIL_PLACETEST(ByVal grp As Long, ByVal img As String, Optional ByVal reportFile As String = "", Optional ByVal part As Long = 1) As String
    Dim s As String, i As Long, n As Long, ws As Worksheet, fr As Range, why As String
    On Error GoTo Fail
    mScripted = True: mLog = ""
    FigList
    Set mSets = Nothing
    Set ws = GroupSheetOf(ThisWorkbook, grp)
    For i = 1 To N_FIG
        If part = 1 Or part = mFig(i).part Then
            why = ""
            If mFig(i).kind = 2 And Not KkzeOn() Then
                s = s & vbCrLf & "  - " & mFig(i).key & ": not in the report (no KKZE)"
            Else
                Set fr = FrameOf(ws, i, why)
                If Not fr Is Nothing Then why = PlaceFigure(ws, fr, i, img)
                If why = "" Then n = n + 1 Else s = s & vbCrLf & "  ! " & mFig(i).key & ": " & why
            End If
        End If
    Next i
    s = "placed " & n & s
Quit:
    RestoreSheet
    MIDAS_TEMEL_SEKIL_PLACETEST = s
    If Len(reportFile) > 0 Then WriteUtf8 reportFile, s
    Exit Function
Fail:
    s = "STOPPED: " & Err.Description
    Resume Quit
End Function

' ============================================================================
Private Function RunAll(ByVal part As Long, ByVal pxW As Long, ByVal ask As Boolean, ByVal tableDir As String, ByVal planOnly As Boolean, Optional ByVal forceGrp As Long = 0) As String
    Dim msg As String, i As Long, k As Long, k1 As Long, k2 As Long, nWant As Long, nOk As Long, nDone As Long, s As String, rep As String
    Dim folder As String, ws As Worksheet, why As String, stopped As Boolean, resp As String, isPost As Boolean, post As Boolean, first As Boolean
    On Error GoTo Fail
    mScripted = Not ask: mLog = "": mResW = pxW: mAspect = 0: mResized = False
    If part < 1 Or part > 4 Then part = 1
    FigList
    If Len(tableDir) = 0 Then
        If Not McGetKey(ThisWorkbook, ask, MSG_TITLE) Then RunAll = "STOPPED: no MAPI key: nothing was captured.": Exit Function
        Logp "Civil NX: model, groups, combinations"
    End If
    msg = LoadModel(tableDir, forceGrp)
    If msg <> "" Then RunAll = msg: Exit Function
    If mBridge Then
        If Not KkzeOn() Then RunAll = "STOPPED: the open model is the bridge model (" & mTag & "). Without KKZE page 2 shows only the foundation model: open the MIDAS_TEMEL model of a group.": Exit Function
        k1 = 1: k2 = GroupMax()
    Else
        k1 = mGroupNo: k2 = mGroupNo
    End If
    If planOnly Then RunAll = PlanText(k1, k2): Exit Function
    If Len(tableDir) > 0 Then RunAll = "STOPPED: a table folder only gives the plan (MIDAS_TEMEL_SEKIL_PLAN).": Exit Function
    For k = k1 To k2
        If Not GroupSheetOf(ThisWorkbook, k) Is Nothing Then
            For i = 1 To N_FIG
                If Wanted(i, part) Then nWant = nWant + 1
            Next i
        End If
    Next k
    If nWant = 0 Then RunAll = "STOPPED: no figure to make with this model (" & mTag & ") and this choice.": Exit Function
    If ask Then
        s = "Model: " & mTag & vbCrLf & IIf(mBridge, "The common model picture of " & nWant & " group sheets", nWant & " pictures on the sheet '" & GroupSheetOf(ThisWorkbook, k1).Name & "'") & "." & vbCrLf & _
            "The Civil NX window changes size for each view and is maximized again." & vbCrLf & _
            "The pictures in these figures are replaced." & vbCrLf & vbCrLf & _
            "Set the font size of the values in Civil NX first (Display Option): the figures use it." & vbCrLf & vbCrLf & "Continue?"
        If UiMsg(s, vbOKCancel + vbQuestion, MSG_TITLE) <> vbOK Then RunAll = "Stopped: nothing was captured.": Exit Function
    End If
    folder = Environ$("TEMP") & "\Bridge_TEMEL_SEKIL"
    MakeDir folder
    first = True
    ' FigList has the model pictures first: one change from the model view to the result view
    For k = k1 To k2
        Set ws = GroupSheetOf(ThisWorkbook, k)
        If Not ws Is Nothing Then
            For i = 1 To N_FIG
                If Wanted(i, part) Then
                    If UiStopped() Then stopped = True: Exit For
                    post = (mFig(i).kind = 3)
                    why = ""
                    ' one view first: its shape, and Civil NX drops the zoom of the capture that changes the view
                    If first Or post <> isPost Then
                        msg = FirstView(folder, post)
                        If msg <> "" Then
                            rep = rep & vbCrLf & "  ! " & msg & IIf(post, " The result pictures were not made, the old ones stay.", "")
                            If first Or post Then stopped = False: GoTo Summary
                        End If
                        first = False: isPost = post
                    End If
                    Prog 100 * nDone / (nWant + 1), ws.Name & ": " & mFig(i).title
                    why = DoFigure(folder, ws, i, k)
                    nDone = nDone + 1
                    If why = "" Then nOk = nOk + 1 Else rep = rep & vbCrLf & "  ! " & ws.Name & ", " & mFig(i).title & ": " & why & " (the old picture stays)"
                End If
            Next i
        End If
        If stopped Then Exit For
    Next k
Summary:
    RunAll = IIf(nOk = nWant And Not stopped, "Done: ", "Finished with problems: ") & nOk & " of " & nWant & " pictures placed. Model: " & mTag & "." & _
             IIf(stopped, vbCrLf & "  Stopped by the user.", "") & rep & mLog
    ' the whole model again; after result pictures it stays in the result view (post/TABLE gives nothing after 'pre')
    Call Api("POST", "view/CAPTURE", "{""Argument"":{""EXPORT_PATH"":""" & PathJ(folder & "\_view.png") & """,""SET_MODE"":""" & IIf(isPost, "post", "pre") & """,""SET_HIDDEN"":false," & _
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

' figure i is made with the open model and the window choice part
Private Function Wanted(ByVal i As Long, ByVal part As Long) As Boolean
    If part <> 1 And part <> mFig(i).part Then Exit Function
    Wanted = (mBridge = (mFig(i).kind = 2))
End Function

' the pictures: rows of the frame counted from the caption row; two pictures share the caption of a result page
Private Sub FigList()
    Dim n As Long, d As Long, e As Long, dirT As String, st As String, cap As String
    SetFig n, KEY_COMMON, 2, "Temel Analiz Modeli", -36, -24, 2, "", False, False, "", "common model"
    SetFig n, KEY_MODEL, 1, "Temel Analiz Modeli", -36, -1, 2, "", False, False, "", "foundation model"
    For d = 1 To 2
        For e = 1 To 2
            dirT = IIf(d = 1, U("K\u00F6pr\u00FC Boyuna Y\u00F6n "), U("K\u00F6pr\u00FC Enine Y\u00F6n "))
            st = IIf(e = 1, U("Dayan\u0131m "), "Deprem ")
            cap = dirT & st & U("Moment De\u011Ferleri")
            SetFig n, "M" & IIf(d = 1, "B", "E") & IIf(e = 1, "S", "D") & "_A", 3, cap, -36, -20, 3, "M", (d = 1), False, IIf(e = 1, ENV_S, ENV_D), "moment " & IIf(d = 1, "along", "across") & ", " & IIf(e = 1, ENV_S, ENV_D) & ", bottom"
            SetFig n, "M" & IIf(d = 1, "B", "E") & IIf(e = 1, "S", "D") & "_U", 3, cap, -17, -1, 3, "M", (d = 1), True, IIf(e = 1, ENV_S, ENV_D), "moment " & IIf(d = 1, "along", "across") & ", " & IIf(e = 1, ENV_S, ENV_D) & ", top"
        Next e
    Next d
    For e = 1 To 2
        cap = U("K\u00F6pr\u00FC Enine ve Boyuna Y\u00F6n ") & IIf(e = 1, U("Dayan\u0131m "), "Deprem ") & U("Kesme De\u011Ferleri")
        SetFig n, "V" & IIf(e = 1, "S", "D") & "_E", 3, cap, -36, -20, 4, "V", False, False, IIf(e = 1, ENV_S, ENV_D), "shear across, " & IIf(e = 1, ENV_S, ENV_D)
        SetFig n, "V" & IIf(e = 1, "S", "D") & "_B", 3, cap, -17, -1, 4, "V", True, False, IIf(e = 1, ENV_S, ENV_D), "shear along, " & IIf(e = 1, ENV_S, ENV_D)
    Next e
    ' SetFig order: 1 = common model, 2 = foundation model. With KKZE the common model stands above the foundation model
    If KkzeOn() Then mFig(2).r1 = -23
End Sub

Private Sub SetFig(ByRef n As Long, ByVal key As String, ByVal kind As Long, ByVal cap As String, ByVal r1 As Long, ByVal r2 As Long, ByVal part As Long, ByVal q As String, ByVal alongX As Boolean, ByVal top As Boolean, ByVal env As String, ByVal title As String)
    n = n + 1
    With mFig(n)
        .key = key: .kind = kind: .cap = cap: .r1 = r1: .r2 = r2: .part = part: .q = q: .alongX = alongX: .top = top: .env = env: .title = title
    End With
End Sub

' the KKZE choice of the workbook (T_KKZE_SAYFA, 0 = none); a workbook without the name keeps both pictures
Private Function KkzeOn() As Boolean
    Dim v As Variant
    KkzeOn = True
    On Error Resume Next
    v = ThisWorkbook.Names(N_KKZE).RefersToRange.Cells(1, 1).Value
    If Err.Number = 0 Then KkzeOn = (CStr(v) <> "0")
End Function

' ---- the model ----
' project, groups, envelopes, plates; "" = ready
Private Function LoadModel(ByVal dirPath As String, ByVal forceGrp As Long) As String
    Dim t As Object, k As Variant, nm As Variant, rec As Object, el As Variant, why As String
    Set mRaw = CreateObject("Scripting.Dictionary")
    Set mXYZ = CreateObject("Scripting.Dictionary")
    Set mGrp = CreateObject("Scripting.Dictionary")
    Set mComb = CreateObject("Scripting.Dictionary")
    Set mSets = CreateObject("Scripting.Dictionary")
    mComment = "": mTitle = "": mBridge = False: mGroupNo = 0
    Set t = Tbl("PJCF", dirPath)
    If t Is Nothing Then LoadModel = "STOPPED: the project data could not be read (is Civil NX open, with a model, and is the MAPI connected?).": Exit Function
    mTag = ModelTag(t)
    For Each k In t.keys
        If t(k).Exists("COMMENT") Then mComment = UCase$(CStr(t(k)("COMMENT")))
        If t(k).Exists("TITLE") Then mTitle = CStr(t(k)("TITLE"))
        Exit For
    Next k
    If InStr(mComment, BR_ID) > 0 Then
        mBridge = True
    ElseIf InStr(mComment, FND_ID) = 0 Or InStr(mComment, " FOUNDATION") = 0 Then
        LoadModel = "STOPPED: the open model (" & mTag & ") is not a foundation model of MIDAS_TEMEL.": Exit Function
    End If
    Set t = Tbl("LCOM-GEN", dirPath)
    If Not t Is Nothing Then
        For Each k In t.keys
            mComb(UCase$(CStr(t(k)("NAME")))) = CStr(t(k)("NAME"))
        Next k
    End If
    For Each nm In Array("GRUP", "NODE", "ELEM")
        Set t = Tbl(CStr(nm), dirPath)
        If t Is Nothing Then LoadModel = "STOPPED: the table db/" & nm & " could not be read.": Exit Function
        Set mRaw(CStr(nm)) = t
    Next nm
    For Each k In mRaw("GRUP").keys
        Set rec = mRaw("GRUP")(k)
        If rec.Exists("E_LIST") Then
            If IsObject(rec("E_LIST")) Then
                Set mGrp(UCase$(CStr(rec("NAME")))) = rec("E_LIST")
            Else
                el = rec("E_LIST")
                If IsArray(el) Then mGrp(UCase$(CStr(rec("NAME")))) = el
            End If
        End If
    Next k
    For Each k In mRaw("NODE").keys
        Set rec = mRaw("NODE")(k)
        mXYZ(CStr(k)) = Array(CDbl(rec("X")), CDbl(rec("Y")), CDbl(rec("Z")))
    Next k
    If mBridge Then Exit Function
    If forceGrp > 0 Then mGroupNo = forceGrp Else mGroupNo = GroupOfModel(why)
    If mGroupNo = 0 Then LoadModel = why: Exit Function
    If GroupSheetOf(ThisWorkbook, mGroupNo) Is Nothing Then LoadModel = "STOPPED: group " & mGroupNo & " of the open model (" & mTag & ") has no sheet in this workbook (TEMEL_GRUP makes it).": Exit Function
    LoadModel = MakeSets()
End Function

' the group of T_GRUP_TABLO the model was built for: its name stands in the project comment as '; <name> KAZIKLI'. The
' comment is cut at 80 characters: then the project title '<bridge> <name>' decides (the longest name it ends with).
' 0 = none (why)
Private Function GroupOfModel(ByRef why As String) As Long
    Dim v As Variant, r As Long, a As String, p As Long, n As Long, nm As String, hit As Long, lst As String, best As Long, tl As String
    p = InStrRev(mComment, ";")
    If p > 0 And Right$(mComment, 8) = " KAZIKLI" Then a = Plain(Mid$(mComment, p + 1, Len(mComment) - p - 8))
    tl = Plain(mTitle)
    v = ThisWorkbook.Names(N_GTAB).RefersToRange.Value
    For r = 1 To UBound(v, 1)
        If Not IsError(v(r, 1)) And Not IsError(v(r, 2)) Then
            If IsNumeric(v(r, 1)) And Not IsEmpty(v(r, 1)) And Len(CStr(v(r, 2))) > 0 Then
                nm = Plain(CStr(v(r, 2)))
                lst = lst & IIf(lst = "", "", "; ") & CStr(v(r, 2))
                If Len(a) > 0 Then
                    If nm = a Then n = n + 1: hit = CLng(v(r, 1))
                ElseIf Len(nm) > best And Right$(tl, Len(nm)) = nm Then
                    best = Len(nm): n = 1: hit = CLng(v(r, 1))
                End If
            End If
        End If
    Next r
    If n = 1 Then GroupOfModel = hit: Exit Function
    why = "STOPPED: the group of the open model (" & mTag & ") " & IIf(n = 0, "is not in", "stands " & n & " times in") & " this workbook (groups: " & lst & ")."
End Function

' letters, digits, comma and hyphen in capitals: 'P24, P26-P32' and 'P24,P26-P32' are the same group
Private Function Plain(ByVal s As String) As String
    Dim i As Long, c As String, o As String
    s = UCase$(s)
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If (c >= "A" And c <= "Z") Or (c >= "0" And c <= "9") Or c = "," Or c = "-" Then o = o & c
    Next i
    Plain = o
End Function

' node sets ALL and FOOT (footing plates shown in the results), local axes of the plates; "" = ready
Private Function MakeSets() As String
    Dim d As Object, k As Variant, off As Object, g As Variant, e As Variant, nds As Variant, eL As String, n As Long, j As Long
    Dim a As Variant, b As Variant, c As Variant, cr As Double, nX As Long, nY As Long, nUp As Long, nDn As Long
    Set d = CreateObject("Scripting.Dictionary")
    For Each k In mXYZ.keys: d(k) = 1: Next k
    Set mSets("ALL") = d
    If Not mGrp.Exists("TEMEL") Then MakeSets = "STOPPED: the open model (" & mTag & ") has no group TEMEL.": Exit Function
    Set off = CreateObject("Scripting.Dictionary")
    For Each g In Array("KAZIK_RJT", "AYAK_BAG")
        If mGrp.Exists(g) Then
            For Each e In mGrp(g)
                off(CStr(CLng(e))) = 1
            Next e
        Else
            mLog = mLog & vbCrLf & "  ! the model has no group " & g & ": its plates are not left out."
        End If
    Next g
    Set d = CreateObject("Scripting.Dictionary")
    For Each e In mGrp("TEMEL")
        If mRaw("ELEM").Exists(CStr(CLng(e))) Then
            nds = NodesOf(CStr(CLng(e)))
            If UBound(nds) >= 2 Then
                a = mXYZ(CStr(nds(0))): b = mXYZ(CStr(nds(1))): c = mXYZ(CStr(nds(2)))
                If Abs(b(0) - a(0)) >= Abs(b(1) - a(1)) Then nX = nX + 1 Else nY = nY + 1
                cr = (b(0) - a(0)) * (c(1) - a(1)) - (b(1) - a(1)) * (c(0) - a(0))
                If cr > 0 Then nUp = nUp + 1 Else nDn = nDn + 1
                ' the frame is the whole footing, also when edge plates are left out
                For j = 0 To UBound(nds): d(CStr(nds(j))) = 1: Next j
                If Not off.Exists(CStr(CLng(e))) Then eL = eL & IIf(eL = "", "", ",") & CLng(e): n = n + 1
            End If
        End If
    Next e
    If n = 0 Then MakeSets = "STOPPED: no footing plate is left outside KAZIK_RJT and AYAK_BAG (footing mesh too coarse).": Exit Function
    If (nX > 0 And nY > 0) Or (nUp > 0 And nDn > 0) Then MakeSets = "STOPPED: the footing plates have different local axes: one picture cannot show one direction.": Exit Function
    mLocX = IIf(nX > 0, "X", "Y"): mZUp = (nUp > 0)
    Set mSets("FOOT") = d: mSets("FOOT#E") = eL: mSets("FOOT#N") = n
End Function

' node numbers of an element as a 0-based array, empty places left out
Private Function NodesOf(ByVal e As String) As Variant
    Dim v As Variant, x As Variant, a() As Long, n As Long
    ReDim a(0 To 7)
    n = -1
    For Each x In mRaw("ELEM")(e)("NODE")
        If NumOr0(x) > 0 And n < 7 Then
            If mXYZ.Exists(CStr(CLng(NumOr0(x)))) Then n = n + 1: a(n) = CLng(NumOr0(x))
        End If
    Next x
    If n < 0 Then n = 0
    ReDim Preserve a(0 To n)
    v = a
    NodesOf = v
End Function

' the envelope of a state: over all piers, or that of the only pier the model has; "" = none (why)
Private Function EnvOf(ByVal env As String, ByRef why As String) As String
    Dim k As Variant, n As Long, lst As String
    If mComb.Exists(env) Then EnvOf = CStr(mComb(env)): Exit Function
    For Each k In mComb.keys
        If Left$(CStr(k), Len(env) + 1) = env & "_" Then n = n + 1: EnvOf = CStr(mComb(k)): lst = lst & IIf(lst = "", "", ", ") & mComb(k)
    Next k
    If n = 1 Then Exit Function
    EnvOf = ""
    If n = 0 Then why = "the model has no envelope " & env Else why = "the model has only the envelopes of single piers (" & lst & "): build it again with MIDAS_TEMEL 2026-12-29a or later"
End Function

' the elements round the first pier of group k found in the bridge model: node set and element list C<k>; "" = ready
Private Function CommonSet(ByVal k As Long) As String
    Dim gn As Range, pt As Range, r As Long, nm As String, g As Variant, e As Variant, nds As Variant, j As Long, p As Variant, n As Long, sx As Double, sy As Double
    Dim d As Object, eL As String, inside As Boolean, lst As String, kk As Variant
    If mSets.Exists("C" & k) Then Exit Function
    Set gn = ThisWorkbook.Names(N_GROUP).RefersToRange
    Set pt = ThisWorkbook.Names(N_PIERS).RefersToRange
    For r = 1 To gn.Rows.Count
        If CStr(gn.Cells(r, 1).Value) = CStr(k) Then
            nm = UCase$(Trim$(CStr(gn.Worksheet.Cells(gn.Row + r - 1, pt.Column).Value)))
            lst = lst & IIf(lst = "", "", ", ") & nm
            For Each g In Array("SG_TEMEL_" & nm, "SG_KAZIK_" & nm)
                If n = 0 And mGrp.Exists(g) Then
                    For Each e In mGrp(g)
                        If mRaw("ELEM").Exists(CStr(CLng(e))) Then
                            For Each p In NodesOf(CStr(CLng(e)))
                                If mXYZ.Exists(CStr(p)) Then sx = sx + mXYZ(CStr(p))(0): sy = sy + mXYZ(CStr(p))(1): n = n + 1
                            Next p
                        End If
                    Next e
                End If
            Next g
        End If
        If n > 0 Then Exit For
    Next r
    If n = 0 Then CommonSet = "the bridge model has no foundation of the piers of this group (" & lst & "; groups SG_TEMEL_<pier>)": Exit Function
    sx = sx / n: sy = sy / n
    Set d = CreateObject("Scripting.Dictionary")
    For Each kk In mRaw("ELEM").keys
        nds = NodesOf(CStr(kk)): inside = True
        For j = 0 To UBound(nds)
            If Not mXYZ.Exists(CStr(nds(j))) Then inside = False: Exit For
            p = mXYZ(CStr(nds(j)))
            If (p(0) - sx) ^ 2 + (p(1) - sy) ^ 2 > COMMON_R ^ 2 Then inside = False: Exit For
        Next j
        If inside Then
            eL = eL & IIf(eL = "", "", ",") & CStr(kk)
            For j = 0 To UBound(nds): d(CStr(nds(j))) = 1: Next j
        End If
    Next kk
    Set mSets("C" & k) = d: mSets("C" & k & "#E") = eL
End Function

' ---- requests ----
' camera, node set, elements and display part of figure i; "" = ready, else why it is not made
Private Function ViewOf(ByVal i As Long, ByVal k As Long, ByRef key As String, ByRef hor As Double, ByRef vert As Double, ByRef eList As String, ByRef extra As String, ByRef share As Double) As String
    Dim env As String, comp As String, mm As String, why As String
    Select Case mFig(i).kind
        Case 1
            key = "ALL": hor = CAM_MODEL_H: vert = CAM_MODEL_V: eList = "": share = FILL_MODEL
            extra = """DISPLAY"":{" & VIEW_OFF & "}"
        Case 2
            ViewOf = CommonSet(k)
            If ViewOf <> "" Then Exit Function
            key = "C" & k: hor = CAM_MODEL_H: vert = CAM_MODEL_V: eList = CStr(mSets(key & "#E")): share = FILL_MODEL
            extra = """DISPLAY"":{" & VIEW_OFF & "}"
        Case Else
            env = EnvOf(mFig(i).env, why)
            If env = "" Then ViewOf = why: Exit Function
            key = "FOOT": hor = CAM_PLAN_H: vert = 90: eList = CStr(mSets("FOOT#E")): share = FILL_RES
            comp = mFig(i).q & IIf(mFig(i).alongX = (mLocX = "X"), "xx", "yy")
            If mFig(i).q = "V" Then mm = "All" Else mm = IIf(mFig(i).top = mZUp, "Min", "Max")
            extra = """DISPLAY"":{" & VIEW_OFF & "},""RESULT_GRAPHIC"":" & ResultJ(comp, env, mm)
    End Select
End Function

' plate forces as in MIDAS_KA_SEKIL (measured there 2026-11-20): local axes, average nodal, contour and values, no legend
Private Function ResultJ(ByVal comp As String, ByVal env As String, ByVal mm As String) As String
    ResultJ = "{""CURRENT_MODE"":""PlateForces/Moments"",""LOAD_CASE_COMB"":{""TYPE"":""CB"",""MINMAX"":""" & mm & """,""NAME"":" & QS(env) & ",""STEP_INDEX"":1}," & _
              """OPTIONS"":{""LOCAL_UCS"":{""TYPE"":""Local""},""AVERAGE_NODAL"":{""TYPE"":""Avg.Nodal""}},""COMPONENTS"":{""COMP"":""" & comp & """}," & _
              """TYPE_OF_DISPLAY"":{" & ContourJ() & ",""VALUES"":{""OPT_CHECK"":true,""VALUE_EXP"":false,""DECIMAL_PT"":0,""SET_ORIENT"":" & VAL_ANGLE & "},""LEGEND"":{""OPT_CHECK"":false}}}"
End Function

Private Function BodyOf(ByVal f As String, ByVal i As Long, ByVal hor As Double, ByVal vert As Double, ByVal eList As String, ByVal extra As String, ByVal w As Long, ByVal h As Long, ByVal zoom As Long) As String
    BodyOf = "{""Argument"":{""EXPORT_PATH"":""" & PathJ(f) & """," & IIf(w > 0, """WIDTH"":" & w & ",""HEIGHT"":" & h & ",", "") & """ZOOM_LEVEL"":" & zoom & "," & _
             """ANGLE"":{""HORIZONTAL"":" & JNum(hor) & ",""VERTICAL"":" & JNum(vert) & "},""SET_MODE"":""" & IIf(mFig(i).kind = 3, "post", "pre") & """,""SET_HIDDEN"":" & IIf(mFig(i).kind = 3, "false", "true") & "," & _
             """ACTIVE"":{" & IIf(eList = "", """ACTIVE_MODE"":""All""", """ACTIVE_MODE"":""Active"",""E_LIST"":[" & eList & "]") & "}," & extra & "}}"
End Function

' the first capture of a view (model or results) at the size of the Civil NX window: its shape, and the zoom counts from
' the next one on. "" = done
Private Function FirstView(ByVal folder As String, ByVal post As Boolean) As String
    Dim f As String, resp As String, pw As Long, ph As Long, b As String, why As String, env As String
    f = folder & "\_view.png"
    Logp "Civil NX: first " & IIf(post, "result", "model") & " view"
    MaximizeCivil
    If Not KillFile(f) Then FirstView = "cannot delete the old image " & f & ".": Exit Function
    If post Then
        env = EnvOf(ENV_S, why)
        If env = "" Then env = EnvOf(ENV_D, why)
        If env = "" Then FirstView = why & ".": Exit Function
        b = ",""RESULT_GRAPHIC"":" & ResultJ("Mxx", env, "Max")
    End If
    b = "{""Argument"":{""EXPORT_PATH"":""" & PathJ(f) & """,""SET_MODE"":""" & IIf(post, "post", "pre") & """,""SET_HIDDEN"":false,""ANGLE"":{""HORIZONTAL"":210,""VERTICAL"":25}," & _
        """ACTIVE"":{""ACTIVE_MODE"":""All""},""DISPLAY"":{" & VIEW_OFF & "}" & b & "}}"
    If Not Api("POST", "view/CAPTURE", b, resp) Then
        FirstView = "Civil NX refused the " & IIf(post, "result view (" & Left$(resp, 200) & "): is the model analysed?", "model view (" & Left$(resp, 200) & ")."): Exit Function
    End If
    If Not WaitForFile(f, WAIT_S) Then FirstView = "Civil NX accepted the request, but no image appeared.": Exit Function
    If PngSize(f, pw, ph) Then mAspect = pw / ph Else FirstView = "the image of Civil NX could not be read."
End Function

' figure i of group k: capture and placing; "" = done
Private Function DoFigure(ByVal folder As String, ws As Worksheet, ByVal i As Long, ByVal k As Long) As String
    Dim fr As Range, why As String, f As String, key As String, hor As Double, vert As Double, eList As String, extra As String, share As Double
    Dim lf As Double, tp As Double, wd As Double, ht As Double, w As Long, h As Long, zoom As Long, resp As String
    Set fr = FrameOf(ws, i, why)
    If fr Is Nothing Then DoFigure = why: Exit Function
    DoFigure = ViewOf(i, k, key, hor, vert, eList, extra, share)
    If DoFigure <> "" Then Exit Function
    Extents key, hor, vert
    FigureRect ws, fr, i, lf, tp, wd, ht
    CapSize wd, wd, ht, mAspect, PxOf(i, wd, ht, share), w, h
    zoom = ZoomFor(w / h, wd / ht, share)
    f = folder & "\" & PIC_PRE & k & "_" & mFig(i).key & ".png"
    Logp "Civil NX: " & mFig(i).title & ", zoom " & zoom
    If Not KillFile(f) Then DoFigure = "cannot delete the old image " & f: Exit Function
    If Not Api("POST", "view/CAPTURE", BodyOf(f, i, hor, vert, eList, extra, w, h, zoom), resp) Then DoFigure = "Civil NX: " & Left$(resp, 200): Exit Function
    mResized = True
    If Not WaitForFile(f, WAIT_S) Then DoFigure = "Civil NX accepted the request, but no image appeared"
    MaximizeCivil
    If DoFigure = "" Then DoFigure = PlaceFigure(ws, fr, i, f)
End Function

' ---- frames ----
' rows x print columns of figure i on the group sheet; Nothing = no frame (why)
Private Function FrameOf(ws As Worksheet, ByVal i As Long, ByRef why As String) As Range
    Dim r As Long, n As Long, v As Variant, t As String, hit As Long, k As Long
    why = ""
    If ws Is Nothing Then why = "the group has no sheet (TEMEL_GRUP)": Exit Function
    If ws.Visible <> xlSheetVisible Then why = "the sheet is hidden": Exit Function
    n = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    v = ws.Range(ws.Cells(1, COL_KIND), ws.Cells(n, COL_CAP)).Value
    For r = 40 To n
        If Not IsError(v(r, 1)) And Not IsError(v(r, 3)) Then
            If CStr(v(r, 1)) = ChrW(&H15E) Then
                t = Trim$(Replace(Replace(CStr(v(r, 3)), " (Ortak Model)", ""), " Durumu ", " "))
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

' place and size of figure i: this module's own picture when it is there, else the frame. The model pictures take the shape
' of the model, centred in the frame. The sheet is active meanwhile
Private Sub FigureRect(ws As Worksheet, fr As Range, ByVal i As Long, ByRef lf As Double, ByRef tp As Double, ByRef wd As Double, ByRef ht As Double)
    Dim o As Shape, a As Double
    UseSheet ws
    Set o = OwnFigure(ws, i)
    If Not o Is Nothing Then
        If mFig(i).kind <> 1 Or (o.Top >= fr.Top - 3 And o.Top + o.Height <= fr.Top + fr.Height + 3 And o.Height > 0.8 * fr.Height) Then
            lf = o.Left: tp = o.Top: wd = o.Width: ht = o.Height
            Exit Sub
        End If
    End If
    lf = fr.Left: tp = fr.Top: wd = fr.Width: ht = fr.Height
    If mFig(i).kind = 3 Then lf = lf + PAD_X: wd = wd - 2 * PAD_X: tp = tp + PAD_Y: ht = ht - 2 * PAD_Y: Exit Sub
    tp = tp + 6: ht = ht - 12                                 ' 6 pt free above and below, as TEMEL_GRUP does
    a = 0.62                                                   ' width / height of today's foundation model picture
    If mFig(i).kind = 2 Then a = 1.75
    If mWm > 0 And mHm > 0 And mFig(i).kind = 1 Then a = mWm / mHm * 1.08
    If a < 0.5 Then a = 0.5
    If ht * a < wd Then lf = lf + (wd - ht * a) / 2#: wd = ht * a
End Sub

Private Function OwnFigure(ws As Worksheet, ByVal i As Long) As Shape
    Dim o As Shape
    For Each o In ws.Shapes
        If o.Name = PIC_PRE & mFig(i).key And o.Visible = msoTrue Then Set OwnFigure = o: Exit Function
    Next o
End Function

' the image file f as figure i: fills its place, the rest is cut off evenly, thin black border; then the old pictures go.
' "" = placed; on an error the new one is taken out again and the old one stays
Private Function PlaceFigure(ws As Worksheet, fr As Range, ByVal i As Long, ByVal f As String) As String
    Dim lf As Double, tp As Double, wd As Double, ht As Double, sh As Shape, o As Shape, old As Collection, it As Variant
    Dim w0 As Double, h0 As Double, sc As Double, cx As Double, cy As Double, isPic As Boolean
    Set old = New Collection
    On Error GoTo Fail
    FigureRect ws, fr, i, lf, tp, wd, ht
    If wd < 20 Or ht < 20 Then PlaceFigure = "the frame is too small": Exit Function
    ' the pictures that go: visible, on an open row and with the centre in the frame, or this module's figure. The common
    ' model picture of the template is a group (picture + mark)
    For Each o In ws.Shapes
        If o.Visible = msoTrue Then
            If o.Name = PIC_PRE & mFig(i).key Then
                old.Add o
            ElseIf Left$(o.Name, Len(PIC_PRE)) <> PIC_PRE Then
                isPic = (o.Type = msoPicture Or o.Type = msoLinkedPicture Or (mFig(i).kind = 2 And o.Type = msoGroup))
                If isPic Then
                    cx = o.Left + o.Width / 2#: cy = o.Top + o.Height / 2#
                    If cx >= fr.Left And cx <= fr.Left + fr.Width And cy >= fr.Top And cy <= fr.Top + fr.Height And Not ws.Rows(o.TopLeftCell.Row).Hidden Then old.Add o
                End If
            End If
        End If
    Next o
    Set sh = ws.Shapes.AddPicture(f, msoFalse, msoTrue, lf, tp, -1, -1)
    w0 = sh.Width: h0 = sh.Height
    sc = wd / w0
    If ht / h0 > sc Then sc = ht / h0
    With sh.PictureFormat.Crop
        .PictureWidth = w0 * sc: .PictureHeight = h0 * sc
        .ShapeWidth = wd: .ShapeHeight = ht
        .ShapeLeft = lf: .ShapeTop = tp
        .PictureOffsetX = 0: .PictureOffsetY = 0
    End With
    sh.LockAspectRatio = msoTrue
    sh.Line.Visible = msoTrue: sh.Line.ForeColor.RGB = RGB(0, 0, 0): sh.Line.Weight = 0.75
    sh.Placement = xlMoveAndSize
    sh.AlternativeText = mFig(i).title & ", " & mTag & ", " & Format$(Now, "yyyy-mm-dd hh:nn")
    For Each it In old
        it.Delete
    Next it
    sh.Name = PIC_PRE & mFig(i).key
    Exit Function
Fail:
    PlaceFigure = "could not be placed (" & Err.Description & ")"
    On Error Resume Next
    If Not sh Is Nothing Then sh.Delete
End Function

' the group sheet of group k: the group number in the first cell of its sheet-level M_TEMEL_ZINCIR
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

Private Function GroupMax() As Long
    Dim v As Variant, r As Long
    v = ThisWorkbook.Names(N_GTAB).RefersToRange.Value
    For r = 1 To UBound(v, 1)
        If Not IsError(v(r, 1)) Then
            If IsNumeric(v(r, 1)) And Not IsEmpty(v(r, 1)) Then If CLng(v(r, 1)) > GroupMax Then GroupMax = CLng(v(r, 1))
        End If
    Next r
End Function

' ---- the plan text ----
Private Function PlanText(ByVal k1 As Long, ByVal k2 As Long) As String
    Dim k As Long, i As Long, s As String, ws As Worksheet, fr As Range, why As String, n As Long, w As Long, h As Long, zoom As Long
    Dim lf As Double, tp As Double, wd As Double, ht As Double, key As String, hor As Double, vert As Double, eList As String, extra As String, share As Double
    s = "PLAN. Model: " & mTag & vbCrLf
    If Not mBridge Then s = s & "Footing plates shown: " & mSets("FOOT#N") & ", local x along " & mLocX & ", local z " & IIf(mZUp, "up", "down") & vbCrLf
    For k = k1 To k2
        Set ws = GroupSheetOf(ThisWorkbook, k)
        For i = 1 To N_FIG
            If Wanted(i, 1) And Not ws Is Nothing Then
                Set fr = FrameOf(ws, i, why)
                If Not fr Is Nothing Then why = ViewOf(i, k, key, hor, vert, eList, extra, share)
                If why <> "" Then
                    s = s & "group " & k & " | " & mFig(i).key & " | NOT MADE: " & why & vbCrLf
                Else
                    Extents key, hor, vert
                    FigureRect ws, fr, i, lf, tp, wd, ht
                    CapSize wd, wd, ht, 1.725, PxOf(i, wd, ht, share), w, h
                    zoom = ZoomFor(w / h, wd / ht, share)
                    n = n + 1
                    s = s & "group " & k & " | " & mFig(i).key & " | " & ws.Name & "!" & fr.Address(False, False) & " | " & Format$(wd, "0") & " x " & Format$(ht, "0") & " pt | " & mFig(i).title & vbCrLf & _
                        "    " & BodyShort(BodyOf("C:\T\x.png", i, hor, vert, eList, extra, w, h, zoom)) & vbCrLf
                End If
            End If
        Next i
    Next k
    RestoreSheet
    PlanText = s & "Pictures: " & n & mLog
End Function

' ---- the same procedures as in MIDAS_OA_SEKIL / MIDAS_KA_SEKIL ----
Private Function U(ByVal s As String) As String
    Dim p As Long
    p = InStr(s, "\u")
    Do While p > 0
        s = Left$(s, p - 1) & ChrW(CLng("&H" & Mid$(s, p + 2, 4))) & Mid$(s, p + 6)
        p = InStr(p + 1, s, "\u")
    Loop
    U = s
End Function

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

' capture size (px) of a panel pw x ph points in a figure wd points wide: never narrower than the Civil NX view, which
' would draw the column small (docs/state/picture-width.md)
Private Sub CapSize(ByVal wd As Double, ByVal pw As Double, ByVal ph As Double, ByVal viewAsp As Double, ByVal pxPt As Double, ByRef w As Long, ByRef h As Long)
    Dim f As Double, a As Double
    f = pxPt
    If mResW > 0 Then f = mResW / wd
    a = pw / ph
    If viewAsp > a Then a = viewAsp
    h = CLng(ph * f)
    If h < 300 Then h = 300
    If h * a > MAX_PX Then h = CLng(MAX_PX / a)
    w = CLng(h * a)
End Sub

' capture pixels per point of figure i (wd x ht points) for res = automatic: a large footing is drawn smaller in the same
' frame, so its numbers need more pixels. After Extents
Private Function PxOf(ByVal i As Long, ByVal wd As Double, ByVal ht As Double, ByVal share As Double) As Double
    Dim ptm As Double
    PxOf = PX_PT
    If mFig(i).kind <> 3 Then Exit Function
    PxOf = PX_RES
    If mWm <= 0 Or mHm <= 0 Then Exit Function
    ptm = wd / mWm
    If ht / mHm < ptm Then ptm = ht / mHm
    ptm = ptm * share                              ' points per metre of footing
    If PX_M / ptm > PxOf Then PxOf = PX_M / ptm
End Function

' projected width and height of a node set for the camera, and its 3D diagonal
Private Sub Extents(ByVal key As String, ByVal hor As Double, ByVal vert As Double)
    Dim dg As Double, bt As Double, el As Double, rx As Double, ry As Double, ux As Double, uy As Double, uz As Double
    Dim k As Variant, p As Variant, pr As Double, pu As Double, first As Boolean
    Dim r0 As Double, r1 As Double, u0 As Double, u1 As Double, x0 As Double, x1 As Double, y0 As Double, y1 As Double, z0 As Double, z1 As Double
    mWm = 0: mHm = 0: mD = 0: mCr = 0: mCu = 0
    If Not mSets.Exists(key) Then Exit Sub
    dg = 4 * Atn(1) / 180
    bt = (270 - hor) * dg: el = vert * dg
    rx = -Sin(bt): ry = Cos(bt)
    ux = -Sin(el) * Cos(bt): uy = -Sin(el) * Sin(bt): uz = Cos(el)
    first = True
    For Each k In mSets(key).keys
        p = mXYZ(CStr(k))
        pr = p(0) * rx + p(1) * ry
        pu = p(0) * ux + p(1) * uy + p(2) * uz
        If first Then
            r0 = pr: r1 = pr: u0 = pu: u1 = pu
            x0 = p(0): x1 = p(0): y0 = p(1): y1 = p(1): z0 = p(2): z1 = p(2)
            first = False
        Else
            If pr < r0 Then r0 = pr
            If pr > r1 Then r1 = pr
            If pu < u0 Then u0 = pu
            If pu > u1 Then u1 = pu
            If p(0) < x0 Then x0 = p(0)
            If p(0) > x1 Then x1 = p(0)
            If p(1) < y0 Then y0 = p(1)
            If p(1) > y1 Then y1 = p(1)
            If p(2) < z0 Then z0 = p(2)
            If p(2) > z1 Then z1 = p(2)
        End If
    Next k
    mWm = r1 - r0: mHm = u1 - u0: mCr = (r0 + r1) / 2#: mCu = (u0 + u1) / 2#
    mD = Sqr((x1 - x0) ^ 2 + (y1 - y0) ^ 2 + (z1 - z0) ^ 2)
End Sub

' zoom at which the part fills share of the part of an image (width / height = aspect) that is kept when
' it is cropped to the cell (width / height = frameAsp); 100 when unknown. Civil NX zoom 100 fits the projected
' box of the shown part into the window with a margin: visible height = FIT_MARGIN x max(box height,
' box width / aspect) (measured 2026-11-20 on 64 abutment pictures: margin 1.13-1.16, face-on, from above and iso);
' each zoom step scales by exp(ZOOM_RATE)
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
