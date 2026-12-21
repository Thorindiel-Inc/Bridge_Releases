Attribute VB_Name = "MIDAS_YAY_GONDER"
Option Explicit
' ============================================================================
'  MIDAS_YAY_GONDER - sends / changes the LINEAR point springs of the piles of one ayak in the model open in Civil NX
'  (global, foundation or abutment model, built by a macro or by hand). docs/plans/ek2-spring-send-plan.md, owner 2026-12-15.
'  Lives in EK-2: the spring groups (YAY_GRUP) and the p-y bands (PY) are this workbook's own sheets.
'  Piles: vertical chains of beam elements that carry springs or sit in a structure group named *KAZIK*; head = top node,
'  depth from the head, D from the SR section, segment = element length (equal within the piles of the ayak).
'  Global model: axis positions of the main workbook (G_AKS_XY, else the span list) in the MIDAS_KOPRU frame (A1 = origin,
'  X = chord A1-A2); a pile group belongs to the nearest axis. No clear match: the piles selected in Civil NX, after a question.
'  Values: 1 kh x D x segment + tip kv x pi D2 / 4; 2 p-y / t-z / Q-z with Pm (rules of MIDAS_TEMEL SpringItems);
'  3 keq file (kN/m2 per m of pile, Pm included) x segment, kz stays, per pile or the mean of all piles at each depth; 4 typed factor or kx / ky / kz in a depth range;
'  5 a backup file of this macro.
'  Write: every item of a node is sent back, only SDR 1-3 of the chosen boundary group's LINEAR item changes. PUT only,
'  never DELETE. The old records go to YAY_YEDEK next to this workbook first; read back after.
'  Scripted: YAYG_RUN reportFile, replayDir, ayak, options ("val=1,py=1,..."): replayDir holds <TABLE>.json files, nothing
'  is sent; the payload goes to replayDir\PUT_NSPR.json.
'  YAYG_SEND reportFile, modelName, ayak, options: sends without questions, only when the open file is named modelName
'  (for tests on a scratch model); never saves the model.
'  Measured 2026-12-15: a PUT merges the ITEMS by ID (an item that is not sent stays); a PUT on an analysed model asks
'  nothing and drops the results.
' ============================================================================
Private Const SCRIPT_ID As String = "midas-yay-gonder"
Private Const SCRIPT_VERSION As String = "2026-12-21e"
Private Const SCRIPT_CHANGELOG As String = "Up to 16 kh layers per EK-2 spring group. Run from the project input app, the app gives the file (the Excel file window stays for every other start). 2026-12-15d: keq file: depth average of all piles on every pile (window default), or per pile as before. 2026-12-15c: New: sends / changes the linear pile springs of one ayak in the open Civil NX model (kh table, p-y, keq file, typed value or factor, backup)"
Private Const SCRIPT_NEEDS As String = "midas-core"
Private Const MSG_TITLE As String = "MIDAS_YAY_GONDER"
'@TOOL 76|MIDAS modelleri|Kaz\u0131k yaylar\u0131n\u0131 g\u00F6nder|MIDAS_YAY_GONDER.YAYG_AC||Civil NX'te a\u00E7\u0131k modelde se\u00E7ilen aya\u011F\u0131n kaz\u0131k yaylar\u0131n\u0131 yazar veya de\u011Fi\u015Ftirir. Yazmadan \u00F6nce eski ve yeni de\u011Ferleri g\u00F6sterir.|ayak~Ayak~w~MIDAS_YAY_GONDER.YAYG_AYAKLAR;model~Model~c~Otomatik/Global/Tek ayak;val~Yay de\u011Feri~c~kh tablosu/p-y/KKZE keq dosyas\u0131/Elle/Yedekten geri y\u00FCkle;py~p-y tipi~c~Ba\u015Flang\u0131\u00E7/Sekant statik/Sekant deprem~val=2;pm~Pm~c~Sat\u0131r (ger\u00E7ek)/Ortalama~val=2;kdag~k_eq da\u011F\u0131l\u0131m\u0131~c~Derinlik ortalamas\u0131 (y\u00F6n belirsiz)/Kaz\u0131k baz\u0131nda (+X, +Y itme)~val=3;elle~Elle giri\u015F~c~Katsay\u0131/kx, ky, kz~val=4;fak~Katsay\u0131~t~1~elle=1;kx~kx (kN/m)~t~~elle=2;ky~ky (kN/m)~t~~elle=2;kz~kz (kN/m)~t~~elle=2;d1~Derinlik \u00FCst (m)~t~0~val=4;d2~Derinlik alt (m)~t~~val=4
Private Const PI_ As Double = 3.14159265358979
Private Const EPS As Double = 0.000001
Private Const XY_TOL As Double = 0.01
Private Const CLUSTER_GAP As Double = 8#      ' m, piles further apart belong to different foundations
Private Const PIER_TOL As Double = 2#         ' m, pile group centre to pier axis
Private Const ABUT_TOL As Double = 12#        ' m, pile group centre to abutment axis
Private Const CHUNK As Long = 400
' ---- PY band / YAY_GRUP layout (EK2_YAY, EK2_PY; change them together) ----
Private Const BW As Long = 11
Private Const A0 As Long = 4
Private Const B0 As Long = 15
Private Const NCURVE As Long = 40
Private Const CR As Long = 28
Private Const NPT As Long = 25
Private Const C0 As Long = 1137
Private Const NLAYT As Long = 10
Private Const LR As Long = 15
Private Const NTZ As Long = 12
Private Const D0 As Long = 1289
Private Const NQZ As Long = 12
Private Const PMAVG As Long = 6

Private askUser As Boolean, replay As String, lg As String, opt As Object
Private nodes As Object, elems As Object, spr As Object
' pile nodes of the ayak: node number, depth, tip, pile number
Private nPN As Long, pnId() As Long, pDep() As Double, pTip() As Boolean, pPile() As Long
Private nPl As Long, hX() As Double, hY() As Double, hN() As Long, pDia As Double, segL As Double, segOk As Boolean
Private nw() As Double, useNew() As Boolean     ' new kx, ky, kz per pile node
Private isGlobal As Boolean, ayak As String, gNo As Long, sGrp As Long, isAbut As Boolean, pjTxt As String, pjCom As String, pjFile As String

' ---------------------------------------------------------------- entries
Public Sub YAYG_AC()
    Dim s As String, k As Variant
    askUser = True: replay = ""
    Set opt = CreateObject("Scripting.Dictionary")
    opt("ayak") = UiTxt("ayak", "")
    For Each k In Array("model", "val", "py", "pm", "kdag", "elle")
        opt(CStr(k)) = CStr(UiIdx(CStr(k), 1))
    Next k
    For Each k In Array("fak", "kx", "ky", "kz", "d1", "d2")
        opt(CStr(k)) = UiTxt(CStr(k), "")
    Next k
    s = RunTop()
    UiLog s
    If Left$(s, 4) = "FAIL" Then UiMsg s, vbExclamation, MSG_TITLE
End Sub

Public Sub YAYG_RUN(ByVal reportFile As String, ByVal replayDir As String, ByVal ayakName As String, Optional ByVal options As String = "")
    askUser = False: replay = replayDir
    If Right$(replay, 1) = "\" Then replay = Left$(replay, Len(replay) - 1)
    ReadOptions options
    opt("ayak") = ayakName
    If replay = "" Then WriteText reportFile, "STOPPED: a replay folder is needed, this entry never sends.": Exit Sub
    WriteText reportFile, RunTop()
End Sub

' sends without questions into the open model named modelName (FILE_NAME of db/PJCF); sel=1 takes the piles selected in Civil NX
Public Sub YAYG_SEND(ByVal reportFile As String, ByVal modelName As String, ByVal ayakName As String, Optional ByVal options As String = "")
    askUser = False: replay = ""
    ReadOptions options
    opt("ayak") = ayakName: opt("only") = modelName
    If modelName = "" Then WriteText reportFile, "STOPPED: the name of the open model is needed.": Exit Sub
    WriteText reportFile, RunTop()
End Sub

Private Sub ReadOptions(ByVal options As String)
    Dim p As Variant, i As Long
    Set opt = CreateObject("Scripting.Dictionary")
    For Each p In Split("model=1,val=1,py=1,pm=1,kdag=2,elle=1,fak=1,kx=,ky=,kz=,d1=0,d2=,file=,grup=,ekle=1,main=,on=,sel=," & options, ",")
        i = InStr(p, "=")
        If i > 1 Then opt(Left$(p, i - 1)) = Mid$(p, i + 1)
    Next p
End Sub

' the entries of the window's list Ayak: A1, P1.., A2 from KIN_GRUP_TABLO 'Grup adi'
Public Function YAYG_AYAKLAR() As String
    Dim tb As Range, i As Long, a As Variant, d As Object, n As Long, s As String, sA2 As String, sX As String, mx As Long
    On Error GoTo Quit
    Set tb = ThisWorkbook.Names("KIN_GRUP_TABLO").RefersToRange
    Set d = CreateObject("Scripting.Dictionary")
    For i = 1 To tb.Rows.Count
        If IsNum(tb.Cells(i, 1).Value) Then
            For Each a In Expand(CellTxt(tb.Cells(i, 2).Value))
                d(CStr(a)) = True
            Next a
        End If
    Next i
    If d.Exists("A1") Then s = "/A1": d.Remove "A1"
    If d.Exists("A2") Then sA2 = "/A2": d.Remove "A2"
    For Each a In d.keys
        If PierNo(CStr(a)) > 0 Then
            If PierNo(CStr(a)) > mx Then mx = PierNo(CStr(a))
        Else
            sX = sX & "/" & CStr(a)
        End If
    Next a
    For n = 1 To mx
        If d.Exists("P" & n) Then s = s & "/P" & n
    Next n
    YAYG_AYAKLAR = Mid$(s & sA2 & sX, 2)
Quit:
End Function

Private Function PierNo(ByVal a As String) As Long
    If Left$(a, 1) <> "P" Or Len(a) < 2 Or Len(a) > 4 Then Exit Function
    If Mid$(a, 2) Like "*[!0-9]*" Then Exit Function
    PierNo = CLng(Mid$(a, 2))
End Function

' "P24, P26-P32" -> P24, P26, P27 ... P32
Private Function Expand(ByVal t As String) As Collection
    Dim p As Variant, q As Variant, i As Long, a As String, done As Boolean
    Set Expand = New Collection
    For Each p In Split(Replace(t, ";", ","), ",")
        a = UCase$(Trim$(CStr(p))): done = False
        If a <> "" Then
            q = Split(a, "-")
            If UBound(q) = 1 Then
                If PierNo(Trim$(q(0))) > 0 And PierNo(Trim$(q(1))) > 0 Then
                    For i = PierNo(Trim$(q(0))) To PierNo(Trim$(q(1))): Expand.Add "P" & i: Next i
                    done = True
                End If
            End If
            If Not done Then Expand.Add a
        End If
    Next p
End Function

' ---------------------------------------------------------------- run
Private Function RunTop() As String
    Dim scr As Boolean, evts As Boolean
    lg = "": scr = Application.ScreenUpdating: evts = Application.EnableEvents
    On Error GoTo Fail
    RunTop = Work()
    Application.ScreenUpdating = scr: Application.EnableEvents = evts
    McCloseHttp
    Exit Function
Fail:
    RunTop = "FAIL: " & Err.Description & vbLf & lg
    Application.ScreenUpdating = scr: Application.EnableEvents = evts
    McCloseHttp
End Function

Private Function Work() As String
    Dim what As Long, un As Object, k As Variant, pay As Object, msg As String, q As String, nAdd As Long, grp As String
    what = CLng(opt("val")): ayak = UCase$(Trim$(opt("ayak")))
    If replay = "" Then
        If Not McGetKey(ThisWorkbook, askUser, MSG_TITLE) Then Stop_ "No MAPI key."
    End If
    Prog 0.02, U("Model okunuyor")
    If Not Api("GET", "db/PJCF", "", pjTxt) Then Stop_ "Civil NX does not answer (db/PJCF): " & Left$(pjTxt, 200)
    ReadProject
    If opt.Exists("only") Then
        If StrComp(pjFile, CStr(opt("only")), vbTextCompare) <> 0 Then Stop_ "The open model is " & pjFile & ", not " & opt("only") & ". Nothing was sent."
    End If
    Set un = Tbl("UNIT", False)
    For Each k In un.keys
        If UCase$(CStr(un(k)("FORCE"))) <> "KN" Or UCase$(CStr(un(k)("DIST"))) <> "M" Then Stop_ "The model's units are " & un(k)("FORCE") & " / " & un(k)("DIST") & ". Set kN and m in Civil NX, then run again."
        Exit For
    Next k
    If what = 5 Then Work = Restore(): Exit Function
    If ayak = "" Then Stop_ "Pick an ayak."
    FindRow
    Set nodes = Tbl("NODE", False)
    Set elems = Tbl("ELEM", False)
    Set spr = Tbl("NSPR", True)
    Prog 0.4, U("Kaz\u0131klar bulunuyor")
    FindPiles
    grp = PickGroup(nAdd)
    ReDim nw(1 To nPN, 1 To 3): ReDim useNew(1 To nPN)
    Prog 0.55, U("Yaylar hesaplan\u0131yor")
    Select Case what
        Case 1: ValKh
        Case 2: ValPy
        Case 3: ValKeq
        Case 4: ValTyped grp
        Case Else: Stop_ "Unknown spring value choice " & what & "."
    End Select
    Set pay = BuildPayload(grp, nAdd, q)
    If pay.Count = 0 Then Work = "STOPPED: no spring to change." & vbLf & lg: Exit Function
    msg = HeadText(grp) & vbLf & q & lg
    If askUser Then
        If UiMsg(msg & vbLf & U("Model analiz edilmi\u015Fse sonu\u00E7lar\u0131 silinir; Civil NX bunu sormaz.") & vbLf & vbLf & U("G\u00F6nderilsin mi?"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE) <> vbYes Then Work = "STOPPED: cancelled, nothing was sent.": Exit Function
    End If
    lg = msg
    Note U("Eski yaylar: ") & Backup(pay)
    Send pay
    ReadBack pay
    Work = Finish()
End Function

Private Function Finish() As String
    Dim resp As String
    If askUser Then
        If UiMsg(U("Yaylar yaz\u0131ld\u0131 ve geri okundu.") & vbLf & U("Model Civil NX'te kaydedilsin mi? (a\u00E7\u0131k dosyan\u0131n \u00FCzerine yazar)"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE) = vbYes Then
            If Not Api("POST", "doc/SAVE", "{""Argument"":{}}", resp) Then Stop_ "The springs are written, but the model could not be saved: " & Left$(resp, 200)
            Note U("Model kaydedildi.")
        Else
            Note U("Model kaydedilmedi; Civil NX'te siz kaydedin.")
        End If
    End If
    Prog 1, "OK"
    Finish = "OK" & vbLf & lg
End Function

Private Function HeadText(ByVal grp As String) As String
    HeadText = "Model: " & pjTxt & vbLf & "Ayak " & ayak & " (" & IIf(isGlobal, "global model", "tek ayak modeli") & "), EK-2 No " & gNo & ", yay grubu " & sGrp & vbLf & _
        nPl & U(" kaz\u0131k, ") & nPN & U(" d\u00FC\u011F\u00FCm, D ") & JNum(pDia) & " m, segment " & IIf(segOk, JNum(segL) & " m", U("e\u015Fit de\u011Fil")) & U(", s\u0131n\u0131r grubu '") & grp & "'. Birim kN/m."
End Function

Private Sub ReadProject()
    Dim r As Object, k As Variant, o As Object
    Set r = ParseJson(pjTxt): pjCom = "": pjTxt = "?": pjFile = ""
    If r Is Nothing Then Exit Sub
    If Not r.Exists("PJCF") Then Exit Sub
    For Each k In r("PJCF").keys
        Set o = r("PJCF")(k)
        If o.Exists("COMMENT") Then pjCom = CStr(o("COMMENT"))
        If o.Exists("FILE_NAME") Then pjFile = CStr(o("FILE_NAME")): pjTxt = pjFile
        If o.Exists("TITLE") Then pjTxt = pjTxt & " (" & CStr(o("TITLE")) & ")"
        Exit For
    Next k
End Sub

' row of the ayak in KIN_GRUP_TABLO, its spring group
Private Sub FindRow()
    Dim tb As Range, mp As Range, i As Long, a As Variant, hit As Long
    Set tb = NmRange(ThisWorkbook, "KIN_GRUP_TABLO"): Set mp = NmRange(ThisWorkbook, "KIN_YAY_GRUBU")
    For i = 1 To tb.Rows.Count
        If IsNum(tb.Cells(i, 1).Value) Then
            For Each a In Expand(CellTxt(tb.Cells(i, 2).Value))
                If CStr(a) = ayak Then
                    If hit > 0 And hit <> i Then Stop_ ayak & " is in two rows of the group table (INPUT)."
                    hit = i
                End If
            Next a
        End If
    Next i
    If hit = 0 Then Stop_ ayak & " is not in the group table (INPUT, Grup adi)."
    gNo = CLng(tb.Cells(hit, 1).Value)
    isAbut = (UCase$(CellTxt(tb.Cells(hit, 4).Value)) Like "KA#")
    sGrp = 0
    If IsNum(mp.Cells(hit, 1).Value) Then sGrp = CLng(mp.Cells(hit, 1).Value)
    If sGrp < 1 Then Stop_ ayak & ": Yay grubu is empty (INPUT)."
End Sub

' ---------------------------------------------------------------- piles of the open model
Private Sub FindPiles()
    Dim cand As Object, adj As Object, gs As Object, vert As Object, k As Variant, e As Object, a As Long, b As Long, g As Variant, v As Variant, i As Long, grew As Boolean
    Set vert = CreateObject("Scripting.Dictionary"): Set cand = CreateObject("Scripting.Dictionary")
    ' vertical beams; a pile beam has a spring at both ends, or is in a group named *KAZIK*
    For Each k In elems.keys
        Set e = elems(k)
        If CStr(e("TYPE")) = "BEAM" Then
            a = EndNode(k, 1): b = EndNode(k, 2)
            If nodes.Exists(CStr(a)) And nodes.Exists(CStr(b)) Then
                If Abs(NdX(a) - NdX(b)) < XY_TOL And Abs(NdY(a) - NdY(b)) < XY_TOL And Abs(NdZ(a) - NdZ(b)) > XY_TOL Then
                    vert(CStr(k)) = True
                    If spr.Exists(CStr(a)) And spr.Exists(CStr(b)) Then cand(CStr(k)) = True
                End If
            End If
        End If
    Next k
    Set gs = Tbl("GRUP", True)
    For Each g In gs.keys
        If InStr(1, CStr(gs(g)("NAME")), "KAZIK", vbTextCompare) > 0 Then
            If gs(g).Exists("E_LIST") Then
                v = gs(g)("E_LIST")
                If IsArray(v) Then
                    For i = LBound(v) To UBound(v)
                        If vert.Exists(CStr(v(i))) Then cand(CStr(v(i))) = True
                    Next i
                End If
            End If
        End If
    Next g
    ' a pile with springs on part of its nodes: the vertical beams of the same section that touch it belong to it
    Do
        grew = False
        Set adj = CreateObject("Scripting.Dictionary")
        For Each k In cand.keys
            adj(EndNode(k, 1)) = CStr(elems(k)("SECT")): adj(EndNode(k, 2)) = CStr(elems(k)("SECT"))
        Next k
        For Each k In vert.keys
            If Not cand.Exists(k) Then
                For i = 1 To 2
                    If adj.Exists(EndNode(k, i)) Then
                        If adj(EndNode(k, i)) = CStr(elems(k)("SECT")) Then cand(k) = True: grew = True: Exit For
                    End If
                Next i
            End If
        Next k
    Loop While grew
    If cand.Count = 0 Then
        If Not AskSelected(cand, vert, U("Modelde yay\u0131 olan veya KAZIK grubunda kaz\u0131k bulunamad\u0131.")) Then Stop_ "No pile found in the open model."
    End If
    Chains cand
    PickAyak cand, vert
    ReadSection
End Sub

Private Function EndNode(ByVal k As Variant, ByVal i As Long) As Long
    Dim v As Variant
    v = elems(CStr(k))("NODE")
    EndNode = CLng(v(i))
End Function

' pile chains of the beams in cand: heads hX / hY / hN and the pile node list
Private Sub Chains(cand As Object)
    Dim adj As Object, k As Variant, i As Long, n As Long, seen As Object, q As Collection, m As Variant, ids() As Long, nI As Long, j As Long, t As Long, a As Long, b As Long
    Set adj = CreateObject("Scripting.Dictionary"): Set seen = CreateObject("Scripting.Dictionary")
    For Each k In cand.keys
        a = EndNode(k, 1): b = EndNode(k, 2)
        If Not adj.Exists(a) Then adj.Add a, New Collection
        If Not adj.Exists(b) Then adj.Add b, New Collection
        adj(a).Add b: adj(b).Add a
    Next k
    nPl = 0: nPN = 0
    ReDim hX(1 To adj.Count + 1): ReDim hY(1 To adj.Count + 1): ReDim hN(1 To adj.Count + 1)
    ReDim pnId(1 To adj.Count + 1): ReDim pDep(1 To adj.Count + 1): ReDim pTip(1 To adj.Count + 1): ReDim pPile(1 To adj.Count + 1)
    ReDim ids(1 To adj.Count + 1)
    For Each k In adj.keys
        If Not seen.Exists(k) Then
            Set q = New Collection: q.Add k: seen(k) = True: nI = 0
            Do While q.Count > 0
                n = CLng(q(1)): q.Remove 1: nI = nI + 1: ids(nI) = n
                If adj(n).Count > 2 Then Stop_ "Pile node " & n & " joins more than two pile beams."
                For Each m In adj(n)
                    If Not seen.Exists(m) Then seen(m) = True: q.Add m
                Next m
            Loop
            For i = 2 To nI              ' top node first
                t = ids(i): j = i - 1
                Do While j >= 1
                    If NdZ(ids(j)) >= NdZ(t) Then Exit Do
                    ids(j + 1) = ids(j): j = j - 1
                Loop
                ids(j + 1) = t
            Next i
            nPl = nPl + 1: hX(nPl) = NdX(ids(1)): hY(nPl) = NdY(ids(1)): hN(nPl) = ids(1)
            For i = 1 To nI
                nPN = nPN + 1: pnId(nPN) = ids(i): pDep(nPN) = Round(NdZ(ids(1)) - NdZ(ids(i)), 6): pTip(nPN) = (i = nI): pPile(nPN) = nPl
            Next i
        End If
    Next k
End Sub

Private Sub PickAyak(cand As Object, vert As Object)
    Dim nC As Long, cl() As Long, mdl As Long, keep() As Boolean, why As String
    nC = Clusters(cl)
    mdl = CLng(opt("model"))
    isGlobal = (mdl = 2) Or (mdl = 1 And (nC > 1 Or InStr(1, pjCom, "midas-bridge-build", vbTextCompare) > 0))
    If Not isGlobal Then
        If nC > 1 Then Stop_ "The model holds " & nC & " separate pile groups: pick Model = Global."
        Exit Sub
    End If
    ReDim keep(1 To nPl)
    why = ByAxis(cl, nC, keep)
    If why <> "" Then
        If Not AskSelected(cand, vert, why) Then Stop_ why
        Chains cand
        If Clusters(cl) > 1 Then Stop_ "The selected piles belong to more than one foundation. Select the piles of " & ayak & " only."
        Exit Sub
    End If
    KeepPiles keep
End Sub

Private Function Clusters(cl() As Long) As Long
    Dim i As Long, j As Long, q As Collection, n As Long
    ReDim cl(1 To nPl)
    For i = 1 To nPl
        If cl(i) = 0 Then
            n = n + 1: cl(i) = n: Set q = New Collection: q.Add i
            Do While q.Count > 0
                For j = 1 To nPl
                    If cl(j) = 0 Then
                        If (hX(j) - hX(q(1))) ^ 2 + (hY(j) - hY(q(1))) ^ 2 < CLUSTER_GAP ^ 2 Then cl(j) = n: q.Add j
                    End If
                Next j
                q.Remove 1
            Loop
        End If
    Next i
    Clusters = n
End Function

' "" = keep() holds the piles of the ayak; else the reason
Private Function ByAxis(cl() As Long, ByVal nC As Long, keep() As Boolean) As String
    Dim ax() As Double, ay() As Double, nA As Long, t As Long, c As Long, i As Long, sx As Double, sy As Double, n As Long, j As Long, best As Long, d As Double, bd As Double, hit As Long, bad As String
    ReadAxes ax, ay, nA
    If ayak = "A1" Then
        t = 0
    ElseIf ayak = "A2" Then
        t = nA - 1
    ElseIf PierNo(ayak) > 0 Then
        t = PierNo(ayak)
        If t > nA - 2 Then ByAxis = ayak & " is not an axis of the main workbook (" & nA - 2 & " piers).": Exit Function
    Else
        ByAxis = ayak & " has no axis in the main workbook.": Exit Function
    End If
    For c = 1 To nC
        sx = 0: sy = 0: n = 0
        For i = 1 To nPl
            If cl(i) = c Then sx = sx + hX(i): sy = sy + hY(i): n = n + 1
        Next i
        sx = sx / n: sy = sy / n: bd = 1E+30
        For j = 0 To nA - 1
            d = Sqr((sx - ax(j)) ^ 2 + (sy - ay(j)) ^ 2)
            If d < bd Then bd = d: best = j
        Next j
        If bd > IIf(best = 0 Or best = nA - 1, ABUT_TOL, PIER_TOL) Then bad = "A pile group at X " & JNum(Round(sx, 2)) & ", Y " & JNum(Round(sy, 2)) & " is " & JNum(Round(bd, 2)) & " m from the nearest axis: the model's coordinates do not match the main workbook."
        If best = t Then
            If hit > 0 Then bad = "Two pile groups are nearest to " & ayak & "."
            hit = c
        End If
    Next c
    If bad <> "" Then ByAxis = bad: Exit Function
    If hit = 0 Then ByAxis = ayak & " has no piles in the open model.": Exit Function
    For i = 1 To nPl: keep(i) = (cl(i) = hit): Next i
End Function

Private Sub KeepPiles(keep() As Boolean)
    Dim i As Long, m As Long, map() As Long, n As Long
    ReDim map(1 To nPl)
    For i = 1 To nPl
        If keep(i) Then m = m + 1: map(i) = m: hX(m) = hX(i): hY(m) = hY(i): hN(m) = hN(i)
    Next i
    For i = 1 To nPN
        If keep(pPile(i)) Then n = n + 1: pnId(n) = pnId(i): pDep(n) = pDep(i): pTip(n) = pTip(i): pPile(n) = map(pPile(i))
    Next i
    nPl = m: nPN = n
End Sub

' axes in the MIDAS_KOPRU frame: A1 = origin, X = chord A1-A2
Private Sub ReadAxes(ax() As Double, ay() As Double, ByRef nA As Long)
    Dim wb As Workbook, opened As Boolean, r As Range, i As Long, v As Variant, sp(1 To 80) As Double, nS As Long, t As Range, a As Double, x As Double, eT As String
    Set wb = MainBook(opened)
    On Error GoTo Fail
    For Each v In Array("G_ACIKLIK_LISTE_1", "G_ACIKLIK_LISTE_2")
        Set r = NmRange(wb, CStr(v))
        For i = 1 To r.Cells.Count
            If Not IsNum(r.Cells(i).Value) Then GoTo SpansDone
            If r.Cells(i).Value <= 0 Then GoTo SpansDone
            nS = nS + 1: sp(nS) = r.Cells(i).Value
        Next i
    Next v
SpansDone:
    If nS = 0 Then Err.Raise vbObjectError + 1, , "The span list of " & wb.Name & " is empty."
    nA = nS + 1: ReDim ax(0 To nS): ReDim ay(0 To nS)
    Set t = NmRange(wb, "G_AKS_XY")
    If IsNum(t.Cells(1, 1).Value) Then
        For i = 0 To nS
            ax(i) = Num(t.Cells(i + 1, 1).Value, "G_AKS_XY X") - Num(t.Cells(1, 1).Value, "G_AKS_XY X")
            ay(i) = Num(t.Cells(i + 1, 2).Value, "G_AKS_XY Y") - Num(t.Cells(1, 2).Value, "G_AKS_XY Y")
        Next i
        a = -Atn2(ay(nS), ax(nS))
        For i = 0 To nS
            x = ax(i) * Cos(a) - ay(i) * Sin(a): ay(i) = ax(i) * Sin(a) + ay(i) * Cos(a): ax(i) = x
        Next i
    Else
        For i = 1 To nS: ax(i) = ax(i - 1) + sp(i): Next i
    End If
    If opened Then wb.Close SaveChanges:=False: ThisWorkbook.Activate
    Exit Sub
Fail:
    eT = Err.Description
    If opened Then wb.Close SaveChanges:=False
    Err.Raise vbObjectError + 1, , eT
End Sub

Private Function MainBook(ByRef opened As Boolean) As Workbook
    Dim f As String, n As Long, hit As String, w As Workbook, v As Variant
    If opt.Exists("main") Then hit = CStr(opt("main"))
    If hit = "" Then
        f = Dir$(ThisWorkbook.Path & "\1-7_*.xlsm")
        Do While f <> ""
            If Left$(f, 2) <> "~$" Then n = n + 1: hit = ThisWorkbook.Path & "\" & f
            f = Dir$()
        Loop
        If n <> 1 Then
            If Not askUser Then Stop_ n & " main workbooks (1-7_*.xlsm) next to EK-2."
            v = AppFile(U("Ana dosyay\u0131 se\u00E7in (1-7_..., aks konumlar\u0131)"), "*.xlsm", ThisWorkbook.Path, "1-7*.xlsm")
            If v = "?" Then v = Application.GetOpenFilename("Excel (*.xlsm),*.xlsm", , U("Ana dosyay\u0131 se\u00E7in (1-7_..., aks konumlar\u0131)"))
            If VarType(v) = vbString Then If v = "" Then v = False
            If VarType(v) <> vbString Then Stop_ "No main workbook chosen."
            hit = CStr(v)
        End If
    End If
    For Each w In Application.Workbooks
        If StrComp(w.FullName, hit, vbTextCompare) = 0 Then Set MainBook = w: Exit Function
        If StrComp(w.Name, Mid$(hit, InStrRev(hit, "\") + 1), vbTextCompare) = 0 Then Stop_ "Another " & w.Name & " is open (" & w.FullName & ")."
    Next w
    Application.ScreenUpdating = False: Application.EnableEvents = False
    Set MainBook = Workbooks.Open(Filename:=hit, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    opened = True
End Function

' the piles selected in Civil NX instead (only when the panel pick finds no clear match)
Private Function AskSelected(cand As Object, vert As Object, ByVal why As String) As Boolean
    Dim resp As String, r As Object, v As Variant, i As Long, d As Object, k As Variant
    If Not askUser Then
        If CStr(opt("sel")) <> "1" Then Exit Function
    ElseIf UiMsg(why & vbLf & vbLf & U("Civil NX'te ") & ayak & U(" kaz\u0131k elemanlar\u0131n\u0131 se\u00E7in, sonra Evet'e bas\u0131n. Se\u00E7ili kaz\u0131klar kullan\u0131ls\u0131n m\u0131?"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE) <> vbYes Then
        Exit Function
    End If
    If Not Api("GET", "view/SELECT", "", resp) Then Stop_ "The selection could not be read: " & Left$(resp, 200)
    Set r = ParseJson(resp): Set d = CreateObject("Scripting.Dictionary")
    If Not r Is Nothing Then
        If r.Exists("SELECT") Then
            If r("SELECT").Exists("ELEM_LIST") Then v = r("SELECT")("ELEM_LIST")
        End If
    End If
    If Not IsArray(v) Then Stop_ "No element is selected in Civil NX."
    For i = LBound(v) To UBound(v)
        If vert.Exists(CStr(v(i))) Then d(CStr(v(i))) = True
    Next i
    If d.Count = 0 Then Stop_ "No vertical beam is selected in Civil NX."
    cand.RemoveAll
    For Each k In d.keys: cand(k) = True: Next k
    AskSelected = True
End Function

' D of the SR pile section, segment length
Private Sub ReadSection()
    Dim own As Object, k As Variant, i As Long, sc As Object, d As Double, L As Double, first As Boolean
    Set own = CreateObject("Scripting.Dictionary")
    For i = 1 To nPN: own(pnId(i)) = i: Next i
    pDia = 0: segL = 0: segOk = True: first = True
    Set sc = Tbl("SECT", True)
    For Each k In elems.keys
        If CStr(elems(k)("TYPE")) = "BEAM" Then
            If own.Exists(EndNode(k, 1)) And own.Exists(EndNode(k, 2)) Then
                L = Abs(NdZ(EndNode(k, 1)) - NdZ(EndNode(k, 2)))
                d = RoundD(sc, CStr(elems(k)("SECT")))
                If first Then segL = L: pDia = d: first = False
                If Abs(L - segL) > 0.001 Then segOk = False
                If Abs(d - pDia) > EPS Then Stop_ "The piles of " & ayak & " have different diameters."
            End If
        End If
    Next k
    segL = Round(segL, 6)
End Sub

' diameter of a solid round section, 0 = another shape
Private Function RoundD(sc As Object, ByVal no As String) As Double
    Dim s As Object, v As Variant
    If Not sc.Exists(no) Then Exit Function
    If Not sc(no).Exists("SECT_BEFORE") Then Exit Function
    Set s = sc(no)("SECT_BEFORE")
    If Not s.Exists("SHAPE") Or Not s.Exists("SECT_I") Then Exit Function
    If CStr(s("SHAPE")) <> "SR" Or Not s("SECT_I").Exists("vSIZE") Then Exit Function
    v = s("SECT_I")("vSIZE")
    If IsArray(v) Then RoundD = CDbl(v(1))
End Function

' ---------------------------------------------------------------- boundary group, nodes without a spring
Private Function PickGroup(ByRef nAdd As Long) As String
    Dim d As Object, i As Long, j As Long, it As Variant, g As String, nNo As Long, bg As Object, k As Variant, v() As Variant, n As Long
    Set d = CreateObject("Scripting.Dictionary")
    For i = 1 To nPN
        If spr.Exists(CStr(pnId(i))) Then
            it = spr(CStr(pnId(i)))("ITEMS")
            For j = 1 To UBound(it)
                If CStr(it(j)("TYPE")) <> "LINEAR" Then Stop_ "Node " & pnId(i) & " has a " & it(j)("TYPE") & " spring: this macro changes LINEAR springs only."
                g = GrpName(it(j))
                d(g) = d(g) + 1
            Next j
        End If
    Next i
    nAdd = 0
    ' the model's other boundary groups too, so a second set can be added (owner 2026-12-15); a factor needs a spring to change
    If d.Count = 0 Or Not (opt("val") = "4" And opt("elle") = "1") Then
        Set bg = Tbl("BNGR", True)
        For Each k In bg.keys
            If Not d.Exists(CStr(bg(k)("NAME"))) Then d(CStr(bg(k)("NAME"))) = 0
        Next k
        If d.Count = 0 Then d("") = 0
    End If
    g = "": If opt.Exists("grup") Then g = CStr(opt("grup"))
    If g <> "" Then
        If Not d.Exists(g) Then Stop_ "The model has no boundary group " & g & "."
    ElseIf d.Count = 1 Then
        For Each k In d.keys: g = CStr(k): Next k
    Else
        If Not askUser Then Stop_ "More than one boundary group: " & Join(d.keys, " + ")
        ReDim v(1 To d.Count)
        For Each k In d.keys
            n = n + 1: v(n) = IIf(CStr(k) = "", "(grupsuz)", CStr(k)) & ": " & IIf(d(k) > 0, d(k) & " yay", U("bo\u015F"))
        Next k
        i = UiChoice(U("Yaylar hangi s\u0131n\u0131r grubunda yaz\u0131ls\u0131n? Di\u011Ferleri de\u011Fi\u015Fmez."), v, MSG_TITLE)
        If i = 0 Then Stop_ "Cancelled, nothing was sent."
        n = 0
        For Each k In d.keys
            n = n + 1: If n = i Then g = CStr(k)
        Next k
    End If
    For i = 1 To nPN
        If ItemIx(pnId(i), g) = 0 Then nNo = nNo + 1
    Next i
    If nNo > 0 Then
        If opt("val") = "4" And opt("elle") = "1" Then
            Note "! " & nNo & U(" d\u00FC\u011F\u00FCmde yay yok: katsay\u0131 uygulanmad\u0131.")
        ElseIf askUser Then
            If UiMsg(ayak & ": " & nNo & " / " & nPN & U(" kaz\u0131k d\u00FC\u011F\u00FCm\u00FCnde '") & g & U("' grubunda yay yok. Bu d\u00FC\u011F\u00FCmlere yay eklensin mi?"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE) = vbYes Then nAdd = nNo
        ElseIf opt("ekle") = "1" Then
            nAdd = nNo
        End If
        If nAdd > 0 Then Note "! " & nAdd & U(" d\u00FC\u011F\u00FCme yeni yay eklenir.")
    End If
    PickGroup = g
End Function

Private Function GrpName(ByVal o As Object) As String
    If o.Exists("GROUP_NAME") Then GrpName = CStr(o("GROUP_NAME"))
End Function

' position of the LINEAR item of group g on node n, 0 = none
Private Function ItemIx(ByVal n As Long, ByVal g As String) As Long
    Dim it As Variant, j As Long
    If Not spr.Exists(CStr(n)) Then Exit Function
    it = spr(CStr(n))("ITEMS")
    For j = 1 To UBound(it)
        If GrpName(it(j)) = g Then
            If ItemIx > 0 Then Stop_ "Node " & n & " has two springs in group '" & g & "'."
            ItemIx = j
        End If
    Next j
End Function

' ---------------------------------------------------------------- values
Private Sub NeedGeo(ByVal needD As Boolean)
    If needD And pDia <= 0 Then Stop_ "The pile section is not a solid round one (SR): D could not be read."
    If Not segOk Then Stop_ "The pile elements of " & ayak & " are not equally long: the segment rule (k x segment) does not apply."
End Sub

Private Sub ValKh()
    Dim ws As Worksheet, g As Long, n As Long, i As Long, j As Long, la(1 To 16) As Double, lk(1 To 16) As Double, kv As Double, k As Double, ended As Boolean, r As Long, c As Long
    NeedGeo True
    Set ws = NmRange(ThisWorkbook, "M_YAY_GRUP").Worksheet
    g = KeyCol(ws, sGrp): If g = 0 Then Stop_ "YAY_GRUP has no block for spring group " & sGrp & "."
    For i = 1 To 16                                ' layers 9 .. 16: same rows, columns +9 / +10
        r = 6 + (i - 1) Mod 8: c = g + 1 + 8 * ((i - 1) \ 8)
        If CellTxt(ws.Cells(r, c).Value) & CellTxt(ws.Cells(r, c + 1).Value) = "" Then
            ended = True
        Else
            If ended Then Stop_ "YAY_GRUP group " & sGrp & ": a kh layer follows an empty row."
            n = n + 1: la(n) = PosC(ws.Cells(r, c)): lk(n) = PosC(ws.Cells(r, c + 1))
            If n > 1 Then
                If la(n) <= la(n - 1) Then Stop_ "YAY_GRUP group " & sGrp & ": layer bottoms must increase."
            End If
        End If
    Next i
    If n = 0 Then Stop_ "YAY_GRUP group " & sGrp & " has no kh layer."
    kv = PosC(ws.Cells(6, g + 7))
    For i = 1 To nPN
        k = lk(n)
        For j = 1 To n
            If pDep(i) < la(j) - EPS Then k = lk(j): Exit For
        Next j
        useNew(i) = True
        nw(i, 1) = k * pDia * segL: nw(i, 2) = nw(i, 1)
        If pTip(i) Then
            nw(i, 3) = kv * PI_ * pDia * pDia / 4#
            If pDep(i) > la(n) + EPS Then NoteOnce "! The kh layers end at " & JNum(la(n)) & " m, the piles reach " & JNum(pDep(i)) & " m: the last kh is used below."
        End If
    Next i
End Sub

Private Sub ValPy()
    Dim ws As Worksheet, c As Long, w As Long, i As Long, n As Long, r As Long, best As Long
    Dim cd(1 To 40) As Double, ck(1 To 40) As Double, nCv As Long, tBot(1 To 10) As Double, tk(1 To 10) As Double, nT As Long, qk As Double, last As Double, tTop As Double
    Dim fAl(1 To 4) As Double, fAc(1 To 4) As Double, rAl() As Long, rAc() As Long, alongY As Boolean, rev As Boolean, satir As Boolean
    Dim fx As Double, fy As Double, kp As Double, kz As Double
    NeedGeo False
    Set ws = NmRange(ThisWorkbook, "M_PY_GRUP").Worksheet
    c = KeyCol(ws, gNo): If c = 0 Then Stop_ "PY has no band for No " & gNo & "."
    w = CLng(opt("py")) - 1                         ' 0 initial, 1 secant ST, 2 secant EQ
    satir = (opt("pm") <> "2")
    For n = 1 To NCURVE
        r = B0 + 1 + (n - 1) * CR
        If CellTxt(ws.Cells(r + 1, c + 1).Value) & CellTxt(ws.Cells(r + 3, c + 1).Value) <> "" Then
            nCv = nCv + 1: cd(nCv) = NumC(ws.Cells(r + 1, c + 1))
            If nCv > 1 Then
                If cd(nCv) <= cd(nCv - 1) + EPS Then Stop_ "PY No " & gNo & ": curve depths must increase (curve " & n & ")."
            End If
            ck(nCv) = CurveK(ws, r + 3, NPT, c, w, ws.Cells(r + 1, c + 1 + w), "curve " & n)
        End If
    Next n
    If nCv = 0 Then Stop_ "PY band No " & gNo & " holds no p-y curve."
    For n = 1 To NLAYT
        r = C0 + 1 + (n - 1) * LR
        If CellTxt(ws.Cells(r + 1, c + 1).Value) & CellTxt(ws.Cells(r + 1, c + 2).Value) & CellTxt(ws.Cells(r + 3, c + 1).Value) <> "" Then
            If nT <> n - 1 Then Stop_ "PY No " & gNo & ": t-z layer " & n & " follows an empty layer."
            tTop = NumC(ws.Cells(r + 1, c + 1)): nT = nT + 1: tBot(nT) = NumC(ws.Cells(r + 1, c + 2))
            If Abs(tTop - last) > EPS Or tBot(nT) <= tTop Then Stop_ "PY No " & gNo & ": t-z layer " & n & " leaves a gap or overlaps."
            last = tBot(nT)
            tk(nT) = CurveK(ws, r + 3, NTZ, c, w, ws.Cells(r + 1, c + 2 + w), "t-z layer " & n)
        End If
    Next n
    If nT = 0 Then Note "! PY No " & gNo & ": no t-z layer, the pile shafts get no vertical spring."
    qk = CurveK(ws, D0 + 4, NQZ, c, w, ws.Cells(D0 + 2, c + w), "Q-z")
    Frame alongY, rev, satir
    If satir Then
        For n = 1 To 4: fAl(n) = PosC(ws.Cells(A0 + 5, c + n)): fAc(n) = PosC(ws.Cells(A0 + 7, c + n)): Next n
        PileRows alongY, rev, rAl, rAc
    Else
        fAl(1) = PosC(ws.Cells(A0 + 5, c + PMAVG)): fAc(1) = PosC(ws.Cells(A0 + 7, c + PMAVG))
    End If
    For i = 1 To nPN
        best = 1
        For n = 2 To nCv
            If Abs(cd(n) - pDep(i)) < Abs(cd(best) - pDep(i)) - EPS Then best = n
        Next n
        If pDep(i) > cd(nCv) + segL + EPS Then NoteOnce "! The last p-y curve is at " & JNum(cd(nCv)) & " m: it is used below too."
        kp = ck(best) * segL
        If satir Then
            fx = fAl(rAl(pPile(i))): fy = fAc(rAc(pPile(i)))
        Else
            fx = fAl(1): fy = fAc(1)
        End If
        nw(i, IIf(alongY, 2, 1)) = kp * fx: nw(i, IIf(alongY, 1, 2)) = kp * fy
        kz = 0
        If pTip(i) Then
            kz = qk
        ElseIf nT > 0 Then
            kz = tk(nT)
            For n = 1 To nT
                If pDep(i) < tBot(n) - EPS Then kz = tk(n): Exit For
            Next n
            If pDep(i) >= tBot(nT) - EPS Then NoteOnce "! The t-z layers end at " & JNum(tBot(nT)) & " m: the last one is used below."
            kz = kz * segL
        End If
        nw(i, 3) = kz: useNew(i) = True
    Next i
End Sub

' PY band X = along the bridge. Global and foundation models: model / node x. MIDAS_KENARAYAK: model Y, toe at +Y.
' Another abutment model: asked. Rows count from the largest value along; rev = from the smallest (A2 in the global model)
Private Sub Frame(ByRef alongY As Boolean, ByRef rev As Boolean, ByVal satir As Boolean)
    Dim k As Long
    If isGlobal Then rev = (ayak = "A2"): Exit Sub
    If Not isAbut Then Exit Sub
    If InStr(1, pjCom, "midas-abutment-build", vbTextCompare) > 0 Then alongY = True: Exit Sub
    If askUser Then
        k = UiChoice(U("Bu kenar ayak modelinde k\u00F6pr\u00FC taraf\u0131 (temelin \u00F6n\u00FC) hangi y\u00F6nde? PY'deki Pm X boyuna y\u00F6nd\u00FCr."), Array("+X", "-X", "+Y", "-Y"), MSG_TITLE)
        If k = 0 Then Stop_ "Cancelled, nothing was sent."
    Else
        k = CLng(Val(opt("on"))): If k < 1 Or k > 4 Then Stop_ "Give on=1..4 (+X, -X, +Y, -Y)."
    End If
    alongY = (k > 2): rev = (k = 2 Or k = 4)
End Sub

' row numbers 1..4 (4 = fourth and further) of every pile, along and across, in the node axes of the pile heads
Private Sub PileRows(ByVal alongY As Boolean, ByVal rev As Boolean, rAl() As Long, rAc() As Long)
    Dim i As Long, uu() As Double, vv() As Double, sk As Object, a As Double, o As Object, nu As Long, nv As Long, t As Double
    ReDim uu(1 To nPl): ReDim vv(1 To nPl)
    Set sk = Tbl("SKEW", True)
    For i = 1 To nPl
        a = 0
        If sk.Exists(CStr(hN(i))) Then
            Set o = sk(CStr(hN(i)))
            If NumOr0(o("iMETHOD")) <> 1 Then Stop_ "Node " & hN(i) & " has node axes this macro does not read: use Pm = Ortalama."
            If Abs(NumOr0(o("ANGLE_X"))) + Abs(NumOr0(o("ANGLE_Y"))) > EPS Then Stop_ "Node " & hN(i) & " has tilted node axes: use Pm = Ortalama."
            a = NumOr0(o("ANGLE_Z")) * PI_ / 180#
        End If
        uu(i) = hX(i) * Cos(a) + hY(i) * Sin(a): vv(i) = -hX(i) * Sin(a) + hY(i) * Cos(a)
        If alongY Then t = uu(i): uu(i) = vv(i): vv(i) = t
        If rev Then uu(i) = -uu(i)
    Next i
    nu = RankDown(uu, rAl): nv = RankDown(vv, rAc)
    If nu * nv <> nPl Then Stop_ nPl & " piles are not a " & nu & " x " & nv & " grid, so the Pm rows are not clear: use Pm = Ortalama."
End Sub

Private Function RankDown(x() As Double, r() As Long) As Long
    Dim i As Long, j As Long, d() As Double, n As Long, seen As Boolean, k As Long
    ReDim d(1 To nPl): ReDim r(1 To nPl)
    For i = 1 To nPl
        seen = False
        For j = 1 To n
            If Abs(d(j) - x(i)) < 0.05 Then seen = True: Exit For
        Next j
        If Not seen Then n = n + 1: d(n) = x(i)
    Next i
    For i = 1 To nPl
        k = 1
        For j = 1 To n
            If d(j) > x(i) + 0.05 Then k = k + 1
        Next j
        r(i) = IIf(k > 4, 4, k)
    Next i
    RankDown = n
End Function

' initial (w = 0): p1 / y1 of the first point with y > 0; secant: p(q) / q
Private Function CurveK(ws As Worksheet, ByVal r0 As Long, ByVal nMax As Long, ByVal c As Long, ByVal w As Long, qc As Range, ByVal what As String) As Double
    Dim y() As Double, p() As Double, n As Long, i As Long, q As Double, v As Double, ended As Boolean
    ReDim y(1 To nMax): ReDim p(1 To nMax)
    what = "PY No " & gNo & " " & what
    For i = 0 To nMax - 1
        If CellTxt(ws.Cells(r0 + i, c + 1).Value) & CellTxt(ws.Cells(r0 + i, c + 2).Value) = "" Then
            ended = True
        Else
            If ended Then Stop_ what & ": a point follows an empty row."
            n = n + 1: y(n) = NumC(ws.Cells(r0 + i, c + 1)): p(n) = NumC(ws.Cells(r0 + i, c + 2))
            If n > 1 Then
                If y(n) <= y(n - 1) Then Stop_ what & ": the points must increase."
            End If
        End If
    Next i
    If n < 2 Then Stop_ what & " has fewer than 2 points."
    If w = 0 Then
        For i = 1 To n
            If y(i) > 0 Then v = p(i) / y(i): Exit For
        Next i
    Else
        q = PosC(qc)
        If q < y(1) - EPS Then Stop_ what & ": " & JNum(q) & " is below the first point."
        If q >= y(n) Then
            v = p(n) / q
            If q > y(n) * (1 + EPS) Then Note "! " & what & ": " & JNum(q) & " is beyond the last point, its value is used."
        Else
            For i = 1 To n - 1
                If q < y(i + 1) Then v = (p(i) + (p(i + 1) - p(i)) * (q - y(i)) / (y(i + 1) - y(i))) / q: Exit For
            Next i
        End If
    End If
    If v <= 0 Then Stop_ what & " gives no stiffness."
    CurveK = v
End Function

' keq file of the kinematic tools: k per m of pile (kN/m2), Pm included; matched by node number, checked by place
Private Sub ValKeq()
    Dim f As Variant, ln As Variant, h As Object, q As Variant, i As Long, d As Object, r As Variant, miss As Long, off As Long
    NeedGeo False
    If askUser Then
        f = AppFile(U("keq dosyas\u0131n\u0131 se\u00E7in"), "*.csv", ThisWorkbook.Path, "")
        If f = "?" Then f = Application.GetOpenFilename("keq (*.csv),*.csv", , U("keq dosyas\u0131n\u0131 se\u00E7in"))
        If VarType(f) = vbString Then If f = "" Then f = False
        If VarType(f) <> vbString Then Stop_ "No keq file chosen."
    Else
        f = opt("file")
    End If
    Set d = CreateObject("Scripting.Dictionary")
    For Each ln In Split(Replace(ReadUtf8(CStr(f)), vbCr, ""), vbLf)
        If Left$(ln, 1) = "#" Then
            Note "keq: " & Left$(Mid$(ln, 3), 160)
        ElseIf Trim$(ln) <> "" Then
            q = Split(ln, ";")
            If h Is Nothing Then
                Set h = CreateObject("Scripting.Dictionary")
                For i = 0 To UBound(q): h(Trim$(q(i))) = i: Next i
                For Each r In Array("node", "X", "Y", "depth_m", "keqX", "keqY")
                    If Not h.Exists(r) Then Stop_ "The keq file has no column " & r & "."
                Next r
            Else
                d(CLng(Val(q(h("node"))))) = Array(Val(q(h("X"))), Val(q(h("Y"))), Val(q(h("depth_m"))), Val(q(h("keqX"))), Val(q(h("keqY"))))
            End If
        End If
    Next ln
    For i = 1 To nPN
        If Not d.Exists(pnId(i)) Then
            miss = miss + 1
        Else
            r = d(pnId(i))
            If Abs(r(0) - NdX(pnId(i))) > 0.01 Or Abs(r(1) - NdY(pnId(i))) > 0.01 Or Abs(r(2) - pDep(i)) > 0.01 Then
                off = off + 1
            Else
                If r(3) <= 0 Or r(4) <= 0 Then Stop_ "keq of node " & pnId(i) & " is not positive."
                useNew(i) = True
                nw(i, 1) = r(3) * segL: nw(i, 2) = r(4) * segL: nw(i, 3) = -1
            End If
        End If
    Next i
    If miss + off > 0 Or d.Count <> nPN Then Stop_ "The keq file does not belong to this model: " & d.Count & " rows, " & nPN & " pile nodes, " & miss & " node(s) missing, " & off & " at another place."
    If opt("kdag") = "2" Then
        Note U("k_eq: kaz\u0131k baz\u0131nda (yaln\u0131z +X, +Y itme y\u00F6n\u00FC i\u00E7in)")
    Else
        KeqMean
        Note U("k_eq: her derinlikte b\u00FCt\u00FCn kaz\u0131klar\u0131n ortalamas\u0131")
    End If
End Sub

' kx and ky of every pile node = the mean of all piles at its depth
Private Sub KeqMean()
    Dim a As Object, i As Long, j As Long, s As String
    Set a = CreateObject("Scripting.Dictionary")
    For i = 1 To nPN
        s = CStr(CLng(pDep(i) * 100#))
        For j = 1 To 2: a(s & "|" & j) = a(s & "|" & j) + nw(i, j): Next j
        a(s) = a(s) + 1
    Next i
    For i = 1 To nPN
        s = CStr(CLng(pDep(i) * 100#))
        For j = 1 To 2: nw(i, j) = a(s & "|" & j) / a(s): Next j
    Next i
End Sub

' factor or kx / ky / kz between two depths; -1 = stays
Private Sub ValTyped(ByVal grp As String)
    Dim i As Long, j As Long, a As Double, b As Double, v(1 To 3) As Double, f As Double, s As Variant, ix As Long, byF As Boolean
    a = TxtNum(opt("d1"), 0, "Derinlik ust"): b = TxtNum(opt("d2"), 1E+30, "Derinlik alt")
    If b < a Then Stop_ "The depth range is upside down."
    byF = (opt("elle") = "1")
    If byF Then
        f = TxtNum(opt("fak"), -1, "Katsayi"): If f <= 0 Then Stop_ "Katsayi must be > 0."
    Else
        v(1) = TxtNum(opt("kx"), -1, "kx"): v(2) = TxtNum(opt("ky"), -1, "ky"): v(3) = TxtNum(opt("kz"), -1, "kz")
        If v(1) < 0 And v(2) < 0 And v(3) < 0 Then Stop_ "Type kx, ky or kz."
    End If
    For i = 1 To nPN
        If pDep(i) >= a - EPS And pDep(i) <= b + EPS Then
            If byF Then
                ix = ItemIx(pnId(i), grp)
                If ix > 0 Then
                    s = OldSdr(i, ix)
                    For j = 1 To 3: nw(i, j) = s(j) * f: Next j
                    useNew(i) = True
                End If
            Else
                For j = 1 To 3: nw(i, j) = v(j): Next j
                useNew(i) = True
            End If
        End If
    Next i
End Sub

Private Function OldSdr(ByVal i As Long, ByVal ix As Long) As Variant
    Dim it As Variant
    it = spr(CStr(pnId(i)))("ITEMS")
    OldSdr = it(ix)("SDR")
End Function

Private Function TxtNum(ByVal t As String, ByVal def As Double, ByVal what As String) As Double
    t = Replace(Trim$(t), ",", ".")
    If t = "" Then TxtNum = def: Exit Function
    If (Not t Like "*#*") Or (t Like "*[!0-9.]*") Or (Len(t) - Len(Replace(t, ".", "")) > 1) Then Stop_ what & ": '" & t & "' is not a number (no minus sign, no thousands separator)."
    TxtNum = Val(t)
End Function

' ---------------------------------------------------------------- payload, check table
' result(node) = the full record text; q = the table by depth
Private Function BuildPayload(ByVal grp As String, ByVal nAdd As Long, ByRef q As String) As Object
    Dim pay As Object, i As Long, j As Long, ix As Long, it As Variant, s As String, o(1 To 3) As Double, sd As Variant, dk As Object, k As Variant, r As Variant, key As String
    Dim mx As Long, prev As String, cur As String, dTop As Double, dBot As Double, cnt As Long, dl() As Double, t As Double, n As Long, nChg As Long
    Set pay = CreateObject("Scripting.Dictionary"): Set dk = CreateObject("Scripting.Dictionary")
    For i = 1 To nPN
        ix = ItemIx(pnId(i), grp)
        If useNew(i) And (ix > 0 Or nAdd > 0) Then
            For j = 1 To 3: o(j) = 0: Next j
            If ix > 0 Then
                sd = OldSdr(i, ix)
                For j = 1 To 3: o(j) = sd(j): Next j
            End If
            For j = 1 To 3
                If nw(i, j) < 0 Then nw(i, j) = o(j)
            Next j
            s = "": mx = 0
            If spr.Exists(CStr(pnId(i))) Then
                it = spr(CStr(pnId(i)))("ITEMS")
                For j = 1 To UBound(it)
                    If it(j).Exists("ID") Then
                        If it(j)("ID") > mx Then mx = it(j)("ID")
                    End If
                    s = s & IIf(s = "", "", ",") & ItemText(it(j), (j = ix), i)
                Next j
            End If
            If ix = 0 Then
                s = s & IIf(s = "", "", ",") & "{""ID"":" & mx + 1 & ",""TYPE"":""LINEAR"",""GROUP_NAME"":" & QS(grp) & ",""FormType"":0,""SDR"":[" & JN(nw(i, 1)) & "," & JN(nw(i, 2)) & "," & JN(nw(i, 3)) & _
                    ",0,0,0],""F_S"":[false,false,false,false,false,false],""DAMPING"":false,""Cr"":[0,0,0,0,0,0],""EFFAREA"":0,""DK"":[0,0,0]}"
                nChg = nChg + 1
            ElseIf Abs(nw(i, 1) - o(1)) + Abs(nw(i, 2) - o(2)) + Abs(nw(i, 3) - o(3)) > 0.001 Then
                nChg = nChg + 1
            End If
            pay(CStr(pnId(i))) = "{""ITEMS"":[" & s & "]}"
            key = JNum(pDep(i))
            If dk.Exists(key) Then r = dk(key) Else r = Array(pDep(i), 0, o(1), o(1), o(2), o(2), o(3), o(3), nw(i, 1), nw(i, 1), nw(i, 2), nw(i, 2), nw(i, 3), nw(i, 3))
            r(1) = r(1) + 1
            For j = 1 To 3
                If o(j) < r(2 * j) Then r(2 * j) = o(j)
                If o(j) > r(2 * j + 1) Then r(2 * j + 1) = o(j)
                If nw(i, j) < r(6 + 2 * j) Then r(6 + 2 * j) = nw(i, j)
                If nw(i, j) > r(7 + 2 * j) Then r(7 + 2 * j) = nw(i, j)
            Next j
            dk(key) = r
        End If
    Next i
    Set BuildPayload = pay
    q = U("Derinlik (m) | d\u00FC\u011F\u00FCm | eski kx / ky / kz | yeni kx / ky / kz") & vbLf
    If dk.Count = 0 Then Exit Function
    ReDim dl(1 To dk.Count)
    For Each k In dk.keys
        r = dk(k): n = n + 1: dl(n) = r(0): j = n
        Do While j > 1
            If dl(j - 1) <= dl(j) Then Exit Do
            t = dl(j): dl(j) = dl(j - 1): dl(j - 1) = t: j = j - 1
        Loop
    Next k
    For i = 1 To n
        r = dk(JNum(dl(i)))
        cur = Rg(r, 2) & " / " & Rg(r, 4) & " / " & Rg(r, 6) & "  |  " & Rg(r, 8) & " / " & Rg(r, 10) & " / " & Rg(r, 12)
        If cur <> prev Then
            If prev <> "" Then q = q & JNum(dTop) & " - " & JNum(dBot) & "  |  " & cnt & "  |  " & prev & vbLf
            prev = cur: dTop = r(0): cnt = 0
        End If
        dBot = r(0): cnt = cnt + r(1)
    Next i
    q = q & JNum(dTop) & " - " & JNum(dBot) & "  |  " & cnt & "  |  " & prev & vbLf & nChg & " / " & pay.Count & U(" d\u00FC\u011F\u00FCmde de\u011Fer de\u011Fi\u015Fiyor.") & vbLf
End Function

Private Function Rg(r As Variant, ByVal i As Long) As String
    Rg = JNum(Round(r(i), 1))
    If Round(r(i), 1) <> Round(r(i + 1), 1) Then Rg = Rg & ".." & JNum(Round(r(i + 1), 1))
End Function

' a spring item as text again; chg: SDR 1-3 from nw(i)
Private Function ItemText(ByVal o As Object, ByVal chg As Boolean, ByVal i As Long) As String
    Dim k As Variant, s As String, sd As Variant, j As Long, a As String
    For Each k In o.keys
        If CStr(k) = "SDR" And chg Then
            sd = o(k): a = "[" & JN(nw(i, 1)) & "," & JN(nw(i, 2)) & "," & JN(nw(i, 3))
            For j = 4 To UBound(sd): a = a & "," & JN(CDbl(sd(j))): Next j
            a = a & "]"
        Else
            a = ToJson(o(k))
        End If
        s = s & IIf(s = "", "", ",") & QS(CStr(k)) & ":" & a
    Next k
    ItemText = "{" & s & "}"
End Function

Private Function ToJson(ByVal v As Variant) As String
    Dim k As Variant, s As String, j As Long
    If IsObject(v) Then
        For Each k In v.keys: s = s & IIf(s = "", "", ",") & QS(CStr(k)) & ":" & ToJson(v(k)): Next k
        ToJson = "{" & s & "}"
    ElseIf IsArray(v) Then
        For j = LBound(v) To UBound(v): s = s & IIf(j = LBound(v), "", ",") & ToJson(v(j)): Next j
        ToJson = "[" & s & "]"
    ElseIf IsEmpty(v) Then
        ToJson = "[]"
    ElseIf IsNull(v) Then
        ToJson = "null"
    ElseIf VarType(v) = vbBoolean Then
        ToJson = IIf(v, "true", "false")
    ElseIf VarType(v) = vbString Then
        ToJson = QS(CStr(v))
    Else
        ToJson = JN(CDbl(v))
    End If
End Function

' ---------------------------------------------------------------- write, read back, backup
Private Function Backup(pay As Object) As String
    Dim d As String, k As Variant, s As String, m As String, f As String
    d = IIf(replay <> "", replay, ThisWorkbook.Path & "\YAY_YEDEK")
    MakeDir d
    For Each k In pay.keys
        If spr.Exists(k) Then s = s & IIf(s = "", "", ",") & QS(CStr(k)) & ":" & ToJson(spr(k)) Else m = m & IIf(m = "", "", ",") & k
    Next k
    f = d & "\" & ayak & "_" & Format$(Now, "yyyymmdd_hhnnss") & ".json"
    WriteUtf8 f, "{""MODEL"":" & QS(pjTxt) & ",""AYAK"":" & QS(ayak) & ",""NEW_NODES"":[" & m & "],""NSPR"":{" & s & "}}"
    If Len(Dir$(f)) = 0 Then Stop_ "The backup could not be written: " & f
    Backup = f
End Function

Private Sub Send(pay As Object)
    Dim k As Variant, s As String, n As Long, done As Long, resp As String, sAll As String
    For Each k In pay.keys
        s = s & IIf(s = "", "", ",") & QS(CStr(k)) & ":" & pay(k): n = n + 1
        If n = CHUNK Or done + n = pay.Count Then
            Prog 0.6 + 0.25 * done / pay.Count, U("Yaylar yaz\u0131l\u0131yor")
            If replay <> "" Then
                sAll = sAll & IIf(sAll = "", "", ",") & s
            ElseIf Not Api("PUT", "db/NSPR", "{""Assign"":{" & s & "}}", resp) Then
                Stop_ "Civil NX refused the springs after " & done & " of " & pay.Count & " nodes: " & Left$(resp, 300) & " Use 'Yedekten geri yukle' or close the model without saving."
            End If
            done = done + n: n = 0: s = ""
        End If
    Next k
    If replay <> "" Then WriteText replay & "\PUT_NSPR.json", "{""Assign"":{" & sAll & "}}"
End Sub

' part: a restore, items the backup does not hold may stay on the nodes (a PUT cannot remove them)
Private Sub ReadBack(pay As Object, Optional ByVal part As Boolean = False)
    Dim aft As Object, k As Variant, bad As Long, oth As Long, lst As String, nNew As Long, nMore As Long
    If replay <> "" Then Note "Replay: nothing was sent.": Exit Sub
    Prog 0.9, U("Geri okunuyor")
    Set aft = Tbl("NSPR", True)
    For Each k In pay.keys
        If Not spr.Exists(k) Then nNew = nNew + 1
        If Not SameRecord(CStr(pay(k)), aft, CStr(k), part, nMore) Then
            bad = bad + 1
            If bad < 8 Then lst = lst & " " & k
        End If
    Next k
    For Each k In spr.keys
        If Not pay.Exists(k) Then
            If Not aft.Exists(k) Then
                oth = oth + 1
            ElseIf ToJson(spr(k)) <> ToJson(aft(k)) Then
                oth = oth + 1
            End If
        End If
    Next k
    If aft.Count <> spr.Count + nNew Then oth = oth + 1
    If bad + oth > 0 Then Stop_ "Read back: " & bad & " of " & pay.Count & " nodes differ (" & Trim$(lst) & "), " & oth & " other node(s) changed. Do not save the model."
    If nMore > 0 Then Note "! " & nMore & U(" d\u00FC\u011F\u00FCmde yedekte olmayan ek yay var (ba\u015Fka s\u0131n\u0131r grubu); silinmez, Civil NX'te siz silin.")
    Note U("Geri okuma: ") & pay.Count & U(" d\u00FC\u011F\u00FCm do\u011Fru, di\u011Fer ") & aft.Count - pay.Count & U(" yay d\u00FC\u011F\u00FCm\u00FC de\u011Fi\u015Fmedi.")
End Sub

Private Function SameRecord(ByVal want As String, aft As Object, ByVal k As String, ByVal part As Boolean, ByRef nMore As Long) As Boolean
    Dim a As Variant, b As Variant, i As Long, j As Long, x As Variant, y As Variant, m As Long, hit As Long
    If Not aft.Exists(k) Then Exit Function
    a = ParseJson(want)("ITEMS"): b = aft(k)("ITEMS")
    If Not IsArray(b) Then Exit Function
    If UBound(b) < UBound(a) Or (UBound(b) > UBound(a) And Not part) Then Exit Function
    For i = 1 To UBound(a)
        hit = 0
        For m = 1 To UBound(b)
            If b(m)("ID") = a(i)("ID") Then hit = m: Exit For
        Next m
        If hit = 0 Then Exit Function
        If GrpName(a(i)) <> GrpName(b(hit)) Or CStr(a(i)("TYPE")) <> CStr(b(hit)("TYPE")) Then Exit Function
        x = a(i)("SDR"): y = b(hit)("SDR")
        For j = 1 To 3
            If Abs(x(j) - y(j)) > 0.00001 * (1 + Abs(x(j))) Then Exit Function
        Next j
    Next i
    If UBound(b) > UBound(a) Then nMore = nMore + 1
    SameRecord = True
End Function

Private Function Restore() As String
    Dim f As Variant, r As Object, k As Variant, pay As Object
    If askUser Then
        f = AppFile(U("Yedek dosyas\u0131n\u0131 se\u00E7in (YAY_YEDEK)"), "*.json", ThisWorkbook.Path, "")
        If f = "?" Then f = Application.GetOpenFilename("Yedek (*.json),*.json", , U("Yedek dosyas\u0131n\u0131 se\u00E7in (YAY_YEDEK)"))
        If VarType(f) = vbString Then If f = "" Then f = False
        If VarType(f) <> vbString Then Restore = "STOPPED: no file chosen.": Exit Function
    Else
        f = opt("file")
    End If
    Set r = ParseJson(ReadUtf8(CStr(f)))
    If r Is Nothing Then Stop_ "Not a backup file of this macro."
    If Not r.Exists("NSPR") Or Not r.Exists("MODEL") Then Stop_ "Not a backup file of this macro."
    If CStr(r("MODEL")) <> pjTxt Then Stop_ "The backup belongs to another model: " & r("MODEL") & ". Open: " & pjTxt
    Set spr = Tbl("NSPR", True): Set pay = CreateObject("Scripting.Dictionary")
    For Each k In r("NSPR").keys
        If Not spr.Exists(k) Then Stop_ "Node " & k & " of the backup has no spring in the open model."
        pay(k) = ToJson(r("NSPR")(k))
    Next k
    ayak = CStr(r("AYAK"))
    If IsArray(r("NEW_NODES")) Then Note "! " & UBound(r("NEW_NODES")) & U(" d\u00FC\u011F\u00FCme bu makro yeni yay eklemi\u015Fti; onlar silinmez, Civil NX'te siz silin.")
    If pay.Count = 0 Then Restore = "STOPPED: the backup holds no old spring." & vbLf & lg: Exit Function
    If askUser Then
        If UiMsg("Model: " & pjTxt & vbLf & "Ayak " & ayak & ": " & pay.Count & U(" d\u00FC\u011F\u00FCm\u00FCn yay\u0131 yede\u011Fe d\u00F6necek.") & vbLf & lg & vbLf & U("Devam edilsin mi?"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE) <> vbYes Then Restore = "STOPPED: cancelled.": Exit Function
    End If
    Note U("\u00D6nceki durum: ") & Backup(pay)
    Send pay
    ReadBack pay, True
    Restore = Finish()
End Function

' ---------------------------------------------------------------- helpers
Private Function Api(ByVal method As String, ByVal ep As String, ByVal body As String, ByRef resp As String) As Boolean
    Dim f As String
    If replay = "" Then Api = McApi(method, ep, body, resp, IIf(method = "GET", 3, 1)): Exit Function
    If method <> "GET" Then Exit Function
    f = replay & "\" & Mid$(ep, InStrRev(ep, "/") + 1) & ".json"
    If Len(Dir$(f)) = 0 Then resp = "{""message"":""""}" Else resp = ReadUtf8(f)
    Api = True
End Function

' records of a db table; emptyOk: an empty table gives an empty dictionary
Private Function Tbl(ByVal t As String, ByVal emptyOk As Boolean) As Object
    Dim resp As String, r As Object
    If Not Api("GET", "db/" & t, "", resp) Then Stop_ "db/" & t & " could not be read: " & Left$(resp, 200)
    Set r = ParseJson(resp)
    If Not r Is Nothing Then
        If r.Exists(t) Then Set Tbl = r(t): Exit Function
    End If
    If Not emptyOk Then Stop_ "The open model has no " & t & " table."
    Set Tbl = CreateObject("Scripting.Dictionary")
End Function

Private Function NdX(ByVal n As Long) As Double
    NdX = nodes(CStr(n))("X")
End Function

Private Function NdY(ByVal n As Long) As Double
    NdY = nodes(CStr(n))("Y")
End Function

Private Function NdZ(ByVal n As Long) As Double
    NdZ = nodes(CStr(n))("Z")
End Function

' column of the band / block whose key in row 2 is key
Private Function KeyCol(ws As Worksheet, ByVal key As Long) As Long
    Dim c As Long
    For c = 1 To ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1 Step BW
        If IsNum(ws.Cells(2, c).Value) Then
            If ws.Cells(2, c).Value = key Then KeyCol = c: Exit Function
        End If
    Next c
End Function

Private Function NumC(c As Range) As Double
    If Not IsNum(c.Value) Then Stop_ c.Worksheet.Name & "!" & c.Address(False, False) & " must hold a number."
    NumC = CDbl(c.Value)
End Function

Private Function PosC(c As Range) As Double
    PosC = NumC(c)
    If PosC <= 0 Then Stop_ c.Worksheet.Name & "!" & c.Address(False, False) & " must be > 0."
End Function

Private Function IsNum(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbLong, vbInteger, vbCurrency, vbSingle: IsNum = True
    End Select
End Function

Private Function CellTxt(ByVal v As Variant) As String
    If IsError(v) Then CellTxt = "#" Else CellTxt = Trim$(CStr(v))
End Function

Private Function Atn2(ByVal y As Double, ByVal x As Double) As Double
    If Abs(x) < 0.000000000001 Then
        Atn2 = IIf(y >= 0, PI_ / 2, -PI_ / 2)
    Else
        Atn2 = Atn(y / x)
        If x < 0 Then Atn2 = Atn2 + IIf(y >= 0, PI_, -PI_)
    End If
End Function

Private Sub Stop_(ByVal s As String)
    Err.Raise vbObjectError + 100, , s
End Sub

Private Sub Note(ByVal s As String)
    lg = lg & s & vbLf
End Sub

Private Sub NoteOnce(ByVal s As String)
    If InStr(1, lg, s, vbBinaryCompare) = 0 Then Note s
End Sub

Private Sub Prog(ByVal p As Double, ByVal s As String)
    If askUser Then UiProgress 100 * p, s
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
