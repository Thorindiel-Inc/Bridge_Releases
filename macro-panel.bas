Attribute VB_Name = "PANEL"
Option Explicit
Private Type MONINFO
    cb As Long
    mL As Long: mT As Long: mR As Long: mB As Long
    wL As Long: wT As Long: wR As Long: wB As Long
    flags As Long
End Type
#If Win64 Then
Private Declare PtrSafe Function GetWindowLongPtrW Lib "user32" (ByVal h As LongPtr, ByVal i As Long) As LongPtr
Private Declare PtrSafe Function SetWindowLongPtrW Lib "user32" (ByVal h As LongPtr, ByVal i As Long, ByVal v As LongPtr) As LongPtr
#Else
Private Declare PtrSafe Function GetWindowLongPtrW Lib "user32" Alias "GetWindowLongW" (ByVal h As LongPtr, ByVal i As Long) As LongPtr
Private Declare PtrSafe Function SetWindowLongPtrW Lib "user32" Alias "SetWindowLongW" (ByVal h As LongPtr, ByVal i As Long, ByVal v As LongPtr) As LongPtr
#End If
Private Declare PtrSafe Sub ApiSleep Lib "kernel32" Alias "Sleep" (ByVal ms As Long)
Private Declare PtrSafe Function FindWindowW Lib "user32" (ByVal c As LongPtr, ByVal t As LongPtr) As LongPtr
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal h As LongPtr, ByVal a As LongPtr, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal f As Long) As Long
Private Declare PtrSafe Function MonitorFromWindow Lib "user32" (ByVal h As LongPtr, ByVal f As Long) As LongPtr
Private Declare PtrSafe Function GetMonitorInfoW Lib "user32" (ByVal m As LongPtr, ByRef i As MONINFO) As Long
Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function ApiSetFocus Lib "user32" Alias "SetFocus" (ByVal h As LongPtr) As LongPtr
' ============================================================================
'  PANEL - the macro window of the workbook. The button MAKROLAR on INPUT opens it (PANEL_AC).
'  Left: every tool, by group. Right: what it does, its input fields, Run, progress, results log.
'  Add a tool = add one '@TOOL line to the module that holds the macro (owner 2026-11-12), in its
'  declaration lines; Tools() reads them. BuiltInTools() is the fallback for older modules.
'     '@TOOL Order|Group|Title|Macro|Sheet|Description|key~label~type~default;key~label~type~default[|Module2,Module3]
'     Order: sorts the list (10 DXF ... 140 updater; the group headings follow the order)
'     Sheet: empty, or the sheet the macro runs on; ? = span letter (4?_KILIF)
'     type: n number, c list (default = a/b/c, first entry is the default), s filled spans,
'     w list whose entries a function of this workbook returns (default = Module.Function, text a/b/c; read with UiTxt),
'     t text, may be empty (read with UiTxt)
'     optional 5th part of a field, key~label~type~default~ctl=1,2 (2026-12-03a): the field shows only
'     while the list field ctl is shown and has its entry 1 or 2 picked (1 = first entry); & joins parts
'     that must all hold, / separates alternatives (yay=3/yay=2&model=1,3); the window
'     re-lays the fields when such a list changes. A hidden field still hands its value to the macro
'     (a hidden number that is not a valid number is left out). Older PANEL versions ignore the part.
'     Module2..: more modules the macro runs; their versions are shown next to its own
'  Fields are drawn when the tool is picked, the last values are remembered in the workbook.
'  The window opens at a share of the monitor Excel is on and can be resized: Layout scales fonts and
'  controls with Zoom and gives the extra room to the results log. Everything is laid out in BASE_W x BASE_H.
'  The tool list is rows of labels: an MSForms ListBox drew at the wrong size on scaled screens.
'  Macros read them with UiNum / UiIdx. They call UiMsg, UiInput, UiInputS, UiChoice, UiTicks, UiProgress,
'  UiLog instead of MsgBox / InputBox: long texts scroll, nothing is cut off.
'  frmPanel and frmAsk are built here from code, so this module ships through the UPDATE feed.
'  Building needs "Trust access to the VBA project object model", as UPDATE does.
'  Turkish letters are written as \uXXXX (this file stays ASCII), see U().
' ============================================================================

Private Const SCRIPT_ID As String = "macro-panel"
Private Const SCRIPT_VERSION As String = "2026-12-19b"
Private Const SCRIPT_CHANGELOG As String = "App mode: UiFile asks the outside app for a file or folder. 2026-12-19a: An outside app can run a tool row through files (PANEL_APP_RUN); the window works as before. 2026-12-15a: Field types w (list read from the workbook) and t (text), read with UiTxt. 2026-12-03a: A field can show only for some choices of a list field of its tool (5th part of its @TOOL field: ctl=1,2, & for and, / for or); the fields are laid out again when that list changes. 2026-11-30b: window laid out like the Theme A picture (version pill, scrolling tool list, PARAMETRELER and SONUCLAR boxes); the first window after an UPDATE builds; question box with tick boxes (UiTicks); tool rows come from the @TOOL lines of the modules; tools start in workbooks whose file name has an apostrophe; the picked tool shows its modules and versions"
Private Const FORM_VERSION As String = "2026-12-03a"
Private Const ASK_VERSION As String = "2026-11-06d"
Private Const F_PANEL As String = "frmPanel"
Private Const F_ASK As String = "frmAsk"
Private Const C_DARK As Long = 5059095       ' RGB(23, 50, 77)
Private Const C_ACC As Long = 10841885       ' RGB(29, 111, 165)
Private Const C_ACCDARK As Long = 8473615    ' RGB(15, 76, 129)
Private Const C_HEADBG As Long = 16381684    ' RGB(244, 246, 249)
Private Const C_SIDEBG As Long = 16579320    ' RGB(248, 250, 252)
Private Const C_CARDBG As Long = 16645114    ' RGB(250, 251, 253)
Private Const C_HOVER As Long = 16446702     ' RGB(238, 244, 250)
Private Const C_SELBG As Long = 16577256     ' RGB(232, 242, 252)
Private Const C_BARBG As Long = 15920358     ' RGB(230, 236, 242)
Private Const C_BACK As Long = 16777215      ' RGB(255, 255, 255)
Private Const C_LINE As Long = 15393500      ' RGB(220, 226, 234)
Private Const C_WHITE As Long = 16777215
Private Const C_RED As Long = 2039992
Private Const C_AMBER As Long = 23464
Private Const BASE_W As Double = 920
Private Const BASE_H As Double = 600
Private Const HEAD_H As Double = 50
Private Const LIST_W As Double = 212
Private Const RX As Double = 234
Private Const ROWS_MAX As Long = 40
Private Const ROW_H As Double = 21
Private Const GRP_H As Double = 24
Private Const FONT_BASE As Double = 10
Private Const C_PILL As Long = 15788258      ' RGB(226, 232, 240)
Private Const C_GREEN As Long = 5081622      ' RGB(22, 138, 77)
Private Const C_TEXT As Long = 3945517       ' RGB(45, 52, 60)
Private Const C_MUTED As Long = 9470067      ' RGB(115, 128, 144)
Private Const C_STRIPE As Long = 16513269    ' RGB(245, 248, 251)
Private Const C_AMBERBG As Long = 14808574   ' RGB(254, 245, 225)
Private Const C_REDBG As Long = 15395325     ' RGB(253, 233, 234)
Private Const C_BLUEBG As Long = 16445668    ' RGB(228, 240, 250)
Private Const ASK_W As Double = 660
Private Const ASK_HEAD As Double = 62
Private Const ASK_KEY As Double = 138
Private Const ASK_KEYLEN As Long = 22
Private Const ASK_BTN As Double = 104
Private Const L_PLAIN As Long = 0
Private Const L_OK As Long = 1
Private Const L_WARN As Long = 2
Private Const L_BAD As Long = 3
Private Const L_HEAD As Long = 4
Private Const L_PICK As Long = 5
Private Const FIELD_ROW As Double = 44
Private Const FIELD_SLOTS As Long = 16   ' list fields whose Change the form passes on (fc0 .. fc15)

Private pForm As Object
Private listW As Double, rxNow As Double
Private toolList As Variant, rowTool() As Long, curTool As Long, curRow As Long, hovRow As Long
Private inLayout As Boolean, closed As Boolean, barPct As Double, zoomNow As Double, logW As Double
Private fKey() As String, fTyp() As String, fCnt As Long
Private fCond() As String, fSlots As Long, drawing As Boolean   ' field conditions (ctl=1,2), list fields hooked, DrawFields busy
Private vals As Object
Private uiBtn As Long, uiText As String, uiPick As Long, pickDef As Long, running As Boolean
Private tickItems As Variant, tickDef As String, tickRes As String   ' UiTicks: captions, 1/0 defaults, 1/0 answer
Private stepTxt As String, stepT As Double, runBad As Boolean   ' live log: open step, its start, a failure was logged
Private stopReq As Boolean, stopRaised As Boolean, runBack As Long   ' Durdur: asked, raised once; colour of the Run button
Private pHwnd As LongPtr   ' window handle of the macro window (FitWindow)
Private logBounce As Boolean   ' a question box was shown: the log needs its focus again
Private reActs As Long   ' times the macro window took the activation back (for the tests)
' app mode (PANEL_APP_RUN): on, its folder and file object, line and question counters, time of the last look for
' stop, last progress line, first failed log line, field text of the start line, picks of the list fields, events.txt
' could not be written, PickSheet found no sheet
Private appOn As Boolean, appDir As String, appFso As Object, appSeq As Long, appAsks As Long, appPollT As Double
Private appLast As String, appBad As String, appFields As String, appPick As Object, appLost As Boolean, appNoSheet As Boolean

' every tool row (owner 2026-11-12): the '@TOOL lines of the modules in this workbook, each module
' brings its own row; the built-in rows below only for a macro no module declares (a module older
' than its '@TOOL line, KILAVUZ, the updater) and for a workbook whose VBA project cannot be read.
' A row is order|group|title|macro|sheet|text|fields[|modules]; returned sorted by order, without it.
Private Function Tools() As Variant
    Dim own As Collection, all As Collection, seen As Object, r As Variant, b As Variant, i As Long, j As Long
    Dim out() As String, key() As Double, t As String, tk As Double, n As Long
    Set own = ModuleTools()
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare
    Set all = New Collection
    For Each r In own
        all.Add r
        seen(CStr(Split(r, "|")(3))) = True
    Next r
    b = BuiltInTools()
    For i = LBound(b) To UBound(b)
        If Not seen.Exists(CStr(Split(b(i), "|")(3))) Then all.Add b(i)
    Next i
    n = all.Count
    ReDim out(0 To n - 1): ReDim key(0 To n - 1)
    For i = 1 To n
        t = all(i)
        key(i - 1) = Val(Left$(t, InStr(t, "|") - 1))
        out(i - 1) = mid$(t, InStr(t, "|") + 1)
    Next i
    For i = 1 To n - 1                      ' insertion sort by order, stable
        t = out(i): tk = key(i): j = i - 1
        Do While j >= 0
            If key(j) <= tk Then Exit Do
            out(j + 1) = out(j): key(j + 1) = key(j): j = j - 1
        Loop
        out(j + 1) = t: key(j + 1) = tk
    Next i
    Tools = out
End Function

' the '@TOOL rows (order|group|...) in the declaration lines of the standard modules;
' empty without access to the VBA project
Private Function ModuleTools() As Collection
    Dim c As Object, cm As Object, i As Long, t As String
    Set ModuleTools = New Collection
    On Error Resume Next
    For Each c In ThisWorkbook.VBProject.VBComponents
        If c.Type = 1 Then
            Set cm = c.CodeModule
            For i = 1 To cm.CountOfDeclarationLines
                t = cm.lines(i, 1)
                If Left$(t, 7) = "'@TOOL " Then ModuleTools.Add mid$(t, 8)
            Next i
        End If
    Next c
    Err.Clear
End Function

Private Function BuiltInTools() As Variant
    BuiltInTools = Array( _
        "10|Girdiler|DXF'ten g\u00FCzergah oku|DXF_OKU_OLUSTUR||Plan DXF dosyas\u0131ndaki eksen ve aks \u00E7izgilerini okur, aks koordinatlar\u0131n\u0131 ve a\u00E7\u0131kl\u0131k yar\u0131\u00E7aplar\u0131n\u0131 INPUT sayfas\u0131na yazar.|", _
        "20|Girdiler|De\u011Ferleri \u00E7a\u011F\u0131r|DEGER_CAGIRMA.DEGER_CAGIRMA||Ana \u00E7al\u0131\u015Fma kitab\u0131ndan G_ adl\u0131 girdileri (MAPI anahtar\u0131 dahil) ve \u00F6nceki b\u00F6l\u00FCm\u00FCn son tablo, \u015Fekil ve sayfa numaralar\u0131n\u0131 bu dosyaya \u00E7eker.|", _
        "30|Girdiler|Temel tipine g\u00F6re sayfalar|KENAR_AYAK.TEMEL_SAYFALARI||Kenar aya\u011F\u0131n temel tipine (KAZIKLI / Y\u00DCZEYSEL) g\u00F6re kaz\u0131kl\u0131 veya y\u00FCzeysel temel sayfalar\u0131n\u0131 g\u00F6sterir, di\u011Ferini gizler (silmez); i\u00E7indekiler ve \u015Fekil / tablo listelerini yeniler.|", _
        "40|Girdiler|A\u00E7\u0131kl\u0131k b\u00F6l\u00FCmlerini g\u00FCncelle|BOLUMLERI_GUNCELLE||Dolu a\u00E7\u0131kl\u0131k say\u0131s\u0131na g\u00F6re 3. ve 4. b\u00F6l\u00FCm sayfalar\u0131n\u0131 ekler veya siler; sayfa s\u0131ras\u0131n\u0131, numaralar\u0131, ba\u015Fl\u0131klar\u0131 ve listeleri g\u00FCnceller.|", _
        "50|MIDAS modelleri|\u00DCstyap\u0131 modeli|MIDAS_USTYAPI_OLUSTUR||Civil NX'te a\u00E7\u0131k modele tek a\u00E7\u0131kl\u0131k \u0131zgara modelini kurar. A\u00E7\u0131k model silinir.|model~Model~c~A\u015Famal\u0131 (tasar\u0131m)/Dinamik (modlar);span~A\u00E7\u0131kl\u0131k~s~;strip~\u015Eerit aral\u0131\u011F\u0131 (m)~n~1.5;link~Link boyu (m)~n~0.35;kfix~Sabit yay rijitli\u011Fi (kN/m)~n~100000;mvek~Tek hat ve \u03B1=1 LM71 (a\u015Famal\u0131)~c~Hay\u0131r/Evet", _
        "60|MIDAS modelleri|K\u00F6pr\u00FC genel modeli|MIDAS_KOPRU_OLUSTUR||Civil NX'te a\u00E7\u0131k modele t\u00FCm k\u00F6pr\u00FC modelini kurar. A\u00E7\u0131k model silinir.|model~Model~c~Statik/Sismik/RTI;mesh~Eleman boyu (m)~n~1.5;link~Mesnet link boyu (m)~n~0.35;kfix~Sabit yatay rijitlik kh (kN/m)~n~100000;ll~Hareketli y\u00FCk (RTI)~c~Do\u011Frusal (MV)/Do\u011Frusal olmayan", _
        "70|MIDAS modelleri|Kenar ayak modeli|MIDAS_KENARAYAK_OLUSTUR||Civil NX'te a\u00E7\u0131k modele kenar aya\u011F\u0131n plak modelini kaz\u0131klar\u0131 veya zemin yaylar\u0131, y\u00FCkleri ve kombinasyonlar\u0131yla kurar (KA_SECIM, KA_TEMEL_TIPI). A\u00E7\u0131k model silinir.|", _
        "80|MIDAS sonu\u00E7lar\u0131|Modal analiz sonu\u00E7lar\u0131|MIDAS_MOD_OKU||Sismik modelden periyot, frekans ve k\u00FCtle kat\u0131l\u0131mlar\u0131n\u0131 MOD'a okur; en b\u00FCy\u00FCk X ve Y modlar\u0131n\u0131n \u015Fekillerini Z_YATAY'a resimler. Modele bir \u015Fey yazmaz.|islem~\u0130\u015Flem~c~Oku + resimle/Yaln\u0131z resimle/Yaln\u0131z oku;res~\u00C7\u00F6z\u00FCn\u00FCrl\u00FCk (px)~c~4000 px/3000 px/2000 px/Ekran boyutu", _
        "90|MIDAS sonu\u00E7lar\u0131|RTI sonu\u00E7lar\u0131|MIDAS_RTI_OKU||Civil NX'teki RTI modelinden ray gerilmesini ve yer de\u011Fi\u015Ftirmeleri RTI_SONUC'a, resimleri 3B_RTI_Y'ye yazar. Sonu\u00E7lar\u0131 de\u011Fi\u015Ftirmez.|islem~\u0130\u015Flem~c~Oku + resimle/Yaln\u0131z resimle/Yaln\u0131z oku;res~\u00C7\u00F6z\u00FCn\u00FCrl\u00FCk (px)~c~4000 px/3000 px/2000 px/Ekran boyutu", _
        "100|Kiri\u015F tasar\u0131m\u0131|MIDAS'tan hareketli y\u00FCk|MAK_LL.MAK_LL|4?_KILIF|Civil NX'te a\u00E7\u0131k a\u015Famal\u0131 modelden hareketli y\u00FCk kuvvetlerini okur, a\u00E7\u0131kl\u0131\u011F\u0131n LL tablosuna yazar (Tablo 27).|", _
        "110|Rapor|\u0130\u00E7indekiler|ICINDEKILER_AYARLA||\u0130\u00E7indekiler listesini sayfa numaralar\u0131 ve ba\u011Flant\u0131lar\u0131yla yeniden olu\u015Fturur.|", _
        "120|Rapor|\u015Eekil ve tablo listeleri|FIG_TAB_AYARLA||\u015Eekil ve tablo listelerini sayfa numaralar\u0131 ve ba\u011Flant\u0131lar\u0131yla yeniden olu\u015Fturur.|", _
        "130|Yard\u0131m|K\u0131lavuzlar|KILAVUZ_AC||Makro k\u0131lavuzlar\u0131n\u0131 taray\u0131c\u0131da a\u00E7ar.|", _
        "140|Yard\u0131m|Makro g\u00FCncellemesi|CheckBridgeMacroUpdates||Makrolar\u0131 yay\u0131nla kar\u015F\u0131la\u015Ft\u0131r\u0131r, yeni s\u00FCr\u00FCmleri kurar.|")
End Function

' tools whose macro is in this workbook; without access to the VBA project every tool is kept
Private Function Present(all As Variant) As Variant
    Dim i As Long, n As Long, out() As String, p As Variant
    ReDim out(0 To UBound(all))
    For i = LBound(all) To UBound(all)
        p = Split(all(i), "|")
        If HasMacro(CStr(p(2))) Then out(n) = all(i): n = n + 1
    Next i
    If n = 0 Then Present = all: Exit Function
    ReDim Preserve out(0 To n - 1)
    Present = out
End Function

Private Function HasMacro(ByVal m As String) As Boolean
    HasMacro = (MacroModule(m) <> "")
End Function

' standard module that holds the macro: "" = none, "*" = no access to the VBA project
Private Function MacroModule(ByVal m As String) As String
    Dim c As Object, cs As Object, modN As String, proc As String, p As Long, ln As Long
    On Error Resume Next
    Set cs = ThisWorkbook.VBProject.VBComponents
    If cs Is Nothing Then MacroModule = "*": Exit Function
    p = InStr(m, ".")
    If p > 0 Then modN = Left$(m, p - 1): proc = mid$(m, p + 1) Else proc = m
    For Each c In cs
        If c.Type = 1 And (modN = "" Or StrComp(c.Name, modN, vbTextCompare) = 0) Then
            ln = 0
            Err.Clear
            ln = c.CodeModule.ProcStartLine(proc, 0)
            If Err.Number = 0 And ln > 0 Then MacroModule = c.Name: Exit Function
        End If
    Next c
End Function

' SCRIPT_VERSION of a module as it is in this workbook: "" = no such module, "?" = no version line
Private Function ModVersion(ByVal modN As String) As String
    Dim cm As Object, i As Long, t As String, q As Long
    On Error Resume Next
    Set cm = ThisWorkbook.VBProject.VBComponents(modN).CodeModule
    If cm Is Nothing Then Exit Function
    ModVersion = "?"
    For i = 1 To cm.CountOfDeclarationLines
        t = Trim$(cm.lines(i, 1))
        If Left$(t, 1) <> "'" And InStr(1, t, "Const SCRIPT_VERSION ", vbTextCompare) > 0 Then
            q = InStr(t, """")
            If q > 0 Then ModVersion = mid$(t, q + 1, InStr(q + 1, t, """") - q - 1)
            Exit Function
        End If
    Next i
End Function

' module and version of the tool's macro, then of the modules in part 7 of its Tools() line,
' e.g. "MIDAS_MOD 2026-11-10a" (+ " . MODULE version" per extra module); "" without access to the VBA project
Private Function ToolVersions(ByVal spec As String) As String
    Dim p As Variant, m As String, s As String, x As Variant, v As String, nm As String
    p = Split(spec, "|")
    m = MacroModule(CStr(p(2)))
    If m = "" Or m = "*" Then Exit Function
    s = m & " " & ModVersion(m)
    If UBound(p) >= 6 Then
        For Each x In Split(CStr(p(6)), ",")
            nm = Trim$(CStr(x))
            If nm <> "" Then
                v = ModVersion(nm)
                If v = "" Then v = "yok"
                s = s & "  " & ChrW(183) & "  " & nm & " " & v
            End If
        Next x
    End If
    ToolVersions = s
End Function

Private Function CHK() As String
    CHK = ChrW(&H2714)
End Function

Private Function CRS() As String
    CRS = ChrW(&H2716)
End Function

' \uXXXX -> letter
Private Function U(ByVal s As String) As String
    Dim p As Long
    p = InStr(s, "\u")
    Do While p > 0
        s = Left$(s, p - 1) & ChrW(CLng("&H" & mid$(s, p + 2, 4))) & mid$(s, p + 6)
        p = InStr(p + 1, s, "\u")
    Loop
    U = s
End Function

Public Sub PANEL_AC()
    On Error GoTo Fail
    If closed Then
        Set pForm = Nothing
        closed = False
    End If
    If Not pForm Is Nothing Then
        pForm.Show vbModeless
        Exit Sub
    End If
    If appOn And FormVersion(F_PANEL) <> FORM_VERSION Then Exit Sub    ' no building while a macro runs
    EnsureForms
    Set pForm = VBA.UserForms.Add(F_PANEL)
    pForm.Caption = U("Makrolar")
    pForm.Controls("lblTitle").Caption = U("K\u00F6pr\u00FC Makrolar\u0131")
    pForm.Controls("lblSub").Caption = U("Bir ara\u00E7 se\u00E7in, alanlar\u0131 doldurun, \u00C7al\u0131\u015Ft\u0131r'a bas\u0131n")
    pForm.Controls("lblVer").Caption = "v" & SCRIPT_VERSION
    pForm.Controls("cmdRun").Caption = ChrW(&H25B6) & "  " & U("\u00C7al\u0131\u015Ft\u0131r")
    pForm.Controls("cmdCopy").Caption = U("Kopyala")
    pForm.Controls("cmdSave").Caption = U("Kaydet")
    pForm.Controls("cmdClear").Caption = U("Temizle")
    pForm.Controls("cmdClose").Caption = U("Kapat")
    pForm.Controls("lblLogCap").Caption = " " & U("SONU\u00C7LAR") & " "
    pForm.Controls("lblParamCap").Caption = " PARAMETRELER "
    FitCaption pForm.Controls("lblLogCap")
    FitCaption pForm.Controls("lblParamCap")
    FillTools
    Layout
    pForm.Show vbModeless
    FitWindow
    If appOn Then SetBusy True
    Exit Sub
Fail:
    MsgBox "The macro window could not open: " & Err.Description & vbCrLf & vbCrLf & _
           "File > Options > Trust Center > Macro Settings > Trust access to the VBA project object model.", vbExclamation, "PANEL"
End Sub

Public Sub PANEL_KUR()
    EnsureForms
End Sub

' test: opens the window on a tool, returns nothing
Public Sub PANEL_TEST(ByVal row As Long, ByVal txt As String)
    PANEL_AC
    EvRow row
    UiLog txt
    UiProgress 45, "test"
End Sub

' test: a fake run, Durdur pressed at step 3; the fake macro has its own handler whose cleanup
' reports progress again (the stop must raise only once); returns the states and the log
Public Function PANEL_STOPTEST() As String
    Dim s As String
    PANEL_AC
    pForm.Controls("txtLog").Text = ""
    running = True: stepTxt = "": runBad = False: stopReq = False: stopRaised = False
    SetBusy True
    s = "busy caption=" & pForm.Controls("cmdRun").Caption & ", enabled=" & pForm.Controls("cmdRun").Enabled
    s = s & vbLf & "fake macro: " & FakeMacro()
    s = s & vbLf & "after: caption=" & pForm.Controls("cmdRun").Caption & ", enabled=" & pForm.Controls("cmdRun").Enabled & ", UiStopped=" & UiStopped()
    FlushStep ""
    LogLine IIf(runBad Or stopReq, ChrW(215), ChrW(9632)), IIf(stopReq, "Durduruldu", "Bitti"), -1
    running = False: SetBusy False
    s = s & vbLf & "idle caption=" & pForm.Controls("cmdRun").Caption & ", enabled=" & pForm.Controls("cmdRun").Enabled
    PANEL_STOPTEST = s & vbLf & "LOG:" & vbLf & pForm.Controls("txtLog").Text
End Function

Private Function FakeMacro() As String
    Dim i As Long, done As Long
    On Error GoTo Fail
    For i = 1 To 10
        UiProgress i * 10, "table " & i & "/10  db/STAG"
        done = i
        If i = 3 Then EvRun
    Next i
    FakeMacro = "ran to the end (" & done & " steps): the stop did NOT act"
    Exit Function
Fail:
    FakeMacro = "stopped after step " & done & ": " & Err.Description
    On Error Resume Next
    UiProgress 100, "cleanup: units back"
    FakeMacro = FakeMacro & "; cleanup progress err=" & Err.Number
    UiMsg "STOPPED: " & Err.Description, vbExclamation, "Test"
End Function

' test: fakes a run from the window and returns the time of 500 steps in ms, then the log
Public Function PANEL_LOGTEST() As String
    Dim i As Long, t As Double
    PANEL_AC
    pForm.Controls("txtLog").Text = ""
    running = True: stepTxt = "": runBad = False
    LogLine ChrW(9658), "Test" & FieldText(), -1
    UiProgress 1, "table 1/3  db/NODE  12 kB"
    UiProgress 2, "table 1/3  db/NODE  12 kB"
    UiProgress 3, "read-back nodes"
    UiLog "Read-back:" & vbLf & "  nodes 10 / 10" & vbLf & "  elements 9 / 10  FAIL" & vbLf & "  ! cap fit: bearing off the web" & vbLf & "  key from INPUT!T3"
    UiProgress 4, "save"
    UiLog "Done: 3 tables"
    t = Timer
    For i = 1 To 500: UiProgress 5, "table " & i & "/500  db/STAG": Next i
    FlushStep IIf(runBad, ChrW(215), "")
    LogLine IIf(runBad, ChrW(215), ChrW(9632)), "Bitti", -1
    running = False
    PANEL_LOGTEST = Format$((Timer - t) * 1000#, "0") & " ms" & vbLf & LogState() & vbLf & pForm.Controls("txtLog").Text
End Function

' focus and caret of the log, for the tests
Private Function LogState() As String
    Dim a As String, cl As Long, lc As Long
    On Error Resume Next
    a = pForm.ActiveControl.Name
    With pForm.Controls("txtLog")
        cl = -1: lc = -1
        cl = .CurLine: lc = .LineCount
        LogState = "focus=" & a & ", caret " & .SelStart & " of " & Len(.Text) & " characters, line " & (cl + 1) & " / " & lc
    End With
End Function

' test: picks a row and returns the names and values of its fields; run = True presses Run and returns the log
Public Function PANEL_PROBE(ByVal row As Long, ByVal run As Boolean) As String
    Dim i As Long, s As String
    PANEL_AC
    EvRow row
    For i = 0 To fCnt - 1
        s = s & fKey(i) & "=" & pForm.Controls("p_" & fKey(i)).Value & ";"
    Next i
    If run Then
        EvRun
        s = s & " LOG[" & pForm.Controls("txtLog").Text & "] STEP[" & pForm.Controls("lblStep").Caption & "]"
    End If
    PANEL_PROBE = s
End Function

' test: picks the row of a macro, sets list fields (key=entry,key=entry or ; between, 1 = first entry) one by one as a user would, and
' returns the shown fields in their order with their place (key@left,top) and the hidden ones
Public Function PANEL_FIELDTEST(ByVal macro As String, ByVal picks As String) As String
    Dim i As Long, s As String, h As String, x As Variant, kv As Variant, k As Long
    PANEL_AC
    For k = 0 To ROWS_MAX - 1
        If rowTool(k) >= 0 Then
            If StrComp(CStr(Split(toolList(rowTool(k)), "|")(2)), macro, vbTextCompare) = 0 Then Exit For
        End If
    Next k
    If k >= ROWS_MAX Then PANEL_FIELDTEST = "no row for " & macro: Exit Function
    EvRow k
    If Len(picks) > 0 Then
        For Each x In Split(Replace(picks, ",", ";"), ";")
            kv = Split(x, "=")
            pForm.Controls("p_" & kv(0)).ListIndex = Val(kv(1)) - 1
        Next x
    End If
    For i = 0 To fCnt - 1
        With pForm.Controls("p_" & fKey(i))
            If .Visible Then s = s & fKey(i) & "@" & Format(.Left, "0") & "," & Format(.top, "0") & " " Else h = h & fKey(i) & " "
        End With
    Next i
    PANEL_FIELDTEST = "shown: " & Trim$(s) & " | hidden: " & Trim$(h) & " | slots " & fSlots
End Function

' test: every tool row this workbook shows, decoded, one per line (A/B check of the '@TOOL rows)
Public Function PANEL_TOOLROWS() As String
    Dim v As Variant, i As Long, s As String
    v = Present(Tools())
    For i = LBound(v) To UBound(v): s = s & U(CStr(v(i))) & vbLf: Next i
    PANEL_TOOLROWS = s
End Function

' test: titles of the tools this workbook shows
Public Function PANEL_TOOLS() As String
    Dim v As Variant, i As Long, s As String
    v = Present(Tools())
    For i = LBound(v) To UBound(v): s = s & U(CStr(Split(v(i), "|")(1))) & "; ": Next i
    PANEL_TOOLS = s
End Function

' test: module versions of every tool this workbook shows (no window), then ModVersion of a name
Public Function PANEL_VERTEST(ByVal modName As String) As String
    Dim v As Variant, i As Long, s As String
    v = Present(Tools())
    For i = LBound(v) To UBound(v)
        s = s & U(CStr(Split(v(i), "|")(1))) & " = " & ToolVersions(CStr(v(i))) & " ## "
    Next i
    PANEL_VERTEST = s & modName & " -> [" & ModVersion(modName) & "]"
End Function

' test: a yes / no dialog, the answer goes to the log
Public Sub PANEL_ASKTEST()
    UiLog "answer " & UiMsg("Test sorusu" & vbLf & String(200, "x"), vbYesNo + vbQuestion, "Deneme")
    UiLog "pick " & UiChoice("Hangi?", Array("Bir", "Iki"), "Deneme")
End Sub

' test: a fake run that first asks a question, as Kopru genel modeli does (the closed question box
' leaves the activation on another Excel window), then 300 steps; answer, focus and caret
Public Function PANEL_ASKRUNTEST() As String
    Dim i As Long, a As Long
    PANEL_AC
    pForm.Controls("txtLog").Text = ""
    running = True: stepTxt = "": runBad = False: stopReq = False: stopRaised = False: reActs = 0
    LogLine ChrW(9658), "Test" & FieldText(), -1
    a = UiMsg("Test: the open model is deleted. Continue?", vbYesNo + vbQuestion, "Test")
    For i = 1 To 300: UiProgress 5, "table " & i & "/300  db/STAG": Next i
    FlushStep ""
    LogLine ChrW(9632), "Bitti", -1
    running = False
    PANEL_ASKRUNTEST = "answer " & a & IIf(GetActiveWindow() = pHwnd, ", macro window active", ", another window active") & ", activation taken back " & reActs & " times" & vbLf & LogState()
End Function

' test: font of every shown list row (name size bold weight), and the list width
Public Function PANEL_ROWFONTS() As String
    Dim i As Long, s As String
    PANEL_AC
    s = "listW " & listW & vbLf
    For i = 0 To ROWS_MAX - 1
        With pForm.Controls("r" & i)
            If .Visible Then s = s & i & " " & .Font.Name & " " & .Font.Size & " bold=" & .Font.Bold & " w=" & .Font.Weight & " [" & .Caption & "]" & vbLf
        End With
    Next i
    PANEL_ROWFONTS = s
End Function

' test: state of the window
Public Function PANEL_STATE() As String
    If PanelOpen() Then
        PANEL_STATE = "open inside " & pForm.InsideWidth & " x " & pForm.InsideHeight & " zoom " & pForm.Zoom & " tool " & pForm.Controls("lblName").Caption & " log[" & pForm.Controls("txtLog").Text & "]"
    Else
        PANEL_STATE = "closed"
    End If
End Function

' MSForms windows have a fixed frame: this gives the window a sizing frame and a maximise button, then
' sizes it in pixels to a share of the monitor Excel is on (Application.Width is in other units than the form).
' The size change fires UserForm_Resize, so Layout follows.
Private Sub FitWindow()
    Dim h As LongPtr, s As LongPtr, cap As String, tmp As String, mi As MONINFO, w As Long, ht As Long
    On Error Resume Next
    cap = pForm.Caption
    tmp = "PNL" & Format(Timer * 1000, "0")
    pForm.Caption = tmp
    h = FindWindowW(StrPtr("ThunderDFrame"), StrPtr(tmp))
    pForm.Caption = cap
    pHwnd = h
    If h = 0 Then Exit Sub
    s = GetWindowLongPtrW(h, -16)
    SetWindowLongPtrW h, -16, s Or &H40000 Or &H10000
    SetWindowPos h, 0, 0, 0, 0, 0, &H27
    mi.cb = LenB(mi)
    If GetMonitorInfoW(MonitorFromWindow(Application.Hwnd, 2), mi) = 0 Then Exit Sub
    w = (mi.wR - mi.wL) * 0.66
    ht = (mi.wB - mi.wT) * 0.76
    SetWindowPos h, 0, mi.wL + ((mi.wR - mi.wL) - w) \ 2, mi.wT + ((mi.wB - mi.wT) - ht) \ 2, w, ht, &H14
End Sub

Public Sub EvResize()
    If pForm Is Nothing Or inLayout Then Exit Sub
    Layout
End Sub

' native 1:1 layout (Zoom 100, crisp text), placed top to bottom so nothing overlaps; the log takes the rest
Private Sub Layout()
    Dim w As Double, h As Double, rw As Double, c As Variant
    Dim y As Double, descH As Double, boxH As Double, logTop As Double, logHt As Double
    inLayout = True
    On Error GoTo Done
    pForm.Zoom = 100
    zoomNow = 1
    w = pForm.InsideWidth
    h = pForm.InsideHeight
    If w < 640 Then w = 640
    If h < 400 Then h = 400
    logW = w
    If listW <= 0 Then listW = LIST_W
    rxNow = listW + 22
    rw = w - rxNow - 18

    ' header: white band, hairline, version pill at the right
    pForm.Controls("lblHeadBack").Width = w
    pForm.Controls("lblHeadLine").Width = w
    pForm.Controls("lblVerBack").Left = w - 18 - 104
    pForm.Controls("lblVer").Left = w - 18 - 104

    ' tool list: a frame that scrolls when the rows do not fit
    pForm.Controls("fraList").Width = listW
    pForm.Controls("fraList").Height = h - HEAD_H - 1
    pForm.Controls("lblSideLine").Left = listW
    pForm.Controls("lblSideLine").Height = h - HEAD_H - 1
    For Each c In Array("lblName", "lblMod", "lblDesc", "lblParamBox", "lblBarBack", "lblBar", "lblStep", "lblLogBox", "cmdCopy")
        pForm.Controls(CStr(c)).Left = rxNow
    Next c
    pForm.Controls("lblParamCap").Left = rxNow + 10
    pForm.Controls("lblLogCap").Left = rxNow + 10
    pForm.Controls("txtLog").Left = rxNow + 7
    pForm.Controls("cmdSave").Left = rxNow + 80
    pForm.Controls("cmdClear").Left = rxNow + 160

    ' title, modules line, description; Run button right of the title
    pForm.Controls("cmdRun").Left = w - 18 - 112
    pForm.Controls("lblName").Width = rw - 124
    pForm.Controls("lblMod").Width = rw - 124
    pForm.Controls("lblDesc").Width = rw
    descH = FitLabel(pForm.Controls("lblDesc"), rw)
    y = pForm.Controls("lblDesc").top + descH + 12

    ' PARAMETRELER box
    boxH = PlaceFields(y, rw)
    If boxH > 0 Then y = y + boxH + 14

    ' progress: bar, step text at the left, percent at the right
    With pForm.Controls("lblBarBack"): .top = y: .Width = rw: End With
    With pForm.Controls("lblBar"): .top = y: .Width = rw * barPct / 100 + 0.1: End With
    With pForm.Controls("lblStep"): .top = y + 10: .Width = rw - 64: End With
    With pForm.Controls("lblPct"): .top = y + 10: .Left = rxNow + rw - 60: End With
    y = y + 34

    ' SONUCLAR box down to the footer, the log inside it
    logTop = y
    logHt = h - 44 - logTop
    If logHt < 60 Then logHt = 60
    With pForm.Controls("lblLogBox"): .top = logTop + 6: .Width = rw: .Height = logHt - 6: End With
    pForm.Controls("lblLogCap").top = logTop
    With pForm.Controls("txtLog"): .top = logTop + 16: .Width = rw - 14: .Height = logHt - 21: End With

    ' footer buttons
    For Each c In Array("cmdCopy", "cmdSave", "cmdClear", "cmdClose")
        pForm.Controls(CStr(c)).top = h - 34
    Next c
    pForm.Controls("cmdClose").Left = w - 18 - 76
Done:
    inLayout = False
End Sub

' a caption that sits on a box border: as wide as its text
Private Sub FitCaption(x As Object)
    On Error Resume Next
    x.AutoSize = True
    x.AutoSize = False
End Sub

' fields of the tool in the PARAMETRELER box: label above its box, two columns when there is room;
' returns the height of the box (0 = no fields, box hidden)
Private Function PlaceFields(ByVal topY As Double, ByVal rw As Double) As Double
    Dim i As Long, cols As Long, pad As Double, gap As Double, colW As Double
    Dim l As Double, t As Double, rows As Long, boxH As Double, nv As Long, v As Long, shown As Boolean
    For i = 0 To fCnt - 1
        shown = FieldShown(i, 0)
        pForm.Controls("q_" & fKey(i)).Visible = shown
        pForm.Controls("p_" & fKey(i)).Visible = shown
        If shown Then nv = nv + 1
    Next i
    pForm.Controls("lblParamBox").Visible = (nv > 0)
    pForm.Controls("lblParamCap").Visible = (nv > 0)
    If nv = 0 Then Exit Function
    pad = 12: gap = 18
    cols = IIf(rw - 2 * pad >= 400, 2, 1)
    colW = (rw - 2 * pad - gap * (cols - 1)) / cols
    rows = (nv + cols - 1) \ cols
    boxH = 16 + rows * FIELD_ROW + 4
    With pForm.Controls("lblParamBox"): .top = topY + 6: .Width = rw: .Height = boxH - 6: End With
    pForm.Controls("lblParamCap").top = topY
    For i = 0 To fCnt - 1
        If pForm.Controls("p_" & fKey(i)).Visible Then
            l = rxNow + pad + (v Mod cols) * (colW + gap)
            t = topY + 18 + (v \ cols) * FIELD_ROW
            With pForm.Controls("q_" & fKey(i))
                .Left = l: .top = t: .Width = colW: .Height = 15
            End With
            With pForm.Controls("p_" & fKey(i))
                .Left = l: .top = t + 16: .Width = colW: .Height = 22
            End With
            v = v + 1
        End If
    Next i
    PlaceFields = boxH
End Function

Private Sub FillTools()
    Dim i As Long, p As Variant, g As String, n As Long, y As Double
    toolList = Present(Tools())
    ReDim rowTool(0 To ROWS_MAX - 1)
    listW = ListWidth()
    y = 2
    For i = LBound(toolList) To UBound(toolList)
        p = Split(toolList(i), "|")
        If p(0) <> g Then
            g = p(0)
            RowText n, UpperTr(g), -1, y
            y = y + GRP_H
            n = n + 1
        End If
        RowText n, U(CStr(p(1))), i, y
        y = y + ROW_H
        n = n + 1
    Next i
    For i = n To ROWS_MAX - 1
        rowTool(i) = -1
        pForm.Controls("b" & i).Visible = False
        pForm.Controls("r" & i).Visible = False
    Next i
    With pForm.Controls("fraList")
        .ScrollHeight = y + 8
        .ScrollTop = 0
    End With
    curRow = -1: hovRow = -1
    EvRow 1
End Sub

' width of the tool list: the longest tool name in bold, its indent, room for the scroll bar
Private Function ListWidth() As Double
    Dim i As Long, m As Double, x As Object
    On Error GoTo Done
    Set x = pForm.Controls("r0")
    x.WordWrap = False
    x.Font.Size = 10
    x.Font.Bold = True
    For i = LBound(toolList) To UBound(toolList)
        x.Caption = U(CStr(Split(toolList(i), "|")(1)))
        x.AutoSize = True
        If x.Width > m Then m = x.Width
        x.AutoSize = False
    Next i
Done:
    x.Font.Bold = False
    m = m + 18 + 14 + 10
    If m < LIST_W Then m = LIST_W
    If m > 340 Then m = 340
    ListWidth = m
End Function

' one list row: background label b<n> (selection, hover) and text label r<n> on it; group rows are
' small grey capitals with room above them
Private Sub RowText(ByVal n As Long, ByVal txt As String, ByVal tool As Long, ByVal y As Double)
    Dim hdr As Boolean
    If n >= ROWS_MAX Then Err.Raise 513, , "More list rows than ROWS_MAX"
    rowTool(n) = tool
    hdr = (tool < 0)
    With pForm.Controls("b" & n)
        .Visible = True
        .Left = 0: .top = y: .Width = listW: .Height = IIf(hdr, GRP_H, ROW_H)
        .BackColor = C_SIDEBG
    End With
    With pForm.Controls("r" & n)
        .Visible = True
        .Caption = txt
        .Left = IIf(hdr, 10, 18)
        .Width = listW - .Left
        .Font.Size = IIf(hdr, 8.5, 10)
        .Font.Bold = False
        .Font.Weight = 400
        .ForeColor = IIf(hdr, C_MUTED, C_TEXT)
        .Height = IIf(hdr, 13, 15)
        .top = IIf(hdr, y + GRP_H - 15, y + (ROW_H - 15) / 2)
    End With
End Sub

' Turkish capitals: i -> I with dot, dotless i -> I
Private Function UpperTr(ByVal s As String) As String
    s = U(s)
    s = Replace(s, "i", ChrW(304), , , vbBinaryCompare)
    s = Replace(s, ChrW(305), "I", , , vbBinaryCompare)
    UpperTr = UCase$(s)
End Function

Public Sub EvHover(ByVal k As Long)
    If pForm Is Nothing Or running Then Exit Sub
    If k = hovRow Then Exit Sub
    If hovRow >= 0 And hovRow <> curRow Then pForm.Controls("b" & hovRow).BackColor = C_SIDEBG
    hovRow = -1
    If k >= 0 And k < ROWS_MAX Then
        If rowTool(k) >= 0 And k <> curRow Then
            pForm.Controls("b" & k).BackColor = C_HOVER
            hovRow = k
        End If
    End If
End Sub

Public Sub EvRow(ByVal k As Long)
    Dim p As Variant
    If pForm Is Nothing Or running Then Exit Sub
    If k < 0 Or k >= ROWS_MAX Then Exit Sub
    If rowTool(k) < 0 Then Exit Sub
    If curRow >= 0 Then
        pForm.Controls("b" & curRow).BackColor = C_SIDEBG
        With pForm.Controls("r" & curRow)
            .ForeColor = C_TEXT
            .Font.Bold = False
            .Font.Weight = 400
        End With
    End If
    curRow = k
    If hovRow = k Then hovRow = -1
    pForm.Controls("b" & k).BackColor = C_SELBG
    With pForm.Controls("r" & k)
        .ForeColor = C_ACCDARK
        .Font.Bold = True
    End With
    curTool = rowTool(k)
    p = Split(toolList(curTool), "|")
    pForm.Controls("lblName").Caption = U(CStr(p(1)))
    pForm.Controls("lblDesc").Caption = U(CStr(p(4)))
    ShowVersions
    DrawFields CStr(p(5))
End Sub

Private Sub ShowVersions()
    On Error Resume Next
    pForm.Controls("lblMod").Caption = ToolVersions(CStr(toolList(curTool)))
End Sub

' input fields of the tool, in the PARAMETRELER box
Private Sub DrawFields(ByVal spec As String)
    Dim i As Long, a As Variant, q As Variant, c As Object, o As Variant, keep As String
    drawing = True
    UnhookFields
    For i = pForm.Controls.Count - 1 To 0 Step -1
        If Left$(pForm.Controls(i).Name, 2) = "p_" Or Left$(pForm.Controls(i).Name, 2) = "q_" Then pForm.Controls.Remove pForm.Controls(i).Name
    Next i
    fCnt = 0
    If spec <> "" Then
        a = Split(spec, ";")
        ReDim fKey(0 To UBound(a)): ReDim fTyp(0 To UBound(a)): ReDim fCond(0 To UBound(a))
        For i = 0 To UBound(a)
            q = Split(a(i), "~")
            fKey(i) = q(0): fTyp(i) = q(2): fCnt = fCnt + 1
            If UBound(q) >= 4 Then fCond(i) = Trim$(CStr(q(4)))
            Set c = pForm.Controls.Add("Forms.Label.1", "q_" & q(0), True)
            c.BackStyle = 0: c.ForeColor = C_TEXT: c.WordWrap = False
            c.Font.Name = "Segoe UI": c.Font.Size = 9.5: c.Caption = U(CStr(q(1)))
            If q(2) = "n" Or q(2) = "t" Then
                Set c = pForm.Controls.Add("Forms.TextBox.1", "p_" & q(0), True)
                If q(2) = "t" Then c.Text = mid$(Remembered(CStr(q(0)), "=" & q(3)), 2) Else c.Text = Remembered(CStr(q(0)), CStr(q(3)))
                c.TextAlign = 1
            Else
                Set c = pForm.Controls.Add("Forms.ComboBox.1", "p_" & q(0), True)
                c.style = 2
                If q(2) = "s" Then
                    FillSpans c
                ElseIf q(2) = "w" Then
                    FillWorkbook c, CStr(q(3))
                Else
                    For Each o In Split(q(3), "/"): c.AddItem U(CStr(o)): Next o
                End If
                keep = Remembered(CStr(q(0)), "0")
                If q(2) = "w" Then keep = CStr(ListPos(c, mid$(keep, 2)))
                If c.ListCount > 0 Then c.ListIndex = IIf(Val(keep) < c.ListCount, Val(keep), 0)
                HookField c
            End If
            c.Font.Name = "Segoe UI": c.Font.Size = FONT_BASE: c.ForeColor = C_TEXT: c.BackColor = C_WHITE
            c.SpecialEffect = 0: c.BorderStyle = 1: c.BorderColor = C_LINE
        Next i
    End If
    drawing = False
    If zoomNow > 0 Then Layout
End Sub

' a list field of the tool: its Change goes through the form's next free fc slot to EvField (a field added at
' run time has no event procedure of its own); without the slot (more than FIELD_SLOTS lists, or a form older
' than FORM_VERSION 2026-12-03a) the fields are laid out only when the tool is picked
Private Sub HookField(c As Object)
    If fSlots >= FIELD_SLOTS Then Exit Sub
    On Error Resume Next
    CallByName pForm, "fc" & fSlots, VbSet, c
    If Err.Number = 0 Then fSlots = fSlots + 1
End Sub

Private Sub UnhookFields()
    Dim k As Long
    On Error Resume Next
    For k = 0 To fSlots - 1
        CallByName pForm, "fc" & k, VbSet, Nothing
    Next k
    fSlots = 0
End Sub

' a list field changed: the fields that depend on it show or hide
Public Sub EvField(ByVal k As Long)
    If pForm Is Nothing Or drawing Or running Then Exit Sub
    If zoomNow > 0 Then Layout
End Sub

' field i is shown: no condition, or one of its alternatives (split by /) holds, an alternative holding when all its
' parts (split by &) hold, a part ctl=1,2 holding when list field ctl is shown and has entry 1 or 2 picked (1 = first);
' a part naming an unknown key or a field that is not a list, or that does not parse, counts as holding
Private Function FieldShown(ByVal i As Long, ByVal depth As Long) As Boolean
    Dim alt As Variant, part As Variant, ok As Boolean
    FieldShown = True
    If depth > fCnt Then Exit Function
    If Len(fCond(i)) = 0 Then Exit Function
    For Each alt In Split(fCond(i), "/")
        ok = True
        For Each part In Split(alt, "&")
            If Not CondHolds(Trim$(CStr(part)), i, depth) Then ok = False: Exit For
        Next part
        If ok Then Exit Function
    Next alt
    FieldShown = False
End Function

Private Function CondHolds(ByVal c As String, ByVal i As Long, ByVal depth As Long) As Boolean
    Dim p As Long, ctl As String, j As Long, pick As Long, o As Variant
    CondHolds = True
    p = InStr(c, "=")
    If p < 2 Then Exit Function
    ctl = Trim$(Left$(c, p - 1))
    For j = 0 To fCnt - 1
        If fKey(j) = ctl And j <> i Then Exit For
    Next j
    If j >= fCnt Then Exit Function
    If fTyp(j) <> "c" Then Exit Function
    CondHolds = False
    If Not FieldShown(j, depth + 1) Then Exit Function
    If appPick Is Nothing Then pick = pForm.Controls("p_" & fKey(j)).ListIndex + 1 Else pick = appPick(fKey(j))
    For Each o In Split(mid$(c, p + 1), ",")
        If Val(o) = pick Then CondHolds = True: Exit Function
    Next o
End Function

Private Sub FillSpans(c As Object)
    Dim o As Variant
    For Each o In Split(SpanItems(), vbLf): c.AddItem CStr(o): Next o
End Sub

' entries of an s field, the filled spans, one per line
Private Function SpanItems() As String
    Dim r As Range, i As Long, s As String
    On Error Resume Next
    Set r = ThisWorkbook.nameS("G_HESAP_ACIKLIK").RefersToRange
    On Error GoTo 0
    If r Is Nothing Then Exit Function
    For i = 1 To r.Cells.Count
        If IsNumeric(r.Cells(i).Value) And Not IsEmpty(r.Cells(i).Value) Then
            If r.Cells(i).Value > 0 Then s = s & IIf(s = "", "", vbLf) & U("A\u00E7\u0131kl\u0131k ") & i & ": " & r.Cells(i).Value & " m"
        End If
    Next i
    SpanItems = s
End Function

Private Sub FillWorkbook(c As Object, ByVal fn As String)
    Dim o As Variant
    For Each o In Split(WorkbookItems(fn), "/"): c.AddItem CStr(o): Next o
End Sub

' entries of a w field: text a/b/c from a function of this workbook; empty when it is missing or fails
Private Function WorkbookItems(ByVal fn As String) As String
    On Error Resume Next
    WorkbookItems = CStr(Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & fn))
End Function

Private Function ListPos(c As Object, ByVal txt As String) As Long
    Dim i As Long
    For i = 0 To c.ListCount - 1
        If CStr(c.List(i)) = txt Then ListPos = i: Exit Function
    Next i
End Function

Private Function Remembered(ByVal key As String, ByVal def As String) As String
    Dim n As String
    n = "PNL_" & curTool & "_" & key
    Remembered = def
    On Error Resume Next
    Remembered = CStr(ThisWorkbook.CustomDocumentProperties(n).Value)
End Function

Private Sub Remember(ByVal key As String, ByVal v As String)
    Dim n As String
    n = "PNL_" & curTool & "_" & key
    On Error Resume Next
    ThisWorkbook.CustomDocumentProperties(n).Value = v
    If Err.Number <> 0 Then
        Err.Clear
        ThisWorkbook.CustomDocumentProperties.Add Name:=n, LinkToContent:=False, Type:=4, Value:=v
    End If
End Sub

' reads the fields; False if a number is wrong
Private Function ReadFields() As Boolean
    Dim i As Long, c As Object, t As String
    Set vals = CreateObject("Scripting.Dictionary")
    For i = 0 To fCnt - 1
        Set c = pForm.Controls("p_" & fKey(i))
        If fTyp(i) = "n" Then
            t = NumText(c.Text)
            If Not NumOk(t) Then
                If Not FieldShown(i, 0) Then GoTo NextField
                UiMsg U("Say\u0131 girin: ") & pForm.Controls("q_" & fKey(i)).Caption, vbExclamation, U("Makrolar")
                Exit Function
            End If
            vals(fKey(i)) = Val(t)
            Remember fKey(i), c.Text
        ElseIf fTyp(i) = "t" Or fTyp(i) = "w" Then
            vals(fKey(i)) = CStr(c.Text)
            Remember fKey(i), "=" & CStr(c.Text)      ' "=": an emptied field stays empty
        Else
            vals(fKey(i)) = c.ListIndex + 1
            If fTyp(i) = "s" Then vals(fKey(i)) = SpanNo(CStr(c.Text))
            Remember fKey(i), CStr(c.ListIndex)
        End If
NextField:
    Next i
    ReadFields = True
End Function

Private Function NumText(ByVal t As String) As String
    NumText = Replace(Trim$(t), ",", ".")
End Function

' a number field holds a number above 0
Private Function NumOk(ByVal t As String) As Boolean
    t = NumText(t)
    NumOk = Not (Len(t) = 0 Or Val(t) <= 0 Or Not IsNumeric(Replace(t, ".", "0")))
End Function

Private Function SpanNo(ByVal t As String) As Long
    Dim p As Long
    p = InStr(t, ":")
    If p > 0 Then SpanNo = Val(mid$(t, InStrRev(t, " ", p) + 1))
End Function

Public Function UiHas(ByVal key As String) As Boolean
    If Not vals Is Nothing Then UiHas = vals.Exists(key)
End Function

Public Function UiTxt(ByVal key As String, ByVal def As String) As String
    UiTxt = def
    If UiHas(key) Then UiTxt = CStr(vals(key))
End Function

Public Function UiNum(ByVal key As String, ByVal def As Double) As Double
    UiNum = def
    If UiHas(key) Then UiNum = vals(key)
End Function

Public Function UiIdx(ByVal key As String, ByVal def As Long) As Long
    UiIdx = def
    If UiHas(key) Then UiIdx = vals(key)
End Function

Public Sub EvRun()
    Dim k As Long, p As Variant, sh As String, t As Single, msg As String
    ' while a macro runs, the button is Durdur: the click asks the macro to stop at its next step
    If running Then
        RequestStop
        Exit Sub
    End If
    k = curRow
    If k < 0 Then Exit Sub
    p = Split(toolList(rowTool(k)), "|")
    On Error GoTo Fail
    If StrComp(CStr(p(2)), "CheckBridgeMacroUpdates", vbTextCompare) = 0 Then
        ' UPDATE rewrites this module too, and rewriting a module whose code is running crashed
        ' Excel (2026-11-09). So the window hides and the updater starts from Excel's idle loop,
        ' after this click has returned and no PANEL code runs.
        closed = True
        pForm.Hide
        Application.OnTime Now, "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!CheckBridgeMacroUpdates"
        Exit Sub
    End If
    If Not ReadFields() Then Exit Sub
    If p(3) <> "" Then
        sh = PickSheet(CStr(p(3)))
        If sh = "" Then Exit Sub
        ThisWorkbook.Worksheets(sh).Activate
    End If
    running = True
    SetBusy True
    stepTxt = "": runBad = False: stopReq = False: stopRaised = False
    LogLine ChrW(9658), U(CStr(p(1))) & FieldText() & VerText(toolList(rowTool(k))), -1
    SetBar 0, U("\u00C7al\u0131\u015F\u0131yor...")
    t = Timer
    Application.run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & p(2)
    FlushStep IIf(runBad, ChrW(215), "")
    SetBar 100, U("Bitti: ") & Format(Timer - t, "0") & " s"
    LogLine IIf(runBad Or stopReq, ChrW(215), ChrW(9632)), IIf(stopReq, U("Durduruldu: "), IIf(runBad, U("Bitti, hata var: "), U("Bitti: "))) & Format(Timer - t, "0") & " s", -1
    AddText ""
Done:
    running = False
    stepTxt = ""
    Set vals = Nothing
    SetBusy False
    Exit Sub
Fail:
    msg = Err.Description
    FlushStep ChrW(215)
    LogLine ChrW(215), U("DURDU: ") & msg, -1
    AddText ""
    SetBar 0, U("Durdu")
    Resume Done
End Sub

Private Function PickSheet(ByVal pat As String) As String
    Dim ws As Worksheet, c As New Collection, i As Long, a() As String
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name Like pat Then c.Add ws.Name
    Next ws
    appNoSheet = (c.Count = 0)
    If c.Count = 0 Then
        UiMsg U("Sayfa bulunamad\u0131: ") & pat, vbExclamation, U("Makrolar")
    ElseIf c.Count = 1 Then
        PickSheet = c(1)
    Else
        ReDim a(1 To c.Count)
        For i = 1 To c.Count: a(i) = c(i): Next i
        i = UiChoice(U("Hangi a\u00E7\u0131kl\u0131k?"), a, U("Makrolar"))
        If i > 0 Then PickSheet = a(i)
    End If
End Function

Private Sub SetBusy(ByVal busy As Boolean)
    If pForm Is Nothing Then Exit Sub
    With pForm.Controls("cmdRun")
        If busy Then
            runBack = .BackColor
            .Caption = "Durdur": .BackColor = C_RED
        Else
            .Caption = ChrW(&H25B6) & "  " & U("\u00C7al\u0131\u015Ft\u0131r")
            If runBack <> 0 Then .BackColor = runBack
        End If
        .Enabled = True
    End With
    pForm.Repaint
End Sub

' Durdur pressed: the running macro stops at its next progress step (UiProgress raises once);
' a Civil NX request already sent is finished first
Private Sub RequestStop()
    If stopReq Then Exit Sub
    stopReq = True
    If PanelOpen() Then
        With pForm.Controls("cmdRun")
            .Caption = "Duruyor...": .Enabled = False
        End With
    End If
    LogLine ChrW(215), U("Durdurma istendi: makro bir sonraki ad\u0131mda duracak (g\u00F6nderilmi\u015F bir Civil NX iste\u011Fi \u00F6nce biter)."), -1
    If PanelOpen() Then pForm.Repaint
End Sub

' for macros that want to check between their own steps
Public Function UiStopped() As Boolean
    DoEvents
    If appOn Then AppPoll
    UiStopped = (running And stopReq)
End Function

Public Sub EvClear()
    pForm.Controls("txtLog").Text = ""
End Sub

Public Sub EvSave()
    Dim v As Variant, f As Integer
    v = Application.GetSaveAsFilename("makro_sonuc.txt", "Text (*.txt),*.txt")
    If VarType(v) = vbBoolean Then Exit Sub
    f = FreeFile
    Open CStr(v) For Output As #f
    Print #f, pForm.Controls("txtLog").Text;
    Close #f
End Sub

Public Sub EvCopy()
    With pForm.Controls("txtLog")
        .SetFocus
        .SelStart = 0
        .SelLength = Len(.Text)
        .Copy
    End With
End Sub

' asked by the form before it closes itself. The form must unload itself: Unload from this module
' inside its click or close event did nothing and the error was hidden.
Public Function EvCanClose() As Boolean
    If running Then
        UiLog U("Makro \u00E7al\u0131\u015F\u0131rken pencere kapat\u0131lamaz.")
        Exit Function
    End If
    closed = True
    EvCanClose = True
End Function

' ---- what the other modules call ----
Private Function PanelOpen() As Boolean
    PanelOpen = Not pForm Is Nothing And Not closed
End Function

' log, progress and questions have a place to go: the window, or the files of an app run
Private Function PanelLive() As Boolean
    PanelLive = appOn Or PanelOpen()
End Function

' every log line: time, a mark from the start of the line (x stop / fail, triangle warning,
' tick done, bullet otherwise), the text. Lines 2.. of one call are indented under it.
Public Sub UiLog(ByVal txt As String)
    Dim ln As Variant, first As Boolean, mk As String
    If Not PanelLive() Then Exit Sub
    If Len(Trim$(Replace(Replace(txt, vbCr, ""), vbLf, ""))) = 0 Then AddText "": Exit Sub
    first = True
    For Each ln In Split(Replace(txt, vbCrLf, vbLf), vbLf)
        mk = MarkOf(CStr(ln))
        If mk = ChrW(215) And running Then
            If Not runBad Then appBad = Trim$(ln)
            runBad = True
        End If
        If first Then
            FlushStep IIf(mk = ChrW(215), mk, "")
            LogLine IIf(mk = "", ChrW(8226), mk), CStr(ln), -1
            first = False
        ElseIf Len(Trim$(ln)) > 0 And appOn Then
            AppEvent "log", mk, ln
        ElseIf Len(Trim$(ln)) > 0 Then
            AddText Space$(9) & IIf(mk = "", " ", mk) & " " & ln
        End If
    Next ln
    If Not appOn Then pForm.Repaint
    DoEvents
End Sub

' progress bar; during a run from the window a new step text also closes the last step in the log.
' After Durdur it raises one error, so the macro stops through its own error handling (cleanup runs).
Public Sub UiProgress(ByVal pct As Double, ByVal txt As String)
    If Not PanelLive() Then Exit Sub
    If appOn Then AppPoll
    If running And stopReq And Not stopRaised Then
        stopRaised = True
        FlushStep ChrW(215)
        Err.Raise vbObjectError + 900, "PANEL", U("Durduruldu (Durdur d\u00FC\u011Fmesi). Yar\u0131m kalan bir MIDAS modeli eksiktir: yeniden kurun.")
    End If
    If running And txt <> stepTxt Then
        FlushStep ""
        stepTxt = txt: stepT = Timer
    End If
    SetBar pct, txt
End Sub

' live log: the open step with its mark (up = sent, down = read, tick = other) and its time
Private Sub FlushStep(ByVal mark As String)
    Dim d As Double
    If stepTxt = "" Then Exit Sub
    If mark = "" Then mark = StepMark(stepTxt)
    d = Timer - stepT
    If d < 0 Then d = d + 86400#
    LogLine mark, stepTxt, d
    stepTxt = ""
End Sub

Private Function StepMark(ByVal s As String) As String
    s = LCase$(s)
    If InStr(s, "read") > 0 Or InStr(s, "check") > 0 Or InStr(s, "oku") > 0 Then
        StepMark = ChrW(8595)
    ElseIf InStr(s, "table") > 0 Or InStr(s, "import") > 0 Or InStr(s, "delete") > 0 Or InStr(s, "send") > 0 Then
        StepMark = ChrW(8593)
    Else
        StepMark = ChrW(8730)
    End If
End Function

' mark of a message line, read from its start only (INPUT!T3 inside a line is no warning)
Private Function MarkOf(ByVal s As String) As String
    Dim u As String
    u = UCase$(Trim$(s))
    If Left$(u, 4) = "FAIL" Or Left$(u, 7) = "STOPPED" Or Left$(u, 5) = "DURDU" Or Left$(u, 10) = "NOT SAVED:" Or _
       Right$(u, 4) = "FAIL" Or InStr(u, ": FAIL") > 0 Or InStr(u, "  FAIL") > 0 Then
        MarkOf = ChrW(215)
    ElseIf Left$(u, 1) = "!" Or Left$(u, 4) = "WARN" Or Left$(u, 5) = "UYARI" Or Left$(u, 9) = "NOT SAVED" Then
        MarkOf = ChrW(9650)
    ElseIf Left$(u, 4) = "DONE" Or Left$(u, 5) = "SAVED" Or Left$(u, 5) = "BITTI" Then
        MarkOf = ChrW(8730)
    End If
End Function

Private Sub LogLine(ByVal mark As String, ByVal txt As String, ByVal secs As Double)
    Dim s As String
    If appOn Then
        AppEvent "log", mark, txt & IIf(secs >= 0, "  " & Format$(secs, "0.0") & " s", "")
        Exit Sub
    End If
    s = Format$(Now, "hh:nn:ss") & " " & mark & " " & txt
    If secs >= 0 Then
        If Len(s) < 58 Then s = s & Space$(58 - Len(s))
        s = s & " " & Format$(secs, "0.0") & " s"
    End If
    AddText s
End Sub

Private Sub AddText(ByVal s As String)
    If appOn Then AppEvent "log", "", s: Exit Sub
    If Not PanelOpen() Then Exit Sub
    With pForm.Controls("txtLog")
        .Text = .Text & s & vbLf
    End With
    LogToEnd
End Sub

' last line in view: an MSForms text box scrolls to its caret, and shows the scroll bar of text
' set by code, only while it has the focus and its window is the active one in Excel (owner
' 2026-11-09: the log stayed at its first lines, no scroll bar; with 09h it stopped after the
' question of Kopru genel modeli, because a closed question box leaves the activation on the
' workbook window, and the log keeps the focus but no longer scrolls to its caret, measured
' 2026-11-09). During a run the macro window takes the activation back (SetFocus acts in Excel's
' own thread: it does not bring Excel in front of Civil NX); after a question box the focus goes
' to Kopyala and back, which makes the log scroll again; the log keeps the focus, so the wheel
' and the keys scroll it during and after the run; outside a run a field the user is in keeps
' the focus.
Private Sub LogToEnd()
    Dim had As String
    On Error Resume Next
    had = pForm.ActiveControl.Name
    If running Then
        If pHwnd <> 0 Then
            If GetActiveWindow() <> pHwnd Then ApiSetFocus pHwnd: logBounce = True: reActs = reActs + 1
        End If
    ElseIf Left$(had, 2) = "p_" Then
        Exit Sub
    End If
    With pForm.Controls("txtLog")
        If logBounce And had = "txtLog" Then pForm.Controls("cmdCopy").SetFocus
        logBounce = False
        If running Or had <> "txtLog" Then .SetFocus
        .SelStart = Len(.Text)
    End With
End Sub

' the module versions of the tool, for the start line of a run
Private Function VerText(ByVal spec As String) As String
    Dim s As String
    s = ToolVersions(spec)
    If s <> "" Then VerText = "  " & s
End Function

' the field values of the tool, for the start line of a run
Private Function FieldText() As String
    Dim i As Long, s As String
    On Error Resume Next
    For i = 0 To fCnt - 1
        If FieldShown(i, 0) Then s = s & IIf(s = "", "", ", ") & pForm.Controls("q_" & fKey(i)).Caption & " " & pForm.Controls("p_" & fKey(i)).Text
    Next i
    If s <> "" Then FieldText = "  (" & s & ")"
End Function

Private Sub SetBar(ByVal pct As Double, ByVal txt As String)
    If Not PanelLive() Then Exit Sub
    If pct < 0 Then pct = 0
    If pct > 100 Then pct = 100
    If appOn Then
        If appLast <> Format$(pct, "0") & " " & txt Then AppEvent "progress", Format$(pct, "0"), txt
        appLast = Format$(pct, "0") & " " & txt
        DoEvents
        Exit Sub
    End If
    barPct = pct
    pForm.Controls("lblBar").Width = pForm.Controls("lblBarBack").Width * pct / 100 + 0.1
    pForm.Controls("lblStep").Caption = txt
    pForm.Controls("lblPct").Caption = Format(pct, "0") & "%"
    pForm.Repaint
    DoEvents
End Sub

' same arguments as MsgBox. With the window open a plain message goes to the log.
Public Function UiMsg(ByVal prompt As String, Optional ByVal buttons As Long = vbOKOnly, Optional ByVal title As String = "") As Long
    Dim kind As Long, style As Long
    kind = buttons And 7
    style = buttons And 112
    If kind = vbOKOnly And running And stopReq And PanelLive() Then UiLog prompt: UiMsg = vbOK: Exit Function
    If kind = vbOKOnly And style <> vbCritical And style <> vbExclamation And PanelLive() Then
        UiLog prompt
        UiMsg = vbOK
        Exit Function
    End If
    If PanelLive() And kind = vbOKOnly Then UiLog prompt
    AskDialog prompt, IIf(title = "", "Makro", title), kind, style, False, "", Empty, ((buttons And 768) \ 256) + 1
    Select Case kind
        Case vbYesNo: UiMsg = IIf(uiBtn = 1, vbYes, vbNo)
        Case vbYesNoCancel: UiMsg = Choose(uiBtn + 1, vbCancel, vbYes, vbNo, vbCancel)
        Case vbOKCancel: UiMsg = IIf(uiBtn = 1, vbOK, vbCancel)
        Case Else: UiMsg = vbOK
    End Select
    If kind <> vbOKOnly And PanelLive() Then LogLine "?", FirstLine(prompt) & "  -> " & AnswerText(UiMsg), -1
End Function

Private Function FirstLine(ByVal s As String) As String
    s = Replace(s, vbCr, "")
    If InStr(s, vbLf) > 0 Then s = Left$(s, InStr(s, vbLf) - 1)
    FirstLine = s
End Function

Private Function AnswerText(ByVal a As Long) As String
    Select Case a
        Case vbYes: AnswerText = "Evet"
        Case vbNo: AnswerText = U("Hay\u0131r")
        Case vbOK: AnswerText = "Tamam"
        Case Else: AnswerText = U("\u0130ptal")
    End Select
End Function

' like Application.InputBox: False on Cancel; number when isNumber
Public Function UiInput(ByVal prompt As String, Optional ByVal title As String = "", Optional ByVal def As Variant = "", Optional ByVal isNumber As Boolean = False) As Variant
    Do
        AskDialog prompt, IIf(title = "", "Makro", title), vbOKCancel, vbQuestion, True, CStr(def), Empty
        If uiBtn <> 1 Then UiInput = False: Exit Function
        If Not isNumber Then UiInput = uiText: Exit Function
        If IsNumeric(Replace(Replace(uiText, ",", ""), ".", "")) Then
            UiInput = Val(Replace(uiText, ",", "."))
            Exit Function
        End If
    Loop
End Function

' like InputBox: empty text on Cancel
Public Function UiInputS(ByVal prompt As String, Optional ByVal title As String = "", Optional ByVal def As String = "") As String
    AskDialog prompt, IIf(title = "", "Makro", title), vbOKCancel, vbQuestion, True, def, Empty
    If uiBtn = 1 Then UiInputS = uiText
End Function

' list of choices, position counted from 1, 0 on Cancel
Public Function UiChoice(ByVal prompt As String, items As Variant, Optional ByVal title As String = "", Optional ByVal def As Long = 1) As Long
    pickDef = def
    AskDialog prompt, IIf(title = "", "Makro", title), vbOKCancel, vbQuestion, False, "", items
    If uiBtn = 1 Then UiChoice = uiPick
End Function

' a file or folder asked from the outside app (app mode); called by name, so a workbook with an older PANEL can fall back.
' filt = patterns of the names (*.xlsm;*.xlsx), start = the file or folder to propose, want = the name pattern of a
' workbook of the project (8'7*.xlsm): the app answers by itself when it has exactly one; with
' a ? before the name it always asks, for a question where cancel has a meaning of its own. Returns "?" when no app runs
' the macro (the caller shows its own window), "" when cancelled or when the path is not there.
Public Function UiFile(ByVal prompt As String, Optional ByVal filt As String = "", Optional ByVal start As String = "", Optional ByVal want As String = "", Optional ByVal folder As Boolean = False) As String
    Dim a As String, ok As Boolean
    UiFile = "?"
    If Not appOn Then Exit Function
    UiFile = ""
    appAsks = appAsks + 1
    AppEvent "ask", appAsks, IIf(folder, "folder", "file"), 0, "Dosya", prompt, start, filt & ChrW$(31) & want
    If Not appLost Then ok = AppWait(a)
    If ok Then If folder Then ok = appFso.FolderExists(a) Else ok = appFso.FileExists(a)
    If ok Then UiFile = a
    AppEvent "answered", appAsks, IIf(ok, a, "CANCEL")
End Function

' a plain box of a macro that still uses MsgBox: True = taken by the app (log or question), False = no app runs the macro
Public Function UiAppMsg(ByVal prompt As String, ByVal style As Long, ByVal title As String) As Boolean
    If Not appOn Then Exit Function
    UiMsg prompt, style, title
    UiAppMsg = True
End Function

' tick boxes, one per item: returns a text of 1 / 0 per item ("101"), empty on Cancel. def = the ticks
' shown at the start in the same form (empty = none). Called by name (Application.Run), so a workbook
' with an older PANEL can fall back.
Public Function UiTicks(ByVal prompt As String, items As Variant, Optional ByVal title As String = "", Optional ByVal def As String = "") As String
    tickItems = items: tickDef = def: tickRes = ""
    AskDialog prompt, IIf(title = "", "Makro", title), vbOKCancel, vbQuestion, False, "", Empty
    tickItems = Empty
    If uiBtn = 1 Then UiTicks = tickRes
End Function

Public Sub AskDone(ByVal btn As Long, ByVal txt As String, ByVal pick As Long)
    uiBtn = btn: uiText = txt: uiPick = pick
End Sub

Private Sub AskDialog(ByVal prompt As String, ByVal title As String, ByVal kind As Long, ByVal style As Long, ByVal withInput As Boolean, ByVal def As String, items As Variant, Optional ByVal defBtn As Long = 1)
    Dim f As Object, fr As Object, lb As Object, ln As Variant, ver As String, ask As String, t As String
    Dim i As Long, last As Long, tone As Long, tp As Double, z As Double, hMax As Double, bodyH As Double, withList As Boolean
    Dim ck As Object, nT As Long, t0 As Long
    If appOn Then AppAsk prompt, title, kind, style, withInput, def, items, defBtn: Exit Sub
    EnsureForms
    Set f = VBA.UserForms.Add(F_ASK)
    withList = IsArray(items)
    z = AskZoom()
    f.Zoom = CLng(z * 100)
    f.Caption = title
    ' the version line goes to the header, a closing question to the box above the buttons
    ln = Split(Replace(prompt, vbCrLf, vbLf), vbLf)
    last = -1
    For i = 0 To UBound(ln)
        t = Trim$(ln(i))
        If IsVersionLine(t) Then ver = t: ln(i) = "": t = ""
        If t <> "" Then last = i
    Next i
    If last >= 0 And kind <> vbOKOnly And Not withInput And Not withList Then
        t = Trim$(ln(last))
        If Right$(t, 1) = "?" Then ask = t: ln(last) = ""
    End If
    tone = AskTone(style, ln)
    AskHead f, title, tone, ver, withInput Or withList
    f.Controls("txtMsg").Text = Replace(prompt, vbCrLf, vbLf)
    ' body: rows when they fit. A long text goes to a text box: many rows paint slowly and a frame does not
    ' scroll with the wheel.
    Set fr = f.Controls("fraBody")
    tp = ASK_HEAD + 12
    hMax = 420 / z
    If AskEstimate(ln) > hMax Then
        fr.Visible = False
        bodyH = hMax
        With f.Controls("txtLong")
            .Text = AskPlain(ln)
            .top = tp
            .Height = hMax
            .Visible = True
            .SelStart = 0
        End With
        tp = tp + hMax + 10
    Else
        bodyH = AskRows(fr, ln)
        fr.Visible = (bodyH > 0)
        If bodyH > 0 Then
            fr.top = tp
            fr.Height = bodyH + 2
            tp = tp + fr.Height + 10
        End If
    End If
    ' question
    If ask <> "" Then tp = AskCallout(f, ask, tone, tp)
    ' input
    With f.Controls("txtIn")
        .Visible = withInput
        .top = tp
        .Text = def
    End With
    If withInput Then tp = tp + 36
    Set lb = f.Controls("lstPick")
    lb.Visible = withList
    If withList Then
        lb.Clear
        For i = LBound(items) To UBound(items): lb.AddItem CStr(items(i)): Next i
        lb.ListIndex = IIf(pickDef >= 1 And pickDef <= lb.ListCount, pickDef - 1, 0)
        lb.top = tp
        tp = tp + 36
    End If
    ' tick boxes (UiTicks): added to this instance of the form, read back after it closes
    If IsArray(tickItems) Then
        t0 = LBound(tickItems)
        nT = UBound(tickItems) - t0 + 1
        For i = 0 To nT - 1
            Set ck = f.Controls.Add("Forms.CheckBox.1", "tk" & i, True)
            ck.Caption = CStr(tickItems(t0 + i))
            ck.Value = (Mid$(tickDef, i + 1, 1) = "1")
            ck.Left = 16: ck.top = tp: ck.Width = ASK_W - 32: ck.Height = 20
            On Error Resume Next
            ck.Font.Name = "Segoe UI": ck.Font.Size = FONT_BASE: ck.BackStyle = 0
            On Error GoTo 0
            tp = tp + 21
        Next i
        tp = tp + 6
    End If
    ' buttons
    f.Controls("lblRule").top = tp + 2
    tp = tp + 12
    Select Case kind
        Case vbYesNo
            AskBtn f, CHK & U("  Evet"), CRS & U("  Hay\u0131r"), "", tp
        Case vbYesNoCancel
            AskBtn f, CHK & U("  Evet"), CRS & U("  Hay\u0131r"), U("\u0130ptal"), tp
        Case vbOKCancel
            AskBtn f, CHK & U("  Tamam"), U("\u0130ptal"), "", tp
        Case Else
            AskBtn f, CHK & U("  Tamam"), "", "", tp
    End Select
    AskKeys f, kind, defBtn, tone
    If withInput Then f.tag = "txtIn"
    If withList Then f.tag = "lstPick"
    f.Controls("cmdCopy").Visible = (bodyH > 0 And Not withInput And Not withList)
    f.Controls("cmdCopy").top = tp
    On Error Resume Next
    If withInput Then f.Controls("txtIn").TabIndex = 0
    If withList Then f.Controls("lstPick").TabIndex = 0
    On Error GoTo 0
    f.Width = ASK_W * z + 6
    f.Height = (tp + 46) * z + 34
    uiBtn = 0: uiText = "": uiPick = 0
    f.Show vbModal
    If nT > 0 And uiBtn = 1 Then
        For i = 0 To nT - 1
            tickRes = tickRes & IIf(f.Controls("tk" & i).Value = True, "1", "0")
        Next i
    End If
    Unload f
    logBounce = True
End Sub

' 0 question, 1 information, 2 finished, 3 warning, 4 error
Private Function AskTone(ByVal style As Long, ln As Variant) As Long
    Dim i As Long, t As String
    Select Case style
        Case vbCritical: AskTone = 4
        Case vbExclamation: AskTone = 3
        Case vbQuestion: AskTone = 0
        Case Else
            AskTone = 1
            For i = 0 To UBound(ln)
                t = Trim$(ln(i))
                If t <> "" Then
                    If LineClass(t, False) = L_OK Then AskTone = 2
                    Exit For
                End If
            Next i
    End Select
End Function

Private Sub AskHead(f As Object, ByVal title As String, ByVal tone As Long, ByVal ver As String, ByVal isInput As Boolean)
    Dim col As Long, g As String, s As String
    Select Case tone
        Case 4: col = C_RED: g = CRS: s = U("\u0130\u015Flem durdu")
        Case 3: col = C_AMBER: g = U("\u26A0"): s = U("Uyar\u0131")
        Case 2: col = C_GREEN: g = CHK: s = U("Tamamland\u0131")
        Case 1: col = C_DARK: g = U("\u2139"): s = "Bilgi"
        Case Else: col = C_DARK: g = "?": s = IIf(isInput, U("Giri\u015F gerekiyor"), U("Onay\u0131n\u0131z gerekiyor"))
    End Select
    f.Controls("lblBand").BackColor = col
    With f.Controls("lblIcon")
        .Caption = g
        .ForeColor = col
    End With
    f.Controls("lblHead").Caption = title
    f.Controls("lblSub").Caption = s
    f.Controls("lblVer").Caption = ver
End Sub

' height the rows would need
Private Function AskEstimate(ln As Variant) As Double
    Dim i As Long, t As String, h As Double
    For i = 0 To UBound(ln)
        t = Trim$(ln(i))
        If t = "" Then h = h + 6 Else h = h + 8 + 18 * (1 + Len(t) \ 95)
    Next i
    AskEstimate = h
End Function

' the same lines with their marks, for the text box
Private Function AskPlain(ln As Variant) As String
    Dim i As Long, t As String, g As String, s As String, cls As Long, sec As Boolean
    For i = 0 To UBound(ln)
        t = Trim$(ln(i))
        If t = "" Then
            sec = False
            s = s & vbCrLf
        Else
            cls = LineClass(t, sec)
            If cls = L_HEAD And InStr(UCase$(t), "WARNING") > 0 Then sec = True
            Select Case cls
                Case L_OK: g = CHK & "  "
                Case L_WARN: g = U("\u26A0") & "  "
                Case L_BAD: g = CRS & "  "
                Case L_PICK: g = U("\u25B6") & "  "
                Case L_HEAD: g = ""
                Case Else: g = U("\u2022") & "  "
            End Select
            s = s & g & t & vbCrLf
        End If
    Next i
    AskPlain = s
End Function

' draws the lines as rows inside the frame, returns their height
Private Function AskRows(fr As Object, ln As Variant) As Double
    Dim i As Long, n As Long, cls As Long, t As String, y As Double, sec As Boolean, gap As Boolean
    gap = True
    For i = 0 To UBound(ln)
        t = Trim$(ln(i))
        If t = "" Then
            If Not gap Then y = y + 6: gap = True
            sec = False
        Else
            cls = LineClass(t, sec)
            If cls = L_HEAD And InStr(UCase$(t), "WARNING") > 0 Then sec = True
            y = y + AskRow(fr, n, cls, t, y)
            n = n + 1
            gap = False
        End If
    Next i
    AskRows = y
End Function

Private Function AskRow(fr As Object, ByVal n As Long, ByVal cls As Long, ByVal t As String, ByVal y As Double) As Double
    Dim bg As Object, ic As Object, a As Object, b As Object, sk As String, sv As String
    Dim w As Double, h As Double, x As Double, g As String, fore As Long, fill As Long
    w = ASK_W - 48
    fore = C_TEXT
    fill = IIf(n Mod 2 = 1, C_STRIPE, C_WHITE)
    Select Case cls
        Case L_OK: g = CHK: fore = C_GREEN
        Case L_WARN: g = U("\u26A0"): fore = C_AMBER: fill = C_AMBERBG
        Case L_BAD: g = CRS: fore = C_RED: fill = C_REDBG
        Case L_PICK: g = U("\u25B6"): fore = C_ACC: fill = C_BLUEBG
        Case L_HEAD: g = "": fore = C_DARK: fill = C_WHITE
        Case Else: g = U("\u2022"): fore = C_MUTED
    End Select
    If cls = L_WARN And Left$(t, 2) = "- " Then t = mid$(t, 3)
    Set bg = RowLabel(fr, "b" & n, 0, y, ASK_W - 30, 10, "")
    bg.BackStyle = 1: bg.BackColor = fill
    If g <> "" Then
        Set ic = RowLabel(fr, "i" & n, 8, y + 3, 20, 20, g)
        ic.Font.Name = "Segoe UI Symbol"
        ic.ForeColor = fore
        ic.TextAlign = 2
    End If
    x = IIf(cls = L_HEAD, 10, 32)
    If SplitKey(t, cls, sk, sv) Then
        Set a = RowLabel(fr, "k" & n, x, y + 4, ASK_KEY, 18, sk)
        a.Font.Bold = True
        a.ForeColor = IIf(cls = L_PLAIN Or cls = L_OK, C_DARK, fore)
        h = FitLabel(a, ASK_KEY)
        Set b = RowLabel(fr, "v" & n, x + ASK_KEY + 6, y + 4, w - x - ASK_KEY - 14, 18, sv)
        If FitLabel(b, w - x - ASK_KEY - 14) > h Then h = b.Height
    Else
        Set b = RowLabel(fr, "v" & n, x, y + 4, w - x - 8, 18, t)
        If cls = L_HEAD Then
            b.Font.Bold = True
            b.ForeColor = IIf(InStr(UCase$(t), "WARNING") > 0, C_AMBER, C_DARK)
        End If
        h = FitLabel(b, w - x - 8)
    End If
    bg.Height = h + 8
    AskRow = h + 8
End Function

Private Function RowLabel(fr As Object, ByVal nm As String, ByVal l As Double, ByVal tp As Double, ByVal w As Double, ByVal h As Double, ByVal txt As String) As Object
    Dim x As Object
    Set x = fr.Controls.Add("Forms.Label.1", nm, True)
    x.BackStyle = 0
    x.Font.Name = "Segoe UI"
    x.Font.Size = 11
    x.ForeColor = C_TEXT
    x.WordWrap = True
    x.Left = l: x.top = tp: x.Width = w: x.Height = h
    x.Caption = txt
    Set RowLabel = x
End Function

' height of a wrapped label at this width
Private Function FitLabel(x As Object, ByVal w As Double) As Double
    x.AutoSize = True
    x.AutoSize = False
    x.Width = w
    If x.Height < 18 Then x.Height = 18
    FitLabel = x.Height
End Function

Private Function AskCallout(f As Object, ByVal q As String, ByVal tone As Long, ByVal tp As Double) As Double
    Dim bk As Object, ic As Object, tx As Object, h As Double, fill As Long, col As Long
    fill = IIf(tone = 3, C_AMBERBG, IIf(tone = 4, C_REDBG, C_BLUEBG))
    col = IIf(tone = 3, C_AMBER, IIf(tone = 4, C_RED, C_ACC))
    Set bk = f.Controls("lblAskBack")
    Set ic = f.Controls("lblAskIcon")
    Set tx = f.Controls("lblAskTxt")
    tx.Caption = q
    tx.ForeColor = col
    h = FitLabel(tx, ASK_W - 76)
    bk.top = tp: bk.Height = h + 14: bk.BackColor = fill: bk.BorderColor = col
    ic.top = tp + 5: ic.ForeColor = col
    tx.top = tp + 7
    bk.Visible = True: ic.Visible = True: tx.Visible = True
    AskCallout = tp + h + 24
End Function

Private Sub AskBtn(f As Object, ByVal a As String, ByVal b As String, ByVal c As String, ByVal tp As Double)
    Dim x As Double
    x = ASK_W - 14
    If c <> "" Then x = x - ASK_BTN: f.Controls("cmd3").Left = x: x = x - 8
    If b <> "" Then x = x - ASK_BTN: f.Controls("cmd2").Left = x: x = x - 8
    x = x - ASK_BTN: f.Controls("cmd1").Left = x
    f.Controls("cmd1").Caption = a
    f.Controls("cmd2").Caption = b: f.Controls("cmd2").Visible = (b <> "")
    f.Controls("cmd3").Caption = c: f.Controls("cmd3").Visible = (c <> "")
    f.Controls("cmd1").top = tp: f.Controls("cmd2").top = tp: f.Controls("cmd3").top = tp
End Sub

' Enter = the default button of the MsgBox call, Esc = the way out. The default button is the filled one.
Private Sub AskKeys(f As Object, ByVal kind As Long, ByVal defBtn As Long, ByVal tone As Long)
    Dim n As Long, i As Long, c As Object
    n = IIf(kind = vbYesNoCancel, 3, IIf(kind = vbOKOnly, 1, 2))
    If defBtn > n Or defBtn < 1 Then defBtn = 1
    For i = 1 To 3
        Set c = f.Controls("cmd" & i)
        c.Default = (i = defBtn)
        c.Cancel = (i = n)
        c.BackColor = IIf(i = defBtn, IIf(tone = 4, C_RED, C_ACC), C_WHITE)
        c.ForeColor = IIf(i = defBtn, C_WHITE, C_TEXT)
    Next i
    f.tag = "cmd" & defBtn
    On Error Resume Next
    f.Controls("cmd" & defBtn).TabIndex = 0
End Sub

' A text box draws its scroll bar only after it had the focus once, so it gets it here and the focus then
' goes to the default button (or the input).
Public Sub EvAskShown(f As Object)
    On Error Resume Next
    If f.Controls("txtLong").Visible Then
        f.Controls("txtLong").SetFocus
        f.Controls("txtLong").SelStart = 0
    End If
    If f.tag <> "" Then f.Controls(f.tag).SetFocus
End Sub

Public Sub EvAskCopy(f As Object)
    With f.Controls("txtMsg")
        .SetFocus
        .SelStart = 0
        .SelLength = Len(.Text)
        .Copy
    End With
    f.Controls("cmdCopy").Caption = U("Kopyaland\u0131")
    f.Controls("cmdCopy").SetFocus
End Sub

' "macro-id 2026-11-06a"
Private Function IsVersionLine(ByVal t As String) As Boolean
    Dim p As Long
    p = InStr(t, " ")
    If p < 3 Then Exit Function
    If InStr(p + 1, t, " ") > 0 Then Exit Function
    IsVersionLine = (Left$(t, p - 1) Like "*-*") And (mid$(t, p + 1) Like "20##-##-##*")
End Function

' a tick only where the line itself reports a passed check; a plain fact gets a bullet
Private Function LineClass(ByVal t As String, ByVal inWarn As Boolean) As Long
    Dim s As String
    s = " " & UCase$(t) & " "
    If Left$(t, 6) = "YES = " Or Left$(t, 5) = "NO = " Then LineClass = L_PICK: Exit Function
    If Right$(t, 1) = ":" And Len(t) <= 60 Then LineClass = L_HEAD: Exit Function
    If InStr(s, " FAIL") > 0 Or InStr(s, " STOPPED") > 0 Or InStr(s, " ERROR") > 0 Then LineClass = L_BAD: Exit Function
    If InStr(s, "WARNING") > 0 Or (inWarn And Left$(t, 2) = "- ") Then LineClass = L_WARN: Exit Function
    If InStr(s, " NOT ") > 0 Or InStr(s, " NO ") > 0 Then Exit Function
    If InStr(s, " OK ") > 0 Or InStr(s, " OK,") > 0 Or InStr(s, " OK.") > 0 Or InStr(s, " OK:") > 0 Or InStr(s, " OK)") > 0 Then LineClass = L_OK: Exit Function
    If InStr(s, " DONE") > 0 Or InStr(s, " WRITTEN") > 0 Or InStr(s, " SAVED") > 0 Then LineClass = L_OK: Exit Function
    If InStr(s, " MATCH") > 0 Or InStr(s, " IN ORDER") > 0 Or InStr(s, " UP TO DATE") > 0 Then LineClass = L_OK
End Function

Private Function SplitKey(ByVal t As String, ByVal cls As Long, sk As String, sv As String) As Boolean
    Dim p As Long
    If cls = L_HEAD Or cls = L_WARN Then Exit Function
    If cls = L_PICK Then
        p = InStr(t, " = ")
        sk = IIf(Left$(t, 3) = "YES", "Evet", U("Hay\u0131r"))
        sv = mid$(t, p + 3)
        SplitKey = True
        Exit Function
    End If
    p = InStr(t, ": ")
    If p < 3 Or p > ASK_KEYLEN Then Exit Function
    If Left$(t, 1) = "(" Or InStr(Left$(t, p), "\") > 0 Then Exit Function
    sk = Left$(t, p - 1)
    sv = mid$(t, p + 2)
    SplitKey = True
End Function

' dialogs follow the zoom of the window
Private Function AskZoom() As Double
    AskZoom = 1
    If PanelOpen() And zoomNow > 1 Then AskZoom = zoomNow
End Function

' ============================================================================
'  App mode (2026-12-19a): an outside app (tools/project_input) runs a tool row without the macro window.
'     PANEL_APP_RUN(macro, runDir) through Application.Run; returns OK / STOPPED / ERROR: text. Never raises.
'     macro = the Macro part of a '@TOOL row this workbook shows; anything else, and the updater (it rewrites
'     this module), is refused. The workbook is never saved here, and the values remembered for the window
'     (Remember) are neither read nor changed. The window may be open: its button is Durdur during the run.
'  Files in runDir (an existing folder, a new one per run): ASCII, CRLF lines, every other character as \uXXXX
'  (UTF-16 units: a character above FFFF is two of them), and \\ \n \r \t. Only complete lines count.
'     fields.txt    (app)   one line per field, key=value: types c, s, w the 0-based position in the list,
'                           or = and the exact text of the entry (span==A\u00E7\u0131kl\u0131k 1: 33 m), looked up in the list
'                           as the workbook builds it now, comma and point taken as the same; n, t the text. A key not given = the default of the row, with a warning in the log;
'                           a position outside the list or a wrong number = ERROR, the macro does not start.
'                           A hidden field (condition) hands its value over too, as from the window.
'     events.txt    (macro) seq TAB type TAB parts, opened and closed for every line; a gap in seq = a line lost
'        start      title
'        log        mark, text          an empty mark = a further line of the entry above it
'        progress   percent 0-100, text
'        ask        id, kind (msg / input / choice / ticks), style (the VBA buttons number: buttons + icon +
'                   default button), title, prompt, default, items joined by the character \u001f
'                   default: msg the result number of the default button; input the text; choice the position
'                   from 1; ticks 1 / 0 per item
'                   kind file / folder (UiFile): default = the path to propose, items = name patterns \u001f the name
'                   pattern of a project workbook or empty; the answer is the full path
'        answered   id, answer as taken (msg the result number, the others CANCEL when cancelled)
'        end        OK / STOPPED / ERROR, text    always the last line
'     answer_<id>.txt (app, renamed into place) first line: msg the result number (vbYes 6, vbNo 7, vbOK 1,
'                   vbCancel 2); input the text; choice the position from 1 (0 = cancel); ticks 1 / 0 per item;
'                   CANCEL = cancelled (the typed text CANCEL: \u0043ANCEL). A value that does not fit the
'                   question counts as cancelled; a number question gets asked again (new id) as in the window.
'     stop          (app) as Durdur; a waiting question is cancelled
'     abort         (app) the waiting question and all later ones are cancelled; so does a removed runDir
'     cancelled = No / Cancel, never Yes; a message with only OK returns OK.
'  As with the window, a plain OK message (no icon, information, question) goes to the log and is not asked.
'  Refused without a line in events.txt (only the returned text): a macro already runs, no runDir, runDir used before.
'  ERROR also when the macro ended by itself but logged a failed line (the window says: Bitti, hata var).
'  An error in a macro without a handler of its own does not come back through Application.Run, here or in EvRun:
'  Excel shows its run-time error box and the call waits. End clears all VBA state (app mode too) and there is no
'  end line: the app takes a call that came back without an end line as an error.
' ============================================================================
Public Function PANEL_APP_RUN(ByVal macro As String, ByVal runDir As String) As String
    PANEL_APP_RUN = AppRunRow(macro, runDir, "")
End Function

' spec = a row as Tools() returns it; empty = the row of the macro
Private Function AppRunRow(ByVal macro As String, ByVal runDir As String, ByVal spec As String) As String
    Dim p As Variant, sh As String, t As Single, code As String, txt As String, fso As Object
    If running Then AppRunRow = "ERROR: a macro is already running in this workbook": Exit Function
    On Error GoTo Refuse
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Right$(runDir, 1) = "\" Then runDir = Left$(runDir, Len(runDir) - 1)
    If Not fso.FolderExists(runDir) Then AppRunRow = "ERROR: no run folder " & runDir: Exit Function
    If fso.FileExists(runDir & "\events.txt") Then
        If fso.GetFile(runDir & "\events.txt").Size > 0 Then AppRunRow = "ERROR: the run folder was used before: " & runDir: Exit Function
    End If
    On Error GoTo Fail
    Set appFso = fso
    appDir = runDir: appSeq = 0: appAsks = 0: appPollT = -1: appLast = "": appBad = "": appFields = "": appLost = False
    appOn = True
    running = True: stepTxt = "": runBad = False: stopReq = False: stopRaised = False
    code = "ERROR"
    If PanelOpen() Then SetBusy True
    If spec = "" Then spec = AppRow(macro)
    If spec = "" Then
        AppEvent "start", macro
        txt = "no tool row for this macro in this workbook: " & macro
        GoTo Done
    End If
    p = Split(spec, "|")
    AppEvent "start", U(CStr(p(1)))
    If StrComp(CStr(p(2)), "CheckBridgeMacroUpdates", vbTextCompare) = 0 Then
        txt = "the macro update runs only from the macro window in Excel"
        GoTo Done
    End If
    txt = AppReadFields(CStr(p(5)))
    If txt <> "" Then GoTo Done
    ThisWorkbook.Activate                       ' from the window this workbook is the active one
    If p(3) <> "" Then
        sh = PickSheet(CStr(p(3)))
        If sh = "" Then
            If Not appNoSheet Then code = "STOPPED"
            txt = IIf(appNoSheet, U("Sayfa bulunamad\u0131: ") & p(3), U("Sayfa se\u00E7ilmedi"))
            GoTo Done
        End If
        ThisWorkbook.Worksheets(sh).Activate
    End If
    appPollT = -1
    AppPoll
    If stopReq Then code = "STOPPED": txt = U("Durduruldu: makro ba\u015Flamad\u0131"): GoTo Done
    LogLine ChrW(9658), U(CStr(p(1))) & appFields & VerText(spec), -1
    SetBar 0, U("\u00C7al\u0131\u015F\u0131yor...")
    t = Timer
    Application.run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & p(2)
    FlushStep IIf(runBad, ChrW(215), "")
    code = IIf(stopReq, "STOPPED", IIf(runBad, "ERROR", "OK"))
    txt = IIf(stopReq, "Durduruldu: ", IIf(runBad, "Bitti, hata var: ", "Bitti: ")) & Format(Timer - t, "0") & " s"
    SetBar 100, txt
    LogLine IIf(code = "OK", ChrW(9632), ChrW(215)), txt, -1
    If code = "ERROR" Then txt = txt & " - " & appBad
Done:
    On Error Resume Next
    AppEvent "end", code, txt
    AppRunRow = IIf(code = "ERROR", "ERROR: " & txt, code)
    running = False
    stepTxt = ""
    Set vals = Nothing
    appOn = False
    Set appFso = Nothing
    If PanelOpen() Then SetBusy False
    Exit Function
Fail:
    txt = Err.Description
    If txt = "" Then txt = "error " & Err.Number
    code = IIf(stopReq, "STOPPED", "ERROR")
    FlushStep ChrW(215)
    LogLine ChrW(215), "DURDU: " & txt, -1
    Resume Done
Refuse:
    AppRunRow = "ERROR: " & Err.Description
End Function

Private Function AppRow(ByVal macro As String) As String
    Dim v As Variant, i As Long
    v = Present(Tools())
    For i = LBound(v) To UBound(v)
        If StrComp(CStr(Split(v(i), "|")(2)), macro, vbTextCompare) = 0 Then AppRow = v(i): Exit Function
    Next i
End Function

' fields.txt -> vals, by the rules of ReadFields; returns the error text, "" = good. The field arrays of an
' open window (its own tool) are put back at the end.
Private Function AppReadFields(ByVal spec As String) As String
    Dim sK() As String, sT() As String, sC() As String, sN As Long
    sN = fCnt
    If sN > 0 Then sK = fKey: sT = fTyp: sC = fCond
    On Error GoTo Fail
    Set vals = CreateObject("Scripting.Dictionary")
    AppReadFields = AppFieldVals(spec)
Done:
    If sN > 0 Then fKey = sK: fTyp = sT: fCond = sC
    fCnt = sN
    Set appPick = Nothing
    Exit Function
Fail:
    AppReadFields = "fields.txt: " & Err.Description
    Resume Done
End Function

Private Function AppFieldVals(ByVal spec As String) As String
    Dim got As Object, a As Variant, q As Variant, lst As Variant, ln As Variant, i As Long, n As Long, s As String, t As String
    Dim lab() As String, txt() As String, x As Variant, shown As Boolean
    Set got = CreateObject("Scripting.Dictionary")
    Set appPick = CreateObject("Scripting.Dictionary")
    fCnt = 0
    If appFso.FileExists(appDir & "\fields.txt") Then
        If Not AppReadText(appDir & "\fields.txt", s) Then AppFieldVals = "fields.txt could not be read": Exit Function
        For Each ln In Split(Replace(s, vbCr, ""), vbLf)
            i = InStr(ln, "=")
            If i > 1 Then got(Trim$(Left$(ln, i - 1))) = AppUnesc(mid$(ln, i + 1))
        Next ln
    ElseIf spec <> "" Then
        AppFieldVals = "no fields.txt in the run folder": Exit Function
    End If
    If spec <> "" Then
        a = Split(spec, ";")
        ReDim fKey(0 To UBound(a)): ReDim fTyp(0 To UBound(a)): ReDim fCond(0 To UBound(a))
        ReDim lab(0 To UBound(a)): ReDim txt(0 To UBound(a))
        fCnt = UBound(a) + 1
        For i = 0 To UBound(a)
            q = Split(a(i), "~")
            fKey(i) = q(0): fTyp(i) = q(2): lab(i) = U(CStr(q(1)))
            If UBound(q) >= 4 Then fCond(i) = Trim$(CStr(q(4)))
            If got.Exists(fKey(i)) Then
                t = got(fKey(i)): got.Remove fKey(i)
            Else
                t = IIf(fTyp(i) = "n" Or fTyp(i) = "t", CStr(q(3)), "0")
                LogLine ChrW(9650), "field " & fKey(i) & " (" & lab(i) & ") not given: default " & t, -1
            End If
            If fTyp(i) = "n" Or fTyp(i) = "t" Then
                txt(i) = t
            Else
                If fTyp(i) = "s" Then
                    lst = Split(SpanItems(), vbLf)
                ElseIf fTyp(i) = "w" Then
                    lst = Split(WorkbookItems(CStr(q(3))), "/")
                Else
                    lst = Split(q(3), "/")
                End If
                If fTyp(i) = "c" Then
                    For n = 0 To UBound(lst): lst(n) = U(CStr(lst(n))): Next n
                End If
                If Left$(t, 1) = "=" Then
                    For n = 0 To UBound(lst)
                        If Replace(lst(n), ",", ".") = Replace(mid$(t, 2), ",", ".") Then Exit For
                    Next n
                    If n > UBound(lst) Then AppFieldVals = "entry not in the list: " & mid$(t, 2): Exit Function
                    t = CStr(n)
                End If
                t = Trim$(t)
                n = -1                                   ' an empty list: no entry, as in the window
                If UBound(lst) >= 0 Then
                    If Len(t) = 0 Or Len(t) > 4 Or t Like "*[!0-9]*" Then n = -2 Else n = CLng(t)
                    If n < 0 Or n > UBound(lst) Then AppFieldVals = "field " & fKey(i) & " (" & lab(i) & "): no entry " & t & " in its list (0 to " & UBound(lst) & ")": Exit Function
                    txt(i) = CStr(lst(n))
                End If
                appPick(fKey(i)) = n + 1
            End If
        Next i
    End If
    For Each x In got.Keys
        LogLine ChrW(9650), "field " & x & " is not a field of this tool: left out", -1
    Next x
    For i = 0 To fCnt - 1
        shown = FieldShown(i, 0)
        Select Case fTyp(i)
            Case "n"
                If NumOk(txt(i)) Then
                    vals(fKey(i)) = Val(NumText(txt(i)))
                ElseIf shown Then
                    AppFieldVals = U("Say\u0131 girin: ") & lab(i): Exit Function
                End If
            Case "t", "w": vals(fKey(i)) = txt(i)
            Case "s": vals(fKey(i)) = SpanNo(txt(i))
            Case Else: vals(fKey(i)) = CLng(appPick(fKey(i)))
        End Select
        If shown Then appFields = appFields & IIf(appFields = "", "", ", ") & lab(i) & " " & txt(i)
    Next i
    If appFields <> "" Then appFields = "  (" & appFields & ")"
End Function

' one line of events.txt; the app may hold the file for a moment, so a failed open is tried again for 2 s
Private Sub AppEvent(ByVal typ As String, ParamArray parts() As Variant)
    Dim s As String, x As Variant, ts As Object, i As Long
    On Error Resume Next
    appSeq = appSeq + 1
    s = appSeq & vbTab & typ
    For Each x In parts: s = s & vbTab & AppEsc(CStr(x)): Next x
    For i = 1 To IIf(appLost, 1, 40)
        Set ts = appFso.OpenTextFile(appDir & "\events.txt", 8, True, 0)
        If Not ts Is Nothing Then Exit For
        ApiSleep 50
    Next i
    appLost = (ts Is Nothing)
    If appLost Then Exit Sub
    Err.Clear
    ts.Write s & vbCrLf
    ts.Close
    appLost = (Err.Number <> 0)
End Sub

Private Function AppEsc(ByVal s As String) As String
    Dim i As Long, c As Long, r As String
    For i = 1 To Len(s)
        c = AscW(mid$(s, i, 1)) And &HFFFF&
        Select Case c
            Case 92: r = r & "\\"
            Case 10: r = r & "\n"
            Case 13: r = r & "\r"
            Case 9: r = r & "\t"
            Case 32 To 126: r = r & ChrW$(c)
            Case Else: r = r & "\u" & Right$("000" & Hex$(c), 4)
        End Select
    Next i
    AppEsc = r
End Function

Private Function AppUnesc(ByVal s As String) As String
    Dim p As Long, k As Long, x As String
    p = InStr(s, "\")
    Do While p > 0 And p < Len(s)
        k = 2
        Select Case mid$(s, p + 1, 1)
            Case "n": x = vbLf
            Case "r": x = vbCr
            Case "t": x = vbTab
            Case "\": x = "\"
            Case Else
                x = mid$(s, p, 2)
                If mid$(s, p + 1, 5) Like "u[0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f]" Then x = ChrW$(CLng("&H" & mid$(s, p + 2, 4))): k = 6
        End Select
        s = Left$(s, p - 1) & x & mid$(s, p + k)
        p = InStr(p + Len(x), s, "\")
    Loop
    AppUnesc = s
End Function

Private Function AppReadText(ByVal f As String, txt As String) As Boolean
    Dim ts As Object
    On Error Resume Next
    Set ts = appFso.OpenTextFile(f, 1, False, 0)
    If ts Is Nothing Then Exit Function
    Err.Clear
    txt = ""
    If Not ts.AtEndOfStream Then txt = ts.ReadAll
    ts.Close
    AppReadText = (Err.Number = 0)
End Function

' the file stop in the run folder = Durdur; looked for at most every 0.1 s
Private Sub AppPoll()
    If stopReq Then Exit Sub
    If appPollT >= 0 And Abs(Timer - appPollT) < 0.1 Then Exit Sub
    appPollT = Timer
    If appFso.FileExists(appDir & "\stop") Then RequestStop
End Sub

' a question of AskDialog through the files: sets uiBtn (the button by its place, 1 = first), uiText, uiPick, tickRes
Private Sub AppAsk(ByVal prompt As String, ByVal title As String, ByVal kind As Long, ByVal style As Long, ByVal withInput As Boolean, ByVal def As String, items As Variant, ByVal defBtn As Long)
    Dim k As String, lst As Variant, n As Long, i As Long, s As String, a As String, ok As Boolean, b As Long
    appAsks = appAsks + 1
    If withInput Then
        k = "input"
    ElseIf IsArray(items) Then
        k = "choice": lst = items
        def = CStr(IIf(pickDef >= 1 And pickDef <= UBound(items) - LBound(items) + 1, pickDef, 1))
    ElseIf IsArray(tickItems) Then
        k = "ticks": lst = tickItems: def = tickDef
    Else
        k = "msg": def = CStr(AppBtn(kind, defBtn))
    End If
    If IsArray(lst) Then
        For i = LBound(lst) To UBound(lst)
            s = s & IIf(n = 0, "", ChrW$(31)) & CStr(lst(i))
            n = n + 1
        Next i
    End If
    uiBtn = 0: uiText = "": uiPick = 0
    AppEvent "ask", appAsks, k, kind Or style Or ((defBtn - 1) * 256), title, prompt, def, s
    If Not appLost Then ok = AppWait(a)
    Select Case k
        Case "msg"
            uiBtn = IIf(kind = vbYesNoCancel, 3, IIf(kind = vbYesNo Or kind = vbOKCancel, 2, 1))   ' No / Cancel
            For b = 1 To uiBtn
                If ok And Trim$(a) = CStr(AppBtn(kind, b)) Then uiBtn = b: Exit For
            Next b
            a = CStr(AppBtn(kind, uiBtn)): ok = True
        Case "input"
            If ok Then uiBtn = 1: uiText = a
        Case "choice"
            a = Trim$(a)
            ok = ok And Len(a) > 0 And Len(a) < 6 And Not a Like "*[!0-9]*"
            If ok Then ok = (CLng(a) >= 1 And CLng(a) <= n)
            If ok Then uiBtn = 1: uiPick = CLng(a)
        Case "ticks"
            a = Trim$(a)
            ok = ok And Len(a) = n And Not a Like "*[!01]*"
            If ok Then uiBtn = 1: tickRes = a
    End Select
    AppEvent "answered", appAsks, IIf(ok, a, "CANCEL")
End Sub

' result number of a button by its place, as MsgBox gives it
Private Function AppBtn(ByVal kind As Long, ByVal b As Long) As Long
    Select Case kind
        Case vbYesNo: AppBtn = IIf(b = 2, vbNo, vbYes)
        Case vbYesNoCancel: AppBtn = IIf(b = 3, vbCancel, IIf(b = 2, vbNo, vbYes))
        Case vbOKCancel: AppBtn = IIf(b = 2, vbCancel, vbOK)
        Case Else: AppBtn = vbOK
    End Select
End Function

' waits for the answer file of the last question; False = cancelled (CANCEL, stop, abort, run folder gone)
Private Function AppWait(a As String) As Boolean
    Dim f As String, s As String
    f = appDir & "\answer_" & appAsks & ".txt"
    Do
        appPollT = -1
        AppPoll
        If stopReq Then Exit Function
        If appFso.FileExists(appDir & "\abort") Or Not appFso.FolderExists(appDir) Then Exit Function
        If appFso.FileExists(f) Then
            If AppReadText(f, s) Then
                s = Replace(s, vbCr, vbLf)
                If InStr(s, vbLf) > 0 Then s = Left$(s, InStr(s, vbLf) - 1)
                If Trim$(s) = "CANCEL" Then Exit Function
                a = AppUnesc(s)
                AppWait = True
                Exit Function
            End If
        End If
        DoEvents
        ApiSleep 100
    Loop
End Function

' test of the app mode without a real tool: PANEL_APPFAKE as a made-up row with fields of every type, see
' PANEL_APP_RUN for the files. The list field what picks the case: 0 every question, 1 steps until stopped,
' 2 UiStopped until stopped, 3 an error nobody handles, 4 a failed line, 5 one yes / no question, 6 time of 500 steps
Public Function PANEL_APPTEST(ByVal runDir As String) As String
    PANEL_APPTEST = AppRunRow("", runDir, "Test|App mode test \u00E7\u011F|PANEL.PANEL_APPFAKE|||" & _
        "what~What~c~ask/steps/poll/error/bad line/one question/speed;num~N\u00FCmber~n~1.5;hid~Hidden~n~2~what=2;" & _
        "bad~Hidden bad~n~x~what=2;span~Span~s~;wl~List~w~PANEL.PANEL_APPLIST;tx~Text~t~") & _
        " | app mode " & appOn & ", running " & running & ", stopped " & UiStopped()
End Function

Public Function PANEL_APPLIST() As String
    PANEL_APPLIST = "one/two/" & ChrW(350) & "/h " & CStr(2.5) & " m"     ' the locale's decimal sign, as the spans
End Function

Public Sub PANEL_APPFAKE()
    Dim i As Long, v As Variant, t As Double, msg As String
    If UiIdx("what", 0) = 2 Then On Error GoTo Fail     ' its own handler, as the macros that report steps have
    UiLog "fields: num=" & Str$(UiNum("num", -1)) & " hid=" & Str$(UiNum("hid", -1)) & " bad=" & UiHas("bad") & _
        " span=" & UiIdx("span", -1) & " wl=" & UiTxt("wl", "-") & " tx=[" & UiTxt("tx", "-") & "]" & vbLf & "  second line" & vbLf & "  ! a warning"
    Select Case UiIdx("what", 0)
        Case 1
            UiMsg "info only", vbInformation, "Test"
            UiLog "ok box " & UiMsg("a warning box", vbExclamation, "Test")
            UiLog "yesno " & UiMsg("line 1" & vbCrLf & "Tab" & vbTab & "back\slash " & ChrW(304) & ChrW(8364) & "?", vbYesNo + vbQuestion + vbDefaultButton2, "Title " & ChrW(287))
            UiLog "yesnocancel " & UiMsg("Three?", vbYesNoCancel, "Test")
            UiLog "okcancel " & UiMsg("Two?", vbOKCancel, "Test")
            v = UiInput("A number", "Test", 1.5, True)
            UiLog "number " & TypeName(v) & Str$(v)
            v = UiInput("A text", "Test", "def")
            UiLog "text " & TypeName(v) & " [" & v & "]"
            UiLog "text2 [" & UiInputS("Another", "Test") & "]"
            UiLog "choice " & UiChoice("Which?", Array("Bir", ChrW(304) & "ki"), "Test", 2)
            UiLog "ticks [" & UiTicks("Tick", Array("a", "b", "c"), "Test", "010") & "]"
        Case 2
            For i = 1 To 600: UiProgress i / 6, "step " & i & "/600  read": ApiSleep 50: Next i
            UiLog "the stop did not act"
        Case 3
            For i = 1 To 600
                If UiStopped() Then UiLog "stopped at a check": Exit Sub
                ApiSleep 50
            Next i
            UiLog "the stop did not act"
        Case 4
            UiProgress 30, "table 1/3"
            Err.Raise 5, , "test error"
        Case 5
            UiLog "FAIL: a check"
        Case 6
            UiLog "yesno " & UiMsg("Go on?", vbYesNo + vbQuestion, "Test")
        Case 7
            t = Timer
            For i = 1 To 500: UiProgress i / 5, "table " & i & "/500": Next i
            UiLog "500 steps " & Format$((Timer - t) * 1000#, "0") & " ms"
    End Select
    Exit Sub
Fail:
    msg = Err.Description
    UiProgress 100, "cleanup"
    UiMsg "STOPPED: " & msg, vbCritical, "Test"
End Sub

' ---- building the forms ----
Private Sub EnsureForms()
    If FormVersion(F_ASK) <> ASK_VERSION Then BuildAsk
    If FormVersion(F_PANEL) <> FORM_VERSION Then BuildPanel
End Sub

Private Function FormVersion(ByVal nm As String) As String
    Dim c As Object
    On Error Resume Next
    Set c = ThisWorkbook.VBProject.VBComponents(nm)
    If Not c Is Nothing Then FormVersion = mid$(c.CodeModule.lines(1, 1), 3)
End Function

Private Function Ctl(d As Object, ByVal typ As String, ByVal nm As String, ByVal l As Double, ByVal t As Double, ByVal w As Double, ByVal h As Double) As Object
    Set Ctl = d.Controls.Add("Forms." & typ & ".1", nm, True)
    Ctl.Left = l: Ctl.top = t: Ctl.Width = w: Ctl.Height = h
    On Error Resume Next
    Ctl.Font.Name = "Segoe UI"
    Ctl.Font.Size = FONT_BASE
End Function

' the form to build into. A form that is there is emptied (controls and code) and reused: removing a
' form and adding one of the same name in one Excel session fails with error 75 at the name (measured
' 2026-11-30), so the first window after an UPDATE that changes the form did not open.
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
    c.Properties("ShowModal") = False
    Set PrepForm = c
End Function

Private Sub BuildAsk()
    Dim c As Object, d As Object, x As Object, s As String
    Set c = PrepForm(F_ASK, ASK_W, 240)
    Set d = c.Designer
    Set x = Ctl(d, "Label", "lblBand", 0, 0, ASK_W, ASK_HEAD)
    x.BackColor = C_DARK: x.Caption = ""
    Set x = Ctl(d, "Label", "lblIcon", 14, 12, 38, 38)
    x.BackColor = C_WHITE: x.Font.Name = "Segoe UI Symbol": x.Font.Size = 20: x.Font.Bold = True: x.TextAlign = 2
    Set x = Ctl(d, "Label", "lblHead", 64, 8, ASK_W - 200, 26)
    x.BackStyle = 0: x.ForeColor = C_WHITE: x.Font.Bold = True: x.Font.Size = 15
    Set x = Ctl(d, "Label", "lblSub", 64, 35, ASK_W - 200, 20)
    x.BackStyle = 0: x.ForeColor = C_LINE: x.Font.Size = 10.5
    Set x = Ctl(d, "Label", "lblVer", ASK_W - 214, 35, 200, 20)
    x.BackStyle = 0: x.ForeColor = C_LINE: x.Font.Size = 10: x.TextAlign = 3
    Set x = Ctl(d, "Frame", "fraBody", 14, 74, ASK_W - 28, 80)
    x.Caption = "": x.BackColor = C_WHITE: x.BorderStyle = 1: x.BorderColor = C_LINE: x.SpecialEffect = 0
    Set x = Ctl(d, "TextBox", "txtLong", 14, 74, ASK_W - 28, 80)
    x.MultiLine = True: x.WordWrap = True: x.Locked = True: x.ScrollBars = 2: x.BorderStyle = 1: x.BorderColor = C_LINE: x.SpecialEffect = 0: x.BackColor = C_WHITE
    x.Font.Name = "Segoe UI Symbol": x.Font.Size = 11: x.Visible = False
    Set x = Ctl(d, "Label", "lblAskBack", 14, 160, ASK_W - 28, 34)
    x.Caption = "": x.BorderStyle = 1: x.Visible = False
    Set x = Ctl(d, "Label", "lblAskIcon", 22, 165, 24, 24)
    x.BackStyle = 0: x.Caption = "?": x.Font.Name = "Segoe UI Symbol": x.Font.Size = 14: x.Font.Bold = True: x.TextAlign = 2: x.Visible = False
    Set x = Ctl(d, "Label", "lblAskTxt", 50, 167, ASK_W - 76, 20)
    x.BackStyle = 0: x.WordWrap = True: x.Font.Size = 12: x.Font.Bold = True: x.Visible = False
    ' holds the plain text for Kopyala, outside the visible area
    Set x = Ctl(d, "TextBox", "txtMsg", -3000, 0, 100, 20)
    x.MultiLine = True
    Set x = Ctl(d, "TextBox", "txtIn", 14, 110, ASK_W - 28, 26)
    x.BackColor = C_WHITE: x.BorderStyle = 1: x.BorderColor = C_LINE: x.SpecialEffect = 0
    Set x = Ctl(d, "ComboBox", "lstPick", 14, 110, ASK_W - 28, 26)
    x.style = 2: x.ListRows = 12: x.BorderStyle = 1: x.BorderColor = C_LINE: x.SpecialEffect = 0
    Set x = Ctl(d, "Label", "lblRule", 0, 150, ASK_W, 1)
    x.BackColor = C_LINE: x.Caption = ""
    Set x = Ctl(d, "CommandButton", "cmdCopy", 14, 160, 92, 32)
    x.Caption = "Kopyala": x.Font.Size = 10.5
    Set x = Ctl(d, "CommandButton", "cmd1", 300, 160, ASK_BTN, 32): x.Font.Name = "Segoe UI Symbol": x.Font.Bold = True
    Set x = Ctl(d, "CommandButton", "cmd2", 410, 160, ASK_BTN, 32): x.Font.Name = "Segoe UI Symbol"
    Set x = Ctl(d, "CommandButton", "cmd3", 520, 160, ASK_BTN, 32): x.Font.Name = "Segoe UI Symbol"
    s = "' " & ASK_VERSION & vbCrLf & _
        "Private Sub cmd1_Click(): PANEL.AskDone 1, txtIn.Text, lstPick.ListIndex + 1: Me.Hide: End Sub" & vbCrLf & _
        "Private Sub cmd2_Click(): PANEL.AskDone 2, """", 0: Me.Hide: End Sub" & vbCrLf & _
        "Private Sub cmd3_Click(): PANEL.AskDone 3, """", 0: Me.Hide: End Sub" & vbCrLf & _
        "Private Sub cmdCopy_Click(): PANEL.EvAskCopy Me: End Sub" & vbCrLf & _
        "Private Sub UserForm_Activate(): PANEL.EvAskShown Me: End Sub" & vbCrLf & _
        "Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)" & vbCrLf & _
        "    If CloseMode = 0 Then Cancel = True: PANEL.AskDone 0, """", 0: Me.Hide" & vbCrLf & _
        "End Sub" & vbCrLf
    If c.CodeModule.CountOfLines > 0 Then c.CodeModule.DeleteLines 1, c.CodeModule.CountOfLines
    c.CodeModule.AddFromString s
End Sub

Private Sub BuildPanel()
    Dim c As Object, d As Object, x As Object, fr As Object, s As String, i As Long
    Set c = PrepForm(F_PANEL, BASE_W, BASE_H)
    Set d = c.Designer
    ' header: white band, hairline, title, subtitle, version pill
    Set x = Ctl(d, "Label", "lblHeadBack", 0, 0, BASE_W, HEAD_H)
    x.BackColor = C_BACK: x.Caption = ""
    Set x = Ctl(d, "Label", "lblHeadLine", 0, HEAD_H, BASE_W, 1)
    x.BackColor = C_LINE: x.Caption = ""
    Set x = Ctl(d, "Label", "lblTitle", 16, 6, 500, 24)
    x.BackStyle = 0: x.ForeColor = C_DARK: x.Font.Bold = True: x.Font.Size = 15
    Set x = Ctl(d, "Label", "lblSub", 16, 29, 600, 16)
    x.BackStyle = 0: x.ForeColor = C_MUTED: x.Font.Size = 9.5
    Set x = Ctl(d, "Label", "lblVerBack", BASE_W - 122, 15, 104, 20)
    x.BackColor = C_PILL: x.Caption = ""
    Set x = Ctl(d, "Label", "lblVer", BASE_W - 122, 18, 104, 15)
    x.BackStyle = 0: x.ForeColor = C_TEXT: x.Font.Size = 9: x.TextAlign = 2

    ' tool list: a frame that scrolls; per row a background label b<n> and a text label r<n> on it
    Set fr = Ctl(d, "Frame", "fraList", 0, HEAD_H + 1, LIST_W, BASE_H - HEAD_H - 1)
    fr.Caption = "": fr.BackColor = C_SIDEBG: fr.BorderStyle = 0: fr.SpecialEffect = 0
    fr.ScrollBars = 2: fr.KeepScrollBarsVisible = 0
    For i = 0 To ROWS_MAX - 1
        Set x = Ctl(fr, "Label", "b" & i, 0, i * ROW_H, LIST_W, ROW_H)
        x.BackColor = C_SIDEBG: x.Caption = ""
    Next i
    For i = 0 To ROWS_MAX - 1
        Set x = Ctl(fr, "Label", "r" & i, 18, i * ROW_H + 3, LIST_W - 18, 15)
        x.BackStyle = 0: x.ForeColor = C_TEXT: x.WordWrap = False: x.Caption = ""
    Next i
    Set x = Ctl(d, "Label", "lblSideLine", LIST_W, HEAD_H + 1, 1, BASE_H - HEAD_H - 1)
    x.BackColor = C_LINE: x.Caption = ""

    ' right side: title, modules line, description, Run button
    Set x = Ctl(d, "Label", "lblName", RX, HEAD_H + 12, 500, 26)
    x.BackStyle = 0: x.Font.Size = 16: x.Font.Bold = True: x.ForeColor = C_DARK: x.WordWrap = False
    Set x = Ctl(d, "Label", "lblMod", RX, HEAD_H + 40, 500, 15)
    x.BackStyle = 0: x.ForeColor = C_MUTED: x.WordWrap = False: x.Font.Size = 9.5
    Set x = Ctl(d, "Label", "lblDesc", RX, HEAD_H + 62, 620, 30)
    x.BackStyle = 0: x.WordWrap = True: x.ForeColor = C_TEXT
    Set x = Ctl(d, "CommandButton", "cmdRun", BASE_W - 130, HEAD_H + 14, 112, 28)
    x.Font.Name = "Segoe UI Symbol": x.Font.Bold = True: x.Font.Size = 10.5: x.BackColor = C_ACC: x.ForeColor = C_WHITE

    ' PARAMETRELER: a box with its caption on the top border; the fields are added at run time, on top
    Set x = Ctl(d, "Label", "lblParamBox", RX, 166, 620, 100)
    x.BackColor = C_BACK: x.BorderStyle = 1: x.BorderColor = C_LINE: x.Caption = "": x.Visible = False
    Set x = Ctl(d, "Label", "lblParamCap", RX + 10, 160, 90, 13)
    x.BackColor = C_BACK: x.ForeColor = C_TEXT: x.Font.Size = 8.5: x.WordWrap = False: x.Caption = "": x.Visible = False

    ' progress: bar, step text, percent
    Set x = Ctl(d, "Label", "lblBarBack", RX, 280, 620, 6)
    x.BackColor = C_BARBG: x.Caption = ""
    Set x = Ctl(d, "Label", "lblBar", RX, 280, 0.1, 6)
    x.BackColor = C_ACC: x.Caption = ""
    Set x = Ctl(d, "Label", "lblStep", RX, 290, 556, 16)
    x.BackStyle = 0: x.Font.Size = 9.5: x.ForeColor = C_TEXT: x.WordWrap = False
    Set x = Ctl(d, "Label", "lblPct", RX + 560, 290, 60, 16)
    x.BackStyle = 0: x.Font.Size = 9.5: x.ForeColor = C_TEXT: x.TextAlign = 3: x.Caption = ""

    ' SONUCLAR: a box with its caption on the top border, the log inside it without a border
    Set x = Ctl(d, "Label", "lblLogBox", RX, 320, 620, 220)
    x.BackColor = C_BACK: x.BorderStyle = 1: x.BorderColor = C_LINE: x.Caption = ""
    Set x = Ctl(d, "Label", "lblLogCap", RX + 10, 314, 70, 13)
    x.BackColor = C_BACK: x.ForeColor = C_TEXT: x.Font.Size = 8.5: x.WordWrap = False: x.Caption = ""
    Set x = Ctl(d, "TextBox", "txtLog", RX + 7, 330, 606, 200)
    x.MultiLine = True: x.WordWrap = True: x.Locked = True: x.ScrollBars = 2
    x.BorderStyle = 0: x.SpecialEffect = 0: x.BackColor = C_BACK
    x.Font.Name = "Consolas": x.Font.Size = 9.5: x.ForeColor = C_TEXT

    ' footer buttons
    Set x = Ctl(d, "CommandButton", "cmdCopy", RX, BASE_H - 34, 74, 26)
    x.BackColor = C_BACK: x.ForeColor = C_TEXT: x.Font.Size = 9.5
    Set x = Ctl(d, "CommandButton", "cmdSave", RX + 80, BASE_H - 34, 74, 26)
    x.BackColor = C_BACK: x.ForeColor = C_TEXT: x.Font.Size = 9.5
    Set x = Ctl(d, "CommandButton", "cmdClear", RX + 160, BASE_H - 34, 74, 26)
    x.BackColor = C_BACK: x.ForeColor = C_TEXT: x.Font.Size = 9.5
    Set x = Ctl(d, "CommandButton", "cmdClose", BASE_W - 94, BASE_H - 34, 74, 26)
    x.BackColor = C_BACK: x.ForeColor = C_TEXT: x.Font.Size = 9.5: x.Cancel = True
    d.Controls("cmdRun").TabIndex = 0

    s = "' " & FORM_VERSION & vbCrLf
    For i = 0 To FIELD_SLOTS - 1
        s = s & "Public WithEvents fc" & i & " As MSForms.ComboBox" & vbCrLf
    Next i
    For i = 0 To FIELD_SLOTS - 1
        s = s & "Private Sub fc" & i & "_Change(): PANEL.EvField " & i & ": End Sub" & vbCrLf
    Next i
    s = s & _
        "Private Sub cmdRun_Click(): PANEL.EvRun: End Sub" & vbCrLf & _
        "Private Sub cmdCopy_Click(): PANEL.EvCopy: End Sub" & vbCrLf & _
        "Private Sub cmdSave_Click(): PANEL.EvSave: End Sub" & vbCrLf & _
        "Private Sub cmdClear_Click(): PANEL.EvClear: End Sub" & vbCrLf & _
        "Private Sub cmdClose_Click()" & vbCrLf & _
        "    If PANEL.EvCanClose() Then Unload Me" & vbCrLf & _
        "End Sub" & vbCrLf & _
        "Private Sub UserForm_Resize(): PANEL.EvResize: End Sub" & vbCrLf & _
        "Private Sub UserForm_MouseMove(ByVal B As Integer, ByVal S As Integer, ByVal X As Single, ByVal Y As Single): PANEL.EvHover -1: End Sub" & vbCrLf & _
        "Private Sub fraList_MouseMove(ByVal B As Integer, ByVal S As Integer, ByVal X As Single, ByVal Y As Single): PANEL.EvHover -1: End Sub" & vbCrLf & _
        "Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)" & vbCrLf & _
        "    If CloseMode = 0 Then" & vbCrLf & _
        "        If Not PANEL.EvCanClose() Then Cancel = True" & vbCrLf & _
        "    End If" & vbCrLf & _
        "End Sub" & vbCrLf
    For i = 0 To ROWS_MAX - 1
        s = s & "Private Sub r" & i & "_Click(): PANEL.EvRow " & i & ": End Sub" & vbCrLf & _
            "Private Sub b" & i & "_Click(): PANEL.EvRow " & i & ": End Sub" & vbCrLf & _
            "Private Sub r" & i & "_MouseMove(ByVal B As Integer, ByVal S As Integer, ByVal X As Single, ByVal Y As Single): PANEL.EvHover " & i & ": End Sub" & vbCrLf & _
            "Private Sub b" & i & "_MouseMove(ByVal B As Integer, ByVal S As Integer, ByVal X As Single, ByVal Y As Single): PANEL.EvHover " & i & ": End Sub" & vbCrLf
    Next i
    If c.CodeModule.CountOfLines > 0 Then c.CodeModule.DeleteLines 1, c.CodeModule.CountOfLines
    c.CodeModule.AddFromString s
End Sub
