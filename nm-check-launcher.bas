Attribute VB_Name = "NM_KONTROL"
Option Explicit
' ============================================================================
'  NM_KONTROL - opens the N-M check window for this workbook (owner 2026-12-01,
'  docs/global-input/nm-check-plan.md). The window is a Python tool (tools\nm_check,
'  fib structuralcodes) that compares the GSD results of the data sheets (section,
'  P-M curve, load ratios) with an independent calculation. It reads the last save of
'  the workbook and writes nothing into it.
'  Macro window (MAKROLAR) > MIDAS sonuclari > N-M kontrolu, or Alt+F8 NM_KONTROL_AC.
'  Tool folder, first found of: the environment variable NM_CHECK_HOME, the folder saved
'  on this PC (GetSetting BridgeMacros / NmCheck / Home), tools\nm_check next to the
'  workbook's folder (the repository layout); else the folder is asked once and saved.
'  The folder must hold nm_window.pyw and the Python environment .venv. When the tool is
'  missing, Yes runs the setup from the feed (nm_check/nm_check_setup.ps1: Python 3.12 by
'  winget for this user if none, the tool files with sha256 checks, packages, and the folder
'  saved for this button); No lets the user pick a folder (saved by SaveSetting).
'  Unsaved changes: save and open / open without saving / cancel.
'  Start: pythonw.exe nm_window.pyw --args-file <UTF-8 file in %TEMP% with the workbook
'  path>; Excel does not wait for the window.
'  Scripted test entry (no dialogs): NM_KONTROL_TEST home, reportFile, startIt
' ============================================================================

Private Const SCRIPT_ID As String = "nm-check-launcher"
Private Const SCRIPT_VERSION As String = "2026-12-01c"
Private Const SCRIPT_CHANGELOG As String = "Fixed: selecting the row in the macro window stopped with run-time error 9 (the tool row lacked its empty field list); New managed module: macro-window row N-M kontrolu opens the N-M check window (Python tool, fib structuralcodes) for this workbook; on a PC without the tool it offers the one-click setup from the feed (Python by winget per user if missing, packages, tool folder saved for the button) or a folder to pick; warns about unsaved changes; writes nothing into the workbook"
'@TOOL 88|MIDAS sonu\u00E7lar\u0131|N-M kontrol\u00FC (structuralcodes)|NM_KONTROL.NM_KONTROL_AC||Bu \u00E7al\u0131\u015Fma kitab\u0131n\u0131n GSD sonu\u00E7lar\u0131n\u0131 ba\u011F\u0131ms\u0131z bir N-M hesab\u0131yla (fib structuralcodes) kar\u015F\u0131la\u015Ft\u0131ran pencereyi a\u00E7ar: kesit kontrol\u00FC, P-M e\u011Frisi ve tasar\u0131m y\u00FCklerinin oranlar\u0131. Dosyan\u0131n son kayd\u0131n\u0131 okur, \u00E7al\u0131\u015Fma kitab\u0131na bir \u015Fey yazmaz. Python arac\u0131 (tools\nm_check) bu bilgisayarda kurulu olmal\u0131; ilk seferde klas\u00F6r\u00FC sorar.|

Private Const MSG_TITLE As String = "N-M KONTROLU"
Private Const REG_APP As String = "BridgeMacros"
Private Const REG_SEC As String = "NmCheck"
Private Const REG_KEY As String = "Home"
Private Const PY_REL As String = "\.venv\Scripts\pythonw.exe"
Private Const PYW_NAME As String = "\nm_window.pyw"
Private Const SETUP_URL As String = "https://raw.githubusercontent.com/Thorindiel-Inc/Bridge_Releases/main/nm_check/nm_check_setup.ps1"

Public Sub NM_KONTROL_AC()
    Dim home As String, msg As String, ans As Long
    On Error GoTo Fail
    home = ToolHome()
    If Len(home) = 0 Then
        msg = "N-M kontrol araci bu bilgisayarda kurulu degil." & vbCrLf & vbCrLf & _
              "Evet: simdi kur (internetten indirir; Python yoksa bu kullanici icin kurar; birkac dakika)" & vbCrLf & _
              "Hayir: aracin klasorunu kendim secerim" & vbCrLf & "Iptal: vazgec"
        ans = UiMsg(msg, vbYesNoCancel + vbQuestion, MSG_TITLE)
        If ans = vbCancel Then Exit Sub
        If ans = vbYes Then RunSetup: Exit Sub
        home = PickFolder()
        If Len(home) = 0 Then Exit Sub
        If Not FileThere(home & PYW_NAME) Then
            UiMsg "Secilen klasorde N-M araci yok (nm_window.pyw bulunamadi):" & vbCrLf & home, vbExclamation, MSG_TITLE
            Exit Sub
        End If
        SaveSetting REG_APP, REG_SEC, REG_KEY, home
    End If
    If Not FileThere(home & PY_REL) Then
        msg = "N-M aracinin Python ortami kurulu degil:" & vbCrLf & home & PY_REL & vbCrLf & vbCrLf & _
              "Kurulum simdi yapilsin mi? (internetten indirir, birkac dakika)"
        If UiMsg(msg, vbYesNo + vbQuestion, MSG_TITLE) = vbYes Then RunSetup
        Exit Sub
    End If
    If Not ThisWorkbook.Saved Then
        msg = "Calisma kitabinda kaydedilmemis degisiklikler var. N-M penceresi dosyanin son kaydini okur." & vbCrLf & vbCrLf & _
              "Evet: kaydet ve ac" & vbCrLf & "Hayir: kaydetmeden ac (son kayit okunur)" & vbCrLf & "Iptal: acma"
        ans = UiMsg(msg, vbYesNoCancel + vbQuestion, MSG_TITLE)
        If ans = vbCancel Then Exit Sub
        If ans = vbYes Then ThisWorkbook.Save
    End If
    StartWindow home, ThisWorkbook.FullName, ""
    UiLog "N-M penceresi aciliyor: " & ThisWorkbook.Name & " (Python; ilk acilis birkac saniye surer)."
    Exit Sub
Fail:
    UiMsg "Hata: " & Err.Description, vbExclamation, MSG_TITLE
End Sub

' downloads the setup script from the feed to %TEMP% and runs it in a visible PowerShell window (no wait);
' the script installs the tool for this user and saves its folder where ToolHome looks (owner 2026-12-01)
Private Sub RunSetup()
    Dim http As Object, st As Object, f As String
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.Open "GET", SETUP_URL & "?t=" & Format$(Now, "yyyymmddhhnnss"), False
    http.Send
    If http.Status <> 200 Then
        UiMsg "Kurulum dosyasi indirilemedi (HTTP " & http.Status & "):" & vbCrLf & SETUP_URL, vbExclamation, MSG_TITLE
        Exit Sub
    End If
    f = Environ$("TEMP") & "\nm_check_setup.ps1"
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1: st.Open
    st.Write http.responseBody
    st.SaveToFile f, 2
    st.Close
    CreateObject("WScript.Shell").Run "powershell.exe -NoProfile -ExecutionPolicy Bypass -File """ & f & """", 1, False
    UiMsg "Kurulum penceresi acildi. Bittiginde (Kurulum tamam) bu dugmeye tekrar basin.", vbInformation, MSG_TITLE
    UiLog "N-M kurulumu baslatildi: " & SETUP_URL
End Sub

' first tool folder that holds nm_window.pyw; "" when none
Private Function ToolHome() As String
    Dim c(1 To 3) As String, i As Long
    c(1) = Environ$("NM_CHECK_HOME")
    c(2) = GetSetting(REG_APP, REG_SEC, REG_KEY, "")
    c(3) = ThisWorkbook.Path & "\..\tools\nm_check"
    For i = 1 To 3
        If Len(c(i)) > 0 Then
            If FileThere(c(i) & PYW_NAME) Then
                ToolHome = CreateObject("Scripting.FileSystemObject").GetAbsolutePathName(c(i))
                Exit Function
            End If
        End If
    Next i
End Function

Private Function FileThere(ByVal p As String) As Boolean
    On Error Resume Next
    FileThere = CreateObject("Scripting.FileSystemObject").FileExists(p)
End Function

Private Function PickFolder() As String
    With Application.FileDialog(4)          ' msoFileDialogFolderPicker
        .Title = "N-M kontrol araci klasoru (tools\nm_check)"
        .AllowMultiSelect = False
        If .Show = -1 Then PickFolder = .SelectedItems(1)
    End With
End Function

' the window does not keep Excel waiting; extra = more command-line arguments
Private Sub StartWindow(ByVal home As String, ByVal book As String, ByVal extra As String)
    Dim argsFile As String, cmd As String
    Randomize
    argsFile = Environ$("TEMP") & "\nm_check_args_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & CStr(Int(Rnd * 100000)) & ".txt"
    WriteUtf8 argsFile, book & vbCrLf
    cmd = """" & home & PY_REL & """ """ & home & PYW_NAME & """ --args-file """ & argsFile & """"
    If Len(extra) > 0 Then cmd = cmd & " " & extra
    CreateObject("WScript.Shell").Run cmd, 1, False
End Sub

Private Sub WriteUtf8(ByVal path As String, ByVal txt As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.WriteText txt
    st.SaveToFile path, 2
    st.Close
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.LoadFromFile path
    ReadUtf8 = st.ReadText
    st.Close
End Function

' ---------------------------------------------------------------------------- scripted test (no dialogs)
' home: tool folder ("" = the same search as the button); startIt: also start the window hidden
' (--hidden: it loads this workbook, calls Python once and closes itself) and wait for its result.
Public Sub NM_KONTROL_TEST(ByVal home As String, ByVal reportFile As String, ByVal startIt As Boolean)
    Dim rep As String, f As String, back As String, smoke As String, t0 As Double, rows As String
    On Error GoTo Fail
    If Len(home) = 0 Then home = ToolHome()
    rep = "tool folder: " & home & vbCrLf
    If Len(home) = 0 Then rep = rep & "FAIL tool folder not found" & vbCrLf: GoTo Done
    rep = rep & IIf(FileThere(home & PYW_NAME), "OK ", "FAIL ") & "nm_window.pyw" & vbCrLf
    rep = rep & IIf(FileThere(home & PY_REL), "OK ", "FAIL ") & "pythonw.exe" & vbCrLf
    rows = ""
    On Error Resume Next
    rows = CStr(Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PANEL.PANEL_TOOLROWS"))
    On Error GoTo Fail
    If Len(rows) = 0 Then
        rep = rep & "INFO macro-window rows not read (no PANEL or no VBA access)" & vbCrLf
    Else
        rep = rep & IIf(InStr(1, rows, "NM_KONTROL.NM_KONTROL_AC", vbTextCompare) > 0, "OK ", "FAIL ") & "macro-window row N-M kontrolu listed" & vbCrLf
    End If
    f = Environ$("TEMP") & "\nm_check_test_args.txt"
    WriteUtf8 f, ThisWorkbook.FullName & vbCrLf
    back = ReadUtf8(f)
    rep = rep & IIf(back = ThisWorkbook.FullName & vbCrLf, "OK ", "FAIL ") & "args file round trip (UTF-8): " & ThisWorkbook.FullName & vbCrLf
    Kill f
    If startIt Then
        smoke = Environ$("TEMP") & "\nm_check_test_smoke.txt"
        If FileThere(smoke) Then Kill smoke
        StartWindow home, ThisWorkbook.FullName, "--hidden --smoke-out """ & smoke & """"
        t0 = Timer
        Do While Not FileThere(smoke) And Timer - t0 < 90
            DoEvents
            Application.Wait Now + TimeSerial(0, 0, 1)
        Loop
        If FileThere(smoke) Then
            rep = rep & "OK window started and answered: " & Trim$(Replace(ReadUtf8(smoke), vbLf, "")) & vbCrLf
            Kill smoke
        Else
            rep = rep & "FAIL window gave no answer in 90 s" & vbCrLf
        End If
    End If
Done:
    WriteUtf8 reportFile, rep
    Exit Sub
Fail:
    rep = rep & "FAIL error " & Err.Number & ": " & Err.Description & vbCrLf
    Resume Done
End Sub
