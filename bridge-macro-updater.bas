Attribute VB_Name = "UPDATE"
Option Explicit

' ============================================================================
'  Bridge macro updater - check this workbook's modules against the released
'  ones in the macro folder of this PC, and replace the stale ones on
'  confirmation.
' ----------------------------------------------------------------------------
'  Why this exists: these modules are pasted into Excel by hand, so the code
'  in a workbook and the code in the repo drift apart silently. That has
'  already cost a debugging round trip - a fix was reported as ineffective
'  twice because the module had never been re-imported. SCRIPT_VERSION was
'  added so a run at least SAYS which version produced it; this closes the
'  loop by putting in the current one.
'
'  HOW MODULES ARE IDENTIFIED
'  A .bas may carry "Attribute VB_Name" (so File > Import names the module);
'  every "Attribute ..." line is stripped before the code is written in
'  (AddFromString would turn it into a syntax error). The module name inside a
'  workbook is whatever the person pasting it typed. Matching on that would
'  be unreliable, so every managed module declares its own SCRIPT_ID,
'  SCRIPT_VERSION and SCRIPT_CHANGELOG, and this updater reads those out of
'  the code itself.
'
'  WHERE THE NEW MACROS COME FROM (owner 2026-12-19)
'  This module reads a folder of this PC and nothing else:
'    %LOCALAPPDATA%\BridgeMacros\feed\manifest.txt   one
'                                         "id|version|changelog" per line,
'                                         # = comment
'    %LOCALAPPDATA%\BridgeMacros\feed\<id>.bas       the module text
'  The Bridge Inputs app (tools/project_input) fills the folder and checks
'  every file. It can also update the closed workbooks of a project by
'  itself; this button is for the workbook that is open.
'  An optional 4th field lists the ids a module needs, separated by commas:
'    midas-bridge-build|2026-11-12a|...|midas-core
'  (written by make_manifest.py from the module's SCRIPT_NEEDS constant).
'  A 5th field holds the module's name in the VBA project (the VB_Name of the
'  published file). A line with it always has 5 fields, an empty needs field
'  included:
'    kilif|2026-11-19a|...|midas-core|KILIF
'    macro-panel|2026-11-17a|...||PANEL
'  e.g.
'    global-input-pull|2026-10-27a|Pulls INPUT values by key from GLOBAL_INPUT.
'    bridge-macro-updater|2026-10-27a|Adapted from the Culvert updater.
'
'  REQUIREMENT - THIS ONE CATCHES PEOPLE OUT
'  Replacing code needs "Trust access to the VBA project object model":
'    File > Options > Trust Center > Trust Center Settings >
'    Macro Settings > tick "Trust access to the VBA project object model"
'  It is OFF by default and is per-machine, not per-workbook. Without it,
'  CheckBridgeMacroUpdates still reports what is stale - it just cannot
'  install anything.
'
'  SAFETY
'   * nothing is replaced without an explicit Yes
'   * a file with no SCRIPT_ID is refused
'   * a file whose SCRIPT_VERSION differs from the manifest's is refused
'   * a module NEWER than the released one is listed as AHEAD and never
'     replaced, so the updater cannot downgrade anything
'
'  MODULES THAT ARE ADDED
'  A module a workbook does not have is never added on its own: each workbook
'  keeps its own set. The exception is a module that an INSTALLED module
'  needs (4th manifest field), e.g. the shared MIDAS_CORE: it is listed as
'  MISSING and added, before the modules that call it are replaced. Its name
'  in the project is the VB_Name of the published file. A workbook whose
'  updater is older than 2026-11-12a replaces the callers first and the
'  updater last; the new updater then finds the missing module and asks once
'  more.
'
'  OLD MODULES THAT ARE TAKEN OVER (2026-11-19)
'  A module without SCRIPT_ID is invisible to this updater. The one exception:
'  a STANDARD module that carries the name of a managed module (5th manifest
'  field) while the workbook holds no module with that id. It is the old,
'  unversioned form of that module (e.g. the sheet macro KILIF). It is listed
'  on its own in the question and, on Yes, its code is replaced in place like
'  a stale module, so buttons that point at it keep working. The old code is
'  written to the TEMP folder first and the file is named in the report. A
'  manifest without the 5th field offers no take-over.
'
'  HOW THIS MODULE UPDATES ITSELF
'  Rewriting a module while one of its own procedures is on the call stack
'  can crash Excel or corrupt the VBA project, so this module is never
'  touched by InstallUpdates. Instead, when it is itself stale:
'    1. every other stale module is replaced first, as normal
'    2. the workbook is SAVED - so if anything below goes wrong, nothing
'       else is lost
'    3. a throwaway module (BOOTSTRAP_MODULE) is added and scheduled with
'       Application.OnTime, and this macro returns
'    4. the bootstrap runs from Excel's idle loop, with no code from this
'       module running, and rewrites this module from the macro folder
'    5. it then schedules FinishBridgeSelfUpdate - which is the NEW code -
'       to delete the bootstrap and report
'  A bootstrap left behind by a crash is removed on the next check.
'
'  NO LOCAL BACKUP IS TAKEN BEFORE REPLACING. The published .bas files are
'  themselves the record of what a module looked like at any point - this
'  repo's git history is the backup, not a per-workbook copy. If a
'  workbook-specific edit needs recovering, it has to come from wherever
'  that edit was made, not from this updater.
'
'  THE FEED IS PUBLIC
'  The published .bas files carry no secret: no path, key or password. The
'  global input file's location is kept in a workbook property, never in the module.
'
'  WHAT AN UPDATE DOES NOT PRESERVE
'  Any local edit to a managed module - a tweaked JOB_LIST, a changed
'  sheet name, an adjusted zoom - is replaced by the published version,
'  with NO local backup taken first (see above). Keep per-workbook
'  customisation on the worksheet, not in the module.
' ============================================================================


' ---------------------------------------------------------------------------
'  CONFIG
' ---------------------------------------------------------------------------

Private Const SCRIPT_VERSION As String = "2026-12-19a"

' One-line summary of what changed in THIS version, shown when the updater
' finds itself stale. One physical line, no "|".
Private Const SCRIPT_CHANGELOG As String = "Reads the released macros from the macro folder of this PC, which the Bridge Inputs app fills and checks; the report is a plain message box; Takes over an old module that has the name of a managed module and no version (shown in the question, its old code is saved in the TEMP folder first); Adds a module that an installed module needs (e.g. the shared MIDAS_CORE) before the modules that call it are replaced"

' Identifies this module to the updater regardless of what it was
' named when pasted into Excel - these files carry no VB_Name, so the
' module name in the VBA project is whatever the user typed.
Private Const SCRIPT_ID As String = "bridge-macro-updater"

' The macro folder of this PC, under %LOCALAPPDATA%. The Bridge Inputs app
' fills it (tools/project_input/macros.py, FOLDER).
Private Const FEED_FOLDER As String = "\BridgeMacros\feed"

' The throwaway module that performs a self-update - see HOW THIS MODULE
' UPDATES ITSELF above. Removed again by FinishBridgeSelfUpdate, or by the
' next check if a crash left it behind.
Private Const BOOTSTRAP_MODULE As String = "BridgeUpdaterBootstrap"

' vbext_ComponentType.vbext_ct_StdModule, spelled out so no reference to
' the VBIDE library is needed.
Private Const STD_MODULE As Long = 1

' Scripted run (BridgeMacroUpdateSilent): no dialogs, the reports go to
' mSilentLog. mTestFolder replaces the macro folder for that run only.
Private mSilent As Boolean
Private mSilentLog As String
Private mTestFolder As String



' ===========================================================================
'  MAIN - the only entry point you need
' ===========================================================================
Public Sub CheckBridgeMacroUpdates()

    Dim manifest As String
    Dim comp As Object
    Dim code As String
    Dim thisId As String, thisVer As String
    Dim latest As String, latestChangelog As String
    Dim okLog As String, staleLog As String, skipLog As String, aheadLog As String
    Dim okCount As Long, staleCount As Long
    Dim staleNames As String
    Dim installedIds As String
    Dim addNames As String, addLog As String, addCount As Long
    Dim plainNames As String, takeNames As String, takeLog As String, takeCount As Long
    Dim todo As String
    Dim selfStale As Boolean, selfCompName As String, selfLog As String, selfLatest As String
    Dim trustMsg As String
    Dim answer As VbMsgBoxResult
    Dim report As String
    Dim prompt As String

    If Not ReadFeed("manifest.txt", manifest) Then
        Call Tell("CANNOT CHECK: the macro folder of this PC is empty." & vbCrLf & vbCrLf & _
                  "Open the Bridge Inputs app once: it puts the newest macros into the folder. " & _
                  "Then run this again." & vbCrLf & vbCrLf & "Folder: " & FeedFolder(), False)
        Exit Sub
    End If

    trustMsg = VbaTrustProblem()

    ' Enumerating VBComponents is what actually trips the Trust Center
    ' setting - VbaTrustProblem() already proved that above via its own
    ' On Error Resume Next. Doing it again here unguarded would crash with
    ' the same 1004 before the trust message ever gets shown, so skip the
    ' loop entirely when the project is not reachable.
    If Len(trustMsg) = 0 Then
        ' A bootstrap left behind by an interrupted self-update.
        Call RemoveBootstrapModule

        For Each comp In ThisWorkbook.VBProject.VBComponents
            code = ComponentCode(comp)
            thisId = ConstValue(code, "SCRIPT_ID")
            If Len(thisId) > 0 Then
                installedIds = installedIds & "|" & LCase$(thisId)
            ElseIf IsPlainModule(comp) Then
                plainNames = plainNames & "|" & comp.Name
            End If
            If StrComp(thisId, SCRIPT_ID, vbTextCompare) = 0 Then
                ' This module. Never handed to InstallUpdates - it is
                ' replaced last, by BeginSelfUpdate. Uses the constant, not
                ' the parsed code, since this is the code actually running.
                latest = ManifestVersion(manifest, thisId)
                If Len(latest) = 0 Or StrComp(SCRIPT_VERSION, latest, vbTextCompare) = 0 Then
                    ' not published, or current
                ElseIf VersionIsNewer(SCRIPT_VERSION, latest) Then
                    aheadLog = aheadLog & "  - " & comp.Name & "  " & SCRIPT_VERSION & _
                               "  (released: " & latest & ")" & vbCrLf
                Else
                    selfStale = True
                    selfCompName = comp.Name
                    selfLatest = latest
                    selfLog = "  - " & comp.Name & "  " & SCRIPT_VERSION & _
                              "  ->  " & latest & vbCrLf
                    latestChangelog = ManifestChangelog(manifest, thisId)
                    If Len(latestChangelog) > 0 Then
                        selfLog = selfLog & "      " & NewestEntry(latestChangelog) & vbCrLf
                    End If
                End If
            ElseIf Len(thisId) > 0 Then
                thisVer = ConstValue(code, "SCRIPT_VERSION")
                latest = ManifestVersion(manifest, thisId)
                If Len(latest) = 0 Then
                    skipLog = skipLog & "  - " & comp.Name & " (" & thisId & _
                              "): not in the macro folder" & vbCrLf
                ElseIf StrComp(thisVer, latest, vbTextCompare) = 0 Then
                    okCount = okCount + 1
                    okLog = okLog & "  - " & comp.Name & "  " & thisVer & vbCrLf
                ElseIf VersionIsNewer(thisVer, latest) Then
                    ' Newer than the released one - e.g. pasted from the repo
                    ' before the release. Never offered for replacement: that would
                    ' be a downgrade.
                    aheadLog = aheadLog & "  - " & comp.Name & "  " & thisVer & _
                               "  (released: " & latest & ")" & vbCrLf
                Else
                    staleCount = staleCount + 1
                    latestChangelog = ManifestChangelog(manifest, thisId)
                    staleLog = staleLog & "  - " & comp.Name & "  " & thisVer & _
                               "  ->  " & latest & vbCrLf
                    If Len(latestChangelog) > 0 Then
                        staleLog = staleLog & "      " & NewestEntry(latestChangelog) & vbCrLf
                    End If
                    ' The expected version travels with the row, so
                    ' InstallUpdates can refuse another version.
                    staleNames = staleNames & comp.Name & "|" & thisId & "|" & latest & ";"
                End If
            End If
        Next comp

        ' Old modules without a version that carry a managed module's name. Their
        ' ids count as installed from here on, so what they need is added too.
        takeNames = TakeOvers(manifest, plainNames & "|", installedIds, takeLog, takeCount)

        ' Modules the installed ones need and this workbook does not have.
        addNames = MissingNeeds(manifest, installedIds & "|", addLog, addCount)
    End If

    ' The module lists. Missing and stale first - they are what the question
    ' is about; MsgBox cuts a long text off at the bottom.
    If addCount > 0 Then report = report & "MISSING, WILL BE ADDED (" & addCount & "):" & vbCrLf & addLog & vbCrLf
    If takeCount > 0 Then report = report & "OLD MODULE WITHOUT A VERSION, WILL BE REPLACED (" & takeCount & "):" & vbCrLf & takeLog & vbCrLf
    If staleCount > 0 Then report = report & "OUT OF DATE (" & staleCount & "):" & vbCrLf & staleLog & vbCrLf
    If selfStale Then report = report & "UPDATER ITSELF (replaced last):" & vbCrLf & selfLog & vbCrLf
    If Len(aheadLog) > 0 Then report = report & "NEWER THAN THE RELEASED ONE (left alone):" & vbCrLf & aheadLog & vbCrLf
    If Len(skipLog) > 0 Then report = report & "NOT MANAGED:" & vbCrLf & skipLog & vbCrLf
    If okCount > 0 Then report = report & "UP TO DATE (" & okCount & "):" & vbCrLf & okLog

    report = "Bridge macro update check  [" & SCRIPT_VERSION & "]" & vbCrLf & _
             "Macro folder of " & FeedDate() & vbCrLf & _
             String(46, "-") & vbCrLf & report

    If Len(trustMsg) > 0 Then
        Call Tell("CANNOT CHECK:" & vbCrLf & trustMsg & vbCrLf & vbCrLf & report, False)
        Exit Sub
    End If

    If staleCount = 0 And addCount = 0 And takeCount = 0 And Not selfStale Then
        If okCount = 0 And Len(aheadLog) = 0 Then
            Call Tell("No Bridge modules found in this workbook." & vbCrLf & vbCrLf & _
                      report, True)
        Else
            Call Tell("OK - nothing to update." & vbCrLf & vbCrLf & report, True)
        End If
        Exit Sub
    End If

    ' The question and its warnings FIRST: with every module stale after a
    ' release, the list alone runs past what a MsgBox can show, and the
    ' question used to be cut off.
    If staleCount + IIf(selfStale, 1, 0) > 0 Then
        todo = "replace the " & (staleCount + IIf(selfStale, 1, 0)) & " out-of-date module(s)"
    End If
    If takeCount > 0 Then
        todo = todo & IIf(Len(todo) > 0, ", ", "") & "replace the " & takeCount & " old module(s) that have no version"
    End If
    If addCount > 0 Then
        todo = todo & IIf(Len(todo) > 0, " and ", "") & "add the " & addCount & " missing module(s)"
    End If
    prompt = UCase$(Left$(todo, 1)) & Mid$(todo, 2) & "?" & vbCrLf & vbCrLf & _
             "No local backup is taken - any per-workbook edit to a managed " & _
             "module is lost. Save your work before continuing." & vbCrLf & vbCrLf
    If takeCount > 0 Then
        prompt = prompt & "An old module without a version carries the name of a managed module: " & _
                 "its code is replaced by the managed module of the same name. " & _
                 "Its old code is saved in the TEMP folder first." & vbCrLf & vbCrLf
    End If
    If selfStale Then
        prompt = prompt & "The updater itself goes LAST: the workbook is SAVED " & _
                 "automatically first, then it rewrites itself once this " & _
                 "macro has finished." & vbCrLf & vbCrLf
    End If
    prompt = prompt & report

    If mSilent Then
        ' scripted run: no question, and the updater never rewrites itself
        mSilentLog = mSilentLog & report & vbCrLf
        If staleCount + addCount + takeCount > 0 Then Call InstallUpdates(addNames & takeNames & staleNames)
        If selfStale Then mSilentLog = mSilentLog & "NOTE: the updater itself is out of date; a scripted run leaves it alone." & vbCrLf
        Exit Sub
    End If

    answer = MsgBox(FitReport(prompt, SCRIPT_ID), vbYesNo + vbQuestion, "Bridge macro updater")

    If answer <> vbYes Then Exit Sub

    ' Missing modules first: a module that calls them must never be in the
    ' project without them.
    If staleCount + addCount + takeCount > 0 Then Call InstallUpdates(addNames & takeNames & staleNames)
    If selfStale Then Call BeginSelfUpdate(selfCompName, selfLatest)

End Sub


' ===========================================================================
'  INSTALL
' ===========================================================================

' staleList is "moduleName|scriptId|expectedVersion;" repeated. A row with an
' empty moduleName is a module to ADD (see MissingNeeds). A row with a 4th
' field "old" is a TAKE-OVER (see TakeOvers): the module has no version, its
' code is saved to the TEMP folder before it is replaced. Each module's code is
' replaced IN PLACE, with no backup taken first (see the header comment's
' NO LOCAL BACKUP note) - the component is never removed and re-imported,
' so the module keeps its name and any references to it.
Private Sub InstallUpdates(ByVal staleList As String)

    Dim rows() As String
    Dim f() As String
    Dim i As Long
    Dim comp As Object
    Dim newCode As String
    Dim installedChangelog As String
    Dim doneLog As String, failLog As String
    Dim doneCount As Long, failCount As Long
    Dim adding As Boolean, why As String
    Dim taking As Boolean, oldPath As String

    rows = Split(staleList, ";")

    For i = LBound(rows) To UBound(rows)
        If Len(Trim$(rows(i))) > 0 Then
            f = Split(rows(i), "|")
            adding = (Len(f(0)) = 0)
            If adding Then f(0) = f(1)          ' until it has a module name, show the id
            taking = False
            If UBound(f) >= 3 Then taking = (f(3) = "old")

            If Not ReadFeed(f(1) & ".bas", newCode) Then
                failCount = failCount + 1
                failLog = failLog & "  - " & f(0) & ": not in the macro folder - open the Bridge Inputs app" & vbCrLf
            ElseIf Len(ConstValue(newCode, "SCRIPT_ID")) = 0 Then
                ' Refuse to install something that is not one of these modules.
                failCount = failCount + 1
                failLog = failLog & "  - " & f(0) & ": the file has no " & _
                          "SCRIPT_ID, refusing to install it" & vbCrLf
            ElseIf StrComp(ConstValue(newCode, "SCRIPT_VERSION"), f(2), vbTextCompare) <> 0 Then
                ' The app replaces the files one by one, the manifest last.
                failCount = failCount + 1
                failLog = failLog & "  - " & f(0) & ": the file is version " & _
                          ConstValue(newCode, "SCRIPT_VERSION") & ", not " & f(2) & _
                          " - the macro folder is being filled. Try again." & vbCrLf
            ElseIf taking And StrComp(ConstValue(newCode, "SCRIPT_ID"), f(1), vbTextCompare) <> 0 Then
                ' A take-over writes over code that carries no id of its own, so
                ' the file must be exactly the module the manifest named.
                failCount = failCount + 1
                failLog = failLog & "  - " & f(0) & ": the file holds the module " & _
                          ConstValue(newCode, "SCRIPT_ID") & ", not " & f(1) & " - left as it is" & vbCrLf
            Else
                Set comp = Nothing
                why = "module vanished"
                If adding Then
                    Set comp = NewComponent(newCode, f(1), why)
                    If Not comp Is Nothing Then f(0) = comp.Name
                Else
                    On Error Resume Next
                    Set comp = ThisWorkbook.VBProject.VBComponents(f(0))
                    On Error GoTo 0
                End If

                oldPath = ""
                If taking Then
                    If Not comp Is Nothing Then oldPath = SaveOldCode(comp)
                End If

                If comp Is Nothing Then
                    failCount = failCount + 1
                    failLog = failLog & "  - " & f(0) & ": " & why & vbCrLf
                ElseIf taking And Len(oldPath) = 0 Then
                    failCount = failCount + 1
                    failLog = failLog & "  - " & f(0) & ": its old code could not be saved to the TEMP folder - left as it is" & vbCrLf
                ElseIf ReplaceComponentCode(comp, newCode) Then
                    doneCount = doneCount + 1
                    doneLog = doneLog & "  - " & f(0) & IIf(adding, "  added  ", IIf(taking, "  (no version)  ->  ", "  ->  ")) & _
                              ConstValue(newCode, "SCRIPT_VERSION") & vbCrLf
                    If taking Then doneLog = doneLog & "      old code saved: " & oldPath & vbCrLf
                    ' Read from the new code, not the manifest - this
                    ' is what actually got installed, guaranteed consistent
                    ' with it even if the manifest and the module disagree.
                    installedChangelog = ConstValue(newCode, "SCRIPT_CHANGELOG")
                    If Len(installedChangelog) > 0 Then
                        doneLog = doneLog & "      " & NewestEntry(installedChangelog) & vbCrLf
                    End If
                Else
                    failCount = failCount + 1
                    failLog = failLog & "  - " & f(0) & ": replace failed" & vbCrLf
                    ' an added module that could not be filled is taken out again
                    If adding Then
                        On Error Resume Next
                        ThisWorkbook.VBProject.VBComponents.Remove comp
                        On Error GoTo 0
                    End If
                End If
            End If
        End If
    Next i

    ' Failures first - MsgBox cuts a long text off at the bottom.
    Call Tell("Bridge macro update  [" & SCRIPT_VERSION & "]" & vbCrLf & String(46, "-") & vbCrLf & _
           "Save the workbook to keep the updated code." & vbCrLf & vbCrLf & _
           IIf(failCount > 0, "FAILED (" & failCount & "):" & vbCrLf & failLog & vbCrLf, "") & _
           IIf(doneCount > 0, "UPDATED (" & doneCount & "):" & vbCrLf & doneLog, ""), (failCount = 0))

End Sub


' A new, empty standard module for a module this workbook lacks. Its name is
' the VB_Name of the published file (the id in capitals when the file has
' none). Nothing when a module of that name is already there: it would be
' another module, since it does not carry this SCRIPT_ID.
Private Function NewComponent(ByVal newCode As String, ByVal scriptId As String, ByRef why As String) As Object

    Dim nm As String
    Dim p As Long, q As Long
    Dim comp As Object

    p = InStr(1, newCode, "Attribute VB_Name = " & Chr$(34), vbTextCompare)
    If p > 0 Then
        p = p + Len("Attribute VB_Name = ") + 1
        q = InStr(p, newCode, Chr$(34))
        If q > p Then nm = Mid$(newCode, p, q - p)
    End If
    If Len(nm) = 0 Then nm = UCase$(Replace(scriptId, "-", "_"))

    On Error Resume Next
    Set comp = ThisWorkbook.VBProject.VBComponents(nm)
    On Error GoTo 0
    If Not comp Is Nothing Then
        why = "a module named " & nm & " is already here without SCRIPT_ID " & scriptId & " - rename or remove it"
        Exit Function
    End If

    On Error Resume Next
    Set comp = ThisWorkbook.VBProject.VBComponents.Add(STD_MODULE)
    If Not comp Is Nothing Then comp.Name = nm
    If Err.Number <> 0 Then
        why = "could not add the module " & nm & ": " & Err.Description
        If Not comp Is Nothing Then ThisWorkbook.VBProject.VBComponents.Remove comp
        Set comp = Nothing
    End If
    Err.Clear
    On Error GoTo 0
    Set NewComponent = comp

End Function


' Rows ("|scriptId|version;", module name empty) for the modules that the
' installed ones need and the workbook lacks. installedIds is "|id|id|" in
' lower case. A needed module can need another one: the list is walked until
' nothing new turns up. An id that is not in the macro folder is left out.
Private Function MissingNeeds(ByVal manifest As String, ByVal installedIds As String, _
                              ByRef addLog As String, ByRef addCount As Long) As String

    Dim todo() As String, needs() As String
    Dim i As Long, k As Long
    Dim id As String, need As String, latest As String
    Dim rows As String

    todo = Split(Mid$(installedIds, 2), "|")
    i = LBound(todo)
    Do While i <= UBound(todo)
        id = Trim$(todo(i))
        If Len(id) > 0 Then
            needs = Split(ManifestField(manifest, id, 3), ",")
            For k = LBound(needs) To UBound(needs)
                need = LCase$(Trim$(needs(k)))
                If Len(need) > 0 And InStr(1, installedIds, "|" & need & "|", vbBinaryCompare) = 0 Then
                    latest = ManifestVersion(manifest, need)
                    If Len(latest) > 0 Then
                        rows = rows & "|" & need & "|" & latest & ";"
                        addCount = addCount + 1
                        addLog = addLog & "  - " & need & "  " & latest & "  (needed by " & id & ")" & vbCrLf
                        installedIds = installedIds & need & "|"
                        ReDim Preserve todo(LBound(todo) To UBound(todo) + 1)
                        todo(UBound(todo)) = need
                    End If
                End If
            Next k
        End If
        i = i + 1
    Loop
    MissingNeeds = rows

End Function


' True for a standard module that is not the self-update bootstrap. Sheet,
' ThisWorkbook, class and form modules are never taken over.
Private Function IsPlainModule(ByVal comp As Object) As Boolean

    On Error Resume Next
    IsPlainModule = (comp.Type = STD_MODULE) And (StrComp(comp.Name, BOOTSTRAP_MODULE, vbTextCompare) <> 0)
    If Err.Number <> 0 Then IsPlainModule = False
    Err.Clear
    On Error GoTo 0

End Function


' Rows ("moduleName|scriptId|version|old;") for the standard modules that carry
' no SCRIPT_ID but the name of a managed module (5th manifest field) whose id
' this workbook does not hold: the old, unversioned form of that module.
' plainNames is "|name|name|"; installedIds is "|id|id" in lower case and gets
' the ids taken over, so MissingNeeds adds what they need. Never this updater.
Private Function TakeOvers(ByVal manifest As String, ByVal plainNames As String, _
                           ByRef installedIds As String, _
                           ByRef takeLog As String, ByRef takeCount As Long) As String

    Dim rows() As String
    Dim f() As String
    Dim i As Long, p As Long, q As Long
    Dim ln As String, takeId As String, wantName As String, realName As String
    Dim rowsOut As String

    If Len(plainNames) < 3 Then Exit Function

    manifest = Replace(manifest, vbCrLf, vbLf)
    manifest = Replace(manifest, vbCr, vbLf)
    rows = Split(manifest, vbLf)

    For i = LBound(rows) To UBound(rows)
        ln = Trim$(rows(i))
        If Len(ln) > 0 And Left$(ln, 1) <> "#" Then
            f = Split(ln, "|")
            If UBound(f) >= 4 Then
                takeId = LCase$(Trim$(f(0)))
                wantName = Trim$(f(4))
                If Len(takeId) > 0 And Len(wantName) > 0 And Len(Trim$(f(1))) > 0 And _
                   StrComp(takeId, SCRIPT_ID, vbTextCompare) <> 0 Then
                    p = InStr(1, plainNames, "|" & wantName & "|", vbTextCompare)
                    If p > 0 And InStr(1, installedIds & "|", "|" & takeId & "|", vbBinaryCompare) = 0 Then
                        q = InStr(p + 1, plainNames, "|")
                        realName = Mid$(plainNames, p + 1, q - p - 1)
                        rowsOut = rowsOut & realName & "|" & takeId & "|" & Trim$(f(1)) & "|old;"
                        takeCount = takeCount + 1
                        takeLog = takeLog & "  - " & realName & "  (no version)  ->  " & takeId & " " & Trim$(f(1)) & vbCrLf
                        If Len(Trim$(f(2))) > 0 Then takeLog = takeLog & "      " & NewestEntry(Trim$(f(2))) & vbCrLf
                        installedIds = installedIds & "|" & takeId
                    End If
                End If
            End If
        End If
    Next i
    TakeOvers = rowsOut

End Function


' Writes the code of comp to <TEMP>\<SCRIPT_ID>_old_<module>_<stamp>.bas and
' returns the path; "" when it could not be written. A take-over replaces code
' that is in no repo, so it is kept here first.
Private Function SaveOldCode(ByVal comp As Object) As String

    Dim oldFile As String
    Dim fileNo As Integer

    On Error GoTo Failed
    oldFile = Environ$("TEMP") & "\" & SCRIPT_ID & "_old_" & comp.Name & "_" & _
              Format$(Now, "yyyymmdd_hhnnss") & ".bas"
    fileNo = FreeFile
    Open oldFile For Output As #fileNo
    Print #fileNo, ComponentCode(comp)
    Close #fileNo
    SaveOldCode = oldFile
    Exit Function
Failed:
    On Error Resume Next
    If fileNo <> 0 Then Close #fileNo
    SaveOldCode = ""

End Function


' The macro folder of this PC, or the test folder of a scripted run.
Private Function FeedFolder() As String
    If Len(mTestFolder) > 0 Then FeedFolder = mTestFolder Else FeedFolder = Environ$("LOCALAPPDATA") & FEED_FOLDER
End Function


' When the app last looked at the released macros (it sets the time of the manifest).
Private Function FeedDate() As String
    On Error Resume Next
    FeedDate = Format$(FileDateTime(FeedFolder() & "\manifest.txt"), "yyyy-mm-dd hh:nn")
End Function


' Reads one file of the macro folder (plain ASCII text). False when it is not there.
Private Function ReadFeed(ByVal fileName As String, ByRef outText As String) As Boolean

    Dim path As String
    Dim fileNo As Integer

    path = FeedFolder() & "\" & fileName
    outText = ""
    On Error GoTo Failed
    If Len(Dir$(path)) = 0 Then Exit Function
    fileNo = FreeFile
    Open path For Binary Access Read As #fileNo
    outText = Space$(LOF(fileNo))
    Get #fileNo, , outText
    Close #fileNo
    ReadFeed = (Len(outText) > 0)
    Exit Function
Failed:
    On Error Resume Next
    If fileNo <> 0 Then Close #fileNo
    ReadFeed = False

End Function


' A report: a message box, or the log of a scripted run.
Private Sub Tell(ByVal report As String, ByVal ok As Boolean)
    If mSilent Then
        mSilentLog = mSilentLog & report & vbCrLf
    Else
        MsgBox FitReport(report, SCRIPT_ID), IIf(ok, vbInformation, vbExclamation), "Bridge macro updater"
    End If
End Sub


' Scripted entry (tests, install builds): the same check without dialogs.
' Replaces every out-of-date module and adds the missing ones without asking;
' never rewrites the updater itself. Returns the report. testFolder replaces the
' macro folder; it is used only when it is in the TEMP folder of this PC.
Public Function BridgeMacroUpdateSilent(Optional ByVal testFolder As String = "") As String

    mSilent = True
    mSilentLog = ""
    mTestFolder = ""
    If InStr(1, testFolder, Environ$("TEMP") & "\", vbTextCompare) = 1 And InStr(testFolder, "..") = 0 Then mTestFolder = testFolder
    On Error GoTo Failed
    Call CheckBridgeMacroUpdates
    BridgeMacroUpdateSilent = mSilentLog
Done:
    mSilent = False
    mTestFolder = ""
    Exit Function
Failed:
    BridgeMacroUpdateSilent = "FAIL: " & Err.Description & vbCrLf & mSilentLog
    Resume Done

End Function


Private Function ReplaceComponentCode(ByVal comp As Object, ByVal newCode As String) As Boolean

    On Error Resume Next
    With comp.CodeModule
        If .CountOfLines > 0 Then .DeleteLines 1, .CountOfLines
        .AddFromString StripAttributes(newCode)
    End With
    ReplaceComponentCode = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0

End Function


' Drops the "Attribute ..." lines of an exported .bas (VB_Name etc.); they are
' only valid in a file import, not inside a code module.
Private Function StripAttributes(ByVal code As String) As String

    Dim lines() As String
    Dim i As Long
    Dim out As String

    lines = Split(Replace(code, vbCrLf, vbLf), vbLf)
    For i = LBound(lines) To UBound(lines)
        If StrComp(Left$(LTrim$(lines(i)), 10), "Attribute ", vbTextCompare) <> 0 Then
            out = out & lines(i) & vbCrLf
        End If
    Next i
    StripAttributes = out

End Function


' ===========================================================================
'  SELF-UPDATE - see HOW THIS MODULE UPDATES ITSELF in the header
' ===========================================================================

' Steps 2-3: check the new code, save, plant the bootstrap, schedule it, return.
' Nothing in this module is rewritten here - that happens only once this
' procedure and CheckBridgeMacroUpdates have both finished.
Private Sub BeginSelfUpdate(ByVal compName As String, ByVal expectedVersion As String)

    Dim newCode As String
    Dim finishCall As String
    Dim boot As Object
    Dim stage As String

    If Len(ThisWorkbook.Path) = 0 Then
        MsgBox "The updater did not update itself: this workbook has never been " & _
               "saved, and it must be saved before the updater rewrites itself." & _
               vbCrLf & "Save it and run the check again.", vbExclamation
        Exit Sub
    End If

    If Not ReadFeed(SCRIPT_ID & ".bas", newCode) Then
        MsgBox "The updater did not update itself: its new version is not in the macro folder." & vbCrLf & _
               "Open the Bridge Inputs app and try again.", vbExclamation
        Exit Sub
    End If

    ' Stricter than InstallUpdates: it must be THIS module, not merely some
    ' managed one, or another module's code would overwrite the updater.
    If StrComp(ConstValue(newCode, "SCRIPT_ID"), SCRIPT_ID, vbTextCompare) <> 0 Or _
       StrComp(ConstValue(newCode, "SCRIPT_VERSION"), expectedVersion, vbTextCompare) <> 0 Then
        MsgBox "The updater did not update itself: the file in the macro folder is " & _
               ConstValue(newCode, "SCRIPT_ID") & " " & ConstValue(newCode, "SCRIPT_VERSION") & _
               ", not " & SCRIPT_ID & " " & expectedVersion & ".", vbExclamation
        Exit Sub
    End If

    ' Chain to FinishBridgeSelfUpdate only if the new code still has it -
    ' Application.OnTime on a missing macro is a runtime error.
    If InStr(1, newCode, "Sub FinishBridgeSelfUpdate", vbTextCompare) > 0 Then
        finishCall = QualifiedMacro("FinishBridgeSelfUpdate")
    End If

    On Error GoTo Failed

    ' BEFORE anything risky. Every module InstallUpdates just replaced is on
    ' disk after this, so a crash further down costs only this step.
    stage = "save the workbook"
    ThisWorkbook.Save

    stage = "add the " & BOOTSTRAP_MODULE & " module"
    Call RemoveBootstrapModule
    Set boot = ThisWorkbook.VBProject.VBComponents.Add(STD_MODULE)
    boot.Name = BOOTSTRAP_MODULE
    With boot.CodeModule
        ' The VBE may already have inserted "Option Explicit".
        If .CountOfLines > 0 Then .DeleteLines 1, .CountOfLines
        .AddFromString BootstrapCode(compName, FeedFolder() & "\" & SCRIPT_ID & ".bas", finishCall)
    End With

    stage = "schedule the bootstrap"
    Application.OnTime Now, QualifiedMacro("BridgeUpdaterBootstrapRun")
    Exit Sub

Failed:
    MsgBox "The updater did not update itself - it could not " & stage & ":" & _
           vbCrLf & Err.Description & vbCrLf & vbCrLf & _
           "The other updates are unaffected. Nothing in the updater was changed.", _
           vbExclamation
    On Error Resume Next
    Call RemoveBootstrapModule

End Sub

' The bootstrap module's source. It is the ONLY code running when the
' updater is rewritten: it replaces the updater from newFile, then hands
' over to finishCall (the NEW updater's
' FinishBridgeSelfUpdate) - or, if the new code has none, just says so.
Private Function BootstrapCode(ByVal compName As String, ByVal newFile As String, _
                               ByVal finishCall As String) As String

    Dim b As String

    b = "Option Explicit" & vbCrLf & vbCrLf
    b = b & "' Temporary - written by the Bridge macro updater to replace itself." & vbCrLf
    b = b & "' Safe to delete if it is ever left behind." & vbCrLf & vbCrLf
    b = b & "Public Sub BridgeUpdaterBootstrapRun()" & vbCrLf
    b = b & "    Dim comp As Object" & vbCrLf
    b = b & "    On Error GoTo Failed" & vbCrLf
    b = b & "    Set comp = ThisWorkbook.VBProject.VBComponents(" & VbaLiteral(compName) & ")" & vbCrLf
    b = b & "    With comp.CodeModule" & vbCrLf
    b = b & "        If .CountOfLines > 0 Then .DeleteLines 1, .CountOfLines" & vbCrLf
    b = b & "        .AddFromFile " & VbaLiteral(newFile) & vbCrLf
    b = b & "    End With" & vbCrLf
    b = b & "    On Error Resume Next" & vbCrLf
    If Len(finishCall) > 0 Then
        b = b & "    Application.OnTime Now, " & VbaLiteral(finishCall) & vbCrLf
    Else
        b = b & "    MsgBox " & VbaLiteral("The Bridge macro updater replaced itself. Delete " & _
                "the " & BOOTSTRAP_MODULE & " module and save the workbook.") & _
                ", vbInformation" & vbCrLf
    End If
    b = b & "    Exit Sub" & vbCrLf
    b = b & "Failed:" & vbCrLf
    b = b & "    MsgBox " & VbaLiteral("The Bridge macro updater could not replace itself: ") & _
            " & Err.Description & vbCrLf & vbCrLf & " & _
            VbaLiteral("The workbook was saved just before this step. Close it " & _
                       "WITHOUT saving and reopen it to get the previous updater " & _
                       "back, then paste bridge-macro-updater.bas in by hand.") & _
            ", vbExclamation" & vbCrLf
    b = b & "End Sub" & vbCrLf

    BootstrapCode = b

End Function

' Step 5. Runs as the NEW code, scheduled by the bootstrap, so the
' bootstrap is no longer running and can be removed. Public because
' Application.OnTime can only reach public procedures.
Public Sub FinishBridgeSelfUpdate()

    Call RemoveBootstrapModule

    MsgBox "Bridge macro updater updated itself to " & SCRIPT_VERSION & "." & _
           vbCrLf & vbCrLf & SCRIPT_CHANGELOG & vbCrLf & vbCrLf & _
           "Save the workbook to keep it.", vbInformation, "Bridge macro updater"

    ' An updater older than 2026-11-12a could not add modules: the modules it
    ' just replaced may need one (e.g. MIDAS_CORE). One older than 2026-11-19a
    ' could not take over an old module without a version. Look once more.
    If AnyMissingNeeds() Then Call CheckBridgeMacroUpdates

End Sub

' True when an installed module needs a module this workbook lacks, or an old
' module without a version waits to be taken over (see TakeOvers). False
' when the macro folder or the VBA project cannot be read: the next check says why.
Private Function AnyMissingNeeds() As Boolean

    Dim manifest As String, ids As String, addLog As String
    Dim addCount As Long
    Dim plainNames As String, takeLog As String, takeCount As Long
    Dim comp As Object
    Dim thisId As String

    If Len(VbaTrustProblem()) > 0 Then Exit Function
    If Not ReadFeed("manifest.txt", manifest) Then Exit Function
    For Each comp In ThisWorkbook.VBProject.VBComponents
        thisId = ConstValue(ComponentCode(comp), "SCRIPT_ID")
        If Len(thisId) > 0 Then
            ids = ids & "|" & LCase$(thisId)
        ElseIf IsPlainModule(comp) Then
            plainNames = plainNames & "|" & comp.Name
        End If
    Next comp
    Call TakeOvers(manifest, plainNames & "|", ids, takeLog, takeCount)
    Call MissingNeeds(manifest, ids & "|", addLog, addCount)
    AnyMissingNeeds = (addCount + takeCount > 0)

End Function

' Deletes the bootstrap module if one exists. Safe whenever the bootstrap
' itself is not the code running.
Private Sub RemoveBootstrapModule()

    Dim comp As Object

    On Error Resume Next
    Set comp = ThisWorkbook.VBProject.VBComponents(BOOTSTRAP_MODULE)
    If Not comp Is Nothing Then ThisWorkbook.VBProject.VBComponents.Remove comp
    Err.Clear
    On Error GoTo 0

End Sub

' A macro name Application.OnTime resolves in THIS workbook even when
' another workbook is active.
Private Function QualifiedMacro(ByVal procName As String) As String
    QualifiedMacro = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & procName
End Function

' s as a VBA string literal, quotes doubled.
Private Function VbaLiteral(ByVal s As String) As String
    VbaLiteral = """" & Replace(s, """", """""") & """"
End Function


' ===========================================================================
'  HELPERS
' ===========================================================================

' "" when the VBA project object model is reachable, otherwise the message
' to show the user. Reading .VBComponents is what actually trips the Trust
' Center setting, so that is what gets tested - after the password lock,
' which blocks the same read but needs a different fix. Protection reads 1
' (vbext_pp_locked) until the password is entered in the VBA editor; from
' then on the project is open for this Excel session and the saved file
' keeps its lock.
Private Function VbaTrustProblem() As String

    Dim n As Long
    Dim prot As Long

    On Error Resume Next
    prot = ThisWorkbook.VBProject.Protection
    If Err.Number = 0 And prot = 1 Then
        VbaTrustProblem = "The VBA project of this workbook is password-locked." & vbCrLf & _
            "Press Alt+F11, double-click VBAProject (" & ThisWorkbook.Name & ")," & vbCrLf & _
            "enter the password, then run the updater again." & vbCrLf & _
            "The lock stays in the saved file - it is only open for this Excel session."
        On Error GoTo 0
        Exit Function
    End If
    Err.Clear
    n = ThisWorkbook.VBProject.VBComponents.count
    If Err.Number <> 0 Then
        Err.Clear
        VbaTrustProblem = "Excel is blocking access to the VBA project." & vbCrLf & _
            "Tick: File > Options > Trust Center > Trust Center Settings >" & vbCrLf & _
            "      Macro Settings > Trust access to the VBA project object model" & vbCrLf & _
            "then reopen the workbook. (This is a per-machine Excel setting.)"
    End If
    On Error GoTo 0

End Function


Private Function ComponentCode(ByVal comp As Object) As String

    On Error Resume Next
    With comp.CodeModule
        If .CountOfLines > 0 Then ComponentCode = .Lines(1, .CountOfLines)
    End With
    Err.Clear
    On Error GoTo 0

End Function


' Pulls the literal out of:  Private Const <name> As String = "value"
Private Function ConstValue(ByVal code As String, ByVal constName As String) As String

    Dim posConst As Long, q1 As Long, q2 As Long

    posConst = InStr(1, code, "Const " & constName & " As String", vbTextCompare)
    If posConst = 0 Then Exit Function

    q1 = InStr(posConst, code, """")
    If q1 = 0 Then Exit Function

    q2 = InStr(q1 + 1, code, """")
    If q2 = 0 Then Exit Function

    ConstValue = Mid$(code, q1 + 1, q2 - q1 - 1)

End Function


' Looks up one id in the manifest. Lines are "id|version"; blank lines and
' lines starting with "#" are ignored.
Private Function ManifestVersion(ByVal manifest As String, ByVal wantId As String) As String

    Dim rows() As String
    Dim f() As String
    Dim i As Long
    Dim ln As String

    manifest = Replace(manifest, vbCrLf, vbLf)
    manifest = Replace(manifest, vbCr, vbLf)
    rows = Split(manifest, vbLf)

    For i = LBound(rows) To UBound(rows)
        ln = Trim$(rows(i))
        If Len(ln) > 0 And Left$(ln, 1) <> "#" Then
            f = Split(ln, "|")
            If UBound(f) >= 1 Then
                If StrComp(Trim$(f(0)), wantId, vbTextCompare) = 0 Then
                    ManifestVersion = Trim$(f(1))
                    Exit Function
                End If
            End If
        End If
    Next i

End Function


' Same lookup as ManifestVersion, but the 3rd pipe field (the one-line
' changelog) instead of the 2nd. "" when the line has no 3rd field - an
' older 2-field "id|version" manifest line still works, it just has
' nothing to show here.
' A changelog lists the changes of every version, newest first, separated by "; ":
' the report shows only the newest one (owner 2026-11-12: the window was too wide).
Private Function NewestEntry(ByVal changelog As String) As String
    Dim p As Long
    p = InStr(1, changelog, "; ", vbBinaryCompare)
    If p > 0 Then NewestEntry = Left$(changelog, p - 1) Else NewestEntry = changelog
End Function


Private Function ManifestChangelog(ByVal manifest As String, ByVal wantId As String) As String

    Dim rows() As String
    Dim f() As String
    Dim i As Long
    Dim ln As String

    manifest = Replace(manifest, vbCrLf, vbLf)
    manifest = Replace(manifest, vbCr, vbLf)
    rows = Split(manifest, vbLf)

    For i = LBound(rows) To UBound(rows)
        ln = Trim$(rows(i))
        If Len(ln) > 0 And Left$(ln, 1) <> "#" Then
            f = Split(ln, "|")
            If UBound(f) >= 1 Then
                If StrComp(Trim$(f(0)), wantId, vbTextCompare) = 0 Then
                    If UBound(f) >= 2 Then ManifestChangelog = Trim$(f(2))
                    Exit Function
                End If
            End If
        End If
    Next i

End Function


' Field number index (0 = id) of the manifest line of wantId; "" when the
' line is shorter. Index 3 = the ids the module needs, separated by commas.
Private Function ManifestField(ByVal manifest As String, ByVal wantId As String, ByVal index As Long) As String

    Dim rows() As String
    Dim f() As String
    Dim i As Long
    Dim ln As String

    manifest = Replace(manifest, vbCrLf, vbLf)
    manifest = Replace(manifest, vbCr, vbLf)
    rows = Split(manifest, vbLf)

    For i = LBound(rows) To UBound(rows)
        ln = Trim$(rows(i))
        If Len(ln) > 0 And Left$(ln, 1) <> "#" Then
            f = Split(ln, "|")
            If StrComp(Trim$(f(0)), wantId, vbTextCompare) = 0 Then
                If UBound(f) >= index Then ManifestField = Trim$(f(index))
                Exit Function
            End If
        End If
    Next i

End Function


' True when version a sorts after b. Versions are "yyyy-mm-dd" plus a
' letter ("2026-09-23e"), which order correctly as plain text.
Private Function VersionIsNewer(ByVal a As String, ByVal b As String) As Boolean
    VersionIsNewer = (StrComp(a, b, vbBinaryCompare) > 0)
End Function


' MsgBox shows only about 1024 characters and silently drops the rest.
' When the report is longer, the whole text goes to <logName>_log.txt next
' to the workbook (or in %TEMP% if it has never been saved) and the MsgBox
' shows the start of it plus where the rest is. Callers put the verdict
' first, so what gets cut is the least important part.
Private Function FitReport(ByVal report As String, ByVal logName As String) As String

    Const MAX_LEN As Long = 900
    Dim path As String
    Dim fileNo As Integer

    If Len(report) <= MAX_LEN Then
        FitReport = report
        Exit Function
    End If

    If Len(ThisWorkbook.Path) > 0 Then
        path = ThisWorkbook.Path & "\" & logName & "_log.txt"
    Else
        path = Environ$("TEMP") & "\" & logName & "_log.txt"
    End If

    On Error Resume Next
    fileNo = FreeFile
    Open path For Output As #fileNo
    Print #fileNo, report
    Close #fileNo
    If Err.Number <> 0 Then path = "(could not be written: " & Err.Description & ")"
    Err.Clear
    On Error GoTo 0

    FitReport = Left$(report, MAX_LEN) & vbCrLf & "..." & vbCrLf & "Full report: " & path

End Function
