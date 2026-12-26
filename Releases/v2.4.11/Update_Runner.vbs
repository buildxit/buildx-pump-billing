' BuildX Atomic One-File Auto-Upgrade Runner
Option Explicit
Dim fso, wsh, scriptDir, updatesDir, logPath, jobPath, silentRun
Set fso = CreateObject("Scripting.FileSystemObject")
Set wsh = CreateObject("WScript.Shell")
scriptDir = fso.GetParentFolderName(WScript.ScriptFullName)
updatesDir = scriptDir
logPath = updatesDir & "\update_log.txt"
jobPath = updatesDir & "\update_job.txt"
silentRun = WScript.Arguments.Named.Exists("silent")

Sub LogLine(txt)
    On Error Resume Next
    Dim ts: Set ts = fso.OpenTextFile(logPath, 8, True)
    ts.WriteLine Now & " | " & txt
    ts.Close
End Sub

Sub FailSafe(stepName, errMsg, oldP, bkP, tmpP)
    On Error Resume Next
    If tmpP <> "" Then If fso.FileExists(tmpP) Then fso.DeleteFile tmpP, True
    LogLine "FAIL | " & stepName & " | " & errMsg
    If Not silentRun Then
        MsgBox "Upgrade stopped safely at [" & stepName & "]." & vbCrLf & vbCrLf & _
               "Reason: " & errMsg & vbCrLf & vbCrLf & _
               "Your original workbook is UNTOUCHED:" & vbCrLf & oldP & vbCrLf & _
               "Safety Backup: " & bkP & vbCrLf & vbCrLf & _
               "Support WhatsApp: 01711-370852", vbCritical, "BuildX Safe Auto-Upgrade"
    End If
    WScript.Quit 1
End Sub

Function ComputeSha256(fileP)
    ComputeSha256 = ""
    On Error Resume Next
    Dim tmpF: tmpF = wsh.ExpandEnvironmentStrings("%TEMP%") & "\bx_vbs_sha.txt"
    wsh.Run "cmd.exe /c certutil -hashfile """ & fileP & """ SHA256 > """ & tmpF & """", 0, True
    If fso.FileExists(tmpF) Then
        Dim tf, ln, cl: Set tf = fso.OpenTextFile(tmpF, 1)
        Do Until tf.AtEndOfStream
            ln = tf.ReadLine
            cl = LCase(Replace(Replace(Trim(ln), " ", ""), vbTab, ""))
            If Len(cl) = 64 And InStr(1, cl, "certutil", 1) = 0 Then ComputeSha256 = cl: Exit Do
        Loop
        tf.Close: fso.DeleteFile tmpF, True
    End If
End Function

Dim oldPath, backupPath, stagedNewPath, targetNewPath, expectedSha, oldVer, newVer, expectedOldSize
If fso.FileExists(jobPath) Then
    Dim jf, jln, eqPos, jk, jv: Set jf = fso.OpenTextFile(jobPath, 1)
    Do Until jf.AtEndOfStream
        jln = Trim(jf.ReadLine): eqPos = InStr(jln, "=")
        If eqPos > 1 Then
            jk = LCase(Trim(Left(jln, eqPos - 1))): jv = Trim(Mid(jln, eqPos + 1))
            Select Case jk
                Case "oldpath": oldPath = jv
                Case "backuppath": backupPath = jv
                Case "stagednewpath": stagedNewPath = jv
                Case "targetnewpath": targetNewPath = jv
                Case "expectedsha256": expectedSha = LCase(jv)
                Case "oldver": oldVer = jv
                Case "newver": newVer = jv
                Case "expectedoldsize": If IsNumeric(jv) Then expectedOldSize = CLng(jv)
            End Select
        End If
    Loop
    jf.Close
End If
If WScript.Arguments.Named.Exists("old") Then oldPath = WScript.Arguments.Named("old")
If WScript.Arguments.Named.Exists("backup") Then backupPath = WScript.Arguments.Named("backup")
If WScript.Arguments.Named.Exists("new") Then stagedNewPath = WScript.Arguments.Named("new")
If WScript.Arguments.Named.Exists("target") Then targetNewPath = WScript.Arguments.Named("target")
If WScript.Arguments.Named.Exists("sha") Then expectedSha = LCase(Trim(WScript.Arguments.Named("sha")))
If targetNewPath = "" And oldPath <> "" And stagedNewPath <> "" Then targetNewPath = fso.GetParentFolderName(oldPath) & "\" & fso.GetFileName(stagedNewPath)
If oldPath = "" Or backupPath = "" Or stagedNewPath = "" Or targetNewPath = "" Then FailSafe "JobConfig", "Missing required update_job.txt fields.", oldPath, backupPath, ""

LogLine "START | " & oldVer & " -> " & newVer & " | old=" & oldPath & " | staged=" & stagedNewPath
Dim lockFile, waited, unlocked, stmCheck
lockFile = fso.GetParentFolderName(oldPath) & "\~$" & fso.GetFileName(oldPath)
unlocked = False
For waited = 0 To 45
    If Not fso.FileExists(lockFile) Then
        If Not fso.FileExists(oldPath) Then unlocked = True: Exit For
        On Error Resume Next
        Set stmCheck = fso.OpenTextFile(oldPath, 8, False)
        If Err.Number = 0 Then stmCheck.Close: unlocked = True: Err.Clear: On Error GoTo 0: Exit For
        Err.Clear: On Error GoTo 0
    End If
    WScript.Sleep 1000
Next
If Not unlocked Then FailSafe "StepA_WaitLock", "Old workbook is still open/locked in Excel after 45s. Close Excel and re-run.", oldPath, backupPath, ""
LogLine "StepA_OK | Lock released"

If Not fso.FileExists(backupPath) Then FailSafe "StepB_Backup", "Safety backup not found.", oldPath, backupPath, ""
Dim bkSize: bkSize = fso.GetFile(backupPath).Size
If bkSize <= 0 Then FailSafe "StepB_Backup", "Safety backup file is empty.", oldPath, backupPath, ""
If expectedOldSize > 0 And bkSize <> expectedOldSize Then FailSafe "StepB_Backup", "Backup size mismatch (" & bkSize & " vs " & expectedOldSize & ").", oldPath, backupPath, ""
If Not fso.FileExists(stagedNewPath) Then FailSafe "StepB_Staged", "Staged release file missing.", oldPath, backupPath, ""
If expectedSha <> "" Then
    Dim actSha: actSha = ComputeSha256(stagedNewPath)
    If actSha = "" Or LCase(actSha) <> LCase(expectedSha) Then FailSafe "StepB_SHA256", "SHA-256 verification failed on staged file.", oldPath, backupPath, ""
End If
LogLine "StepB_OK | Backup & SHA256 verified"

Dim statusPath: statusPath = updatesDir & "\upgrade_status.txt"
If fso.FileExists(statusPath) Then fso.DeleteFile statusPath, True
Dim xlApp, wbNew
On Error Resume Next
Set xlApp = CreateObject("Excel.Application")
If Err.Number <> 0 Or xlApp Is Nothing Then FailSafe "StepC_Excel", "Could not start headless Excel: " & Err.Description, oldPath, backupPath, ""
xlApp.Visible = False: xlApp.DisplayAlerts = False: xlApp.ScreenUpdating = False: xlApp.EnableEvents = False: xlApp.AutomationSecurity = 1
Set wbNew = xlApp.Workbooks.Open(stagedNewPath, 0, False)
If Err.Number <> 0 Or wbNew Is Nothing Then
    Dim oErr: oErr = Err.Description: xlApp.Quit: On Error GoTo 0
    FailSafe "StepC_Open", "Could not open staged workbook: " & oErr, oldPath, backupPath, ""
End If
xlApp.Run "'" & fso.GetFileName(stagedNewPath) & "'!modBackupVersion.SilentUpgradeFromPreviousWorkbook", backupPath, statusPath
If Err.Number <> 0 Then
    Dim rErr: rErr = Err.Description: wbNew.Close False: xlApp.Quit: On Error GoTo 0
    FailSafe "StepC_Migrate", "Silent migration error: " & rErr, oldPath, backupPath, ""
End If
wbNew.Close False: xlApp.Quit: Set wbNew = Nothing: Set xlApp = Nothing
On Error GoTo 0
WScript.Sleep 1000
If Not fso.FileExists(statusPath) Then FailSafe "StepC_Status", "Migration status file was not created.", oldPath, backupPath, ""
Dim stTxt: stTxt = Trim(fso.OpenTextFile(statusPath, 1).ReadAll)
If Left(stTxt, 3) <> "OK|" Then FailSafe "StepC_Verify", "Migration reported failure: " & stTxt, oldPath, backupPath, ""
Dim stagedSize: stagedSize = fso.GetFile(stagedNewPath).Size
If stagedSize <= 0 Then FailSafe "StepC_Verify", "Migrated staged file size is 0.", oldPath, backupPath, ""
LogLine "StepC_OK | " & Replace(Replace(stTxt, vbCr, ""), vbLf, "")

Dim tmpTarget: tmpTarget = targetNewPath & ".bx_tmp"
On Error Resume Next
If fso.FileExists(tmpTarget) Then fso.DeleteFile tmpTarget, True
fso.CopyFile stagedNewPath, tmpTarget, True
If Err.Number <> 0 Or Not fso.FileExists(tmpTarget) Then
    Dim cpErr: cpErr = Err.Description: On Error GoTo 0
    FailSafe "StepD_CopyTmp", "Failed staging new file in target folder: " & cpErr, oldPath, backupPath, tmpTarget
End If
If fso.GetFile(tmpTarget).Size <> stagedSize Then
    On Error GoTo 0: FailSafe "StepD_SizeTmp", "Target temp file size mismatch.", oldPath, backupPath, tmpTarget
End If
If LCase(targetNewPath) = LCase(oldPath) Then
    If fso.FileExists(oldPath) Then fso.DeleteFile oldPath, True
    fso.MoveFile tmpTarget, targetNewPath
Else
    If fso.FileExists(targetNewPath) Then fso.DeleteFile targetNewPath, True
    fso.MoveFile tmpTarget, targetNewPath
    If Not fso.FileExists(targetNewPath) Or fso.GetFile(targetNewPath).Size <> stagedSize Then
        On Error GoTo 0: FailSafe "StepD_VerifyNew", "New file placement verification failed.", oldPath, backupPath, tmpTarget
    End If
    Dim delTry: For delTry = 1 To 10
        If Not fso.FileExists(oldPath) Then Exit For
        Err.Clear: fso.DeleteFile oldPath, True
        If Err.Number = 0 Then Exit For
        WScript.Sleep 1000
    Next
End If
If fso.FileExists(stagedNewPath) Then fso.DeleteFile stagedNewPath, True
If fso.FileExists(statusPath) Then fso.DeleteFile statusPath, True
If fso.FileExists(jobPath) Then fso.DeleteFile jobPath, True
On Error GoTo 0
LogLine "StepD_OK | Replaced -> " & targetNewPath

On Error Resume Next
Dim dsk, dFile, sc: dsk = wsh.SpecialFolders("Desktop")
For Each dFile In fso.GetFolder(dsk).Files
    If LCase(fso.GetExtensionName(dFile.Name)) = "lnk" Then
        Set sc = wsh.CreateShortcut(dFile.Path)
        If LCase(Trim(sc.TargetPath)) = LCase(Trim(oldPath)) Then sc.TargetPath = targetNewPath: sc.Save
    End If
Next
On Error GoTo 0

If Not silentRun Then
    MsgBox "Upgrade completed successfully!" & vbCrLf & vbCrLf & _
           "New Version Ready: " & fso.GetFileName(targetNewPath) & vbCrLf & _
           "Safety Backup: " & backupPath & vbCrLf & _
           "Migration Status: " & Replace(Replace(stTxt, vbCr, ""), vbLf, "") & vbCrLf & vbCrLf & _
           "Click OK to open the new workbook and log in.", vbInformation, "BuildX Auto-Upgrade Complete"
    Dim xlVis: Set xlVis = CreateObject("Excel.Application")
    xlVis.Visible = True: xlVis.Workbooks.Open targetNewPath
End If
