' Part of "Red Ink" (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
' 2.1.28 (DARO UID 2546, BUG-18930..18934): quiet automatic update, version in the settings. Nothing is installed or started, no
' window is shown: installer, running check and restart are replaced here.
Imports AskInky

Partial Module Program
    Private Sub UpdateChecks()
        ' ---- what a start shows
        Check("w1056 update: started by the installer after an update -> no window, also when the updater was an old version",
              UpdateWatch.Outcome("2.1.28", 1, "2.1.28", True, 3) = "done" AndAlso Not UpdateWatch.OpensAtStart(False, True, "done", False) AndAlso Not UpdateWatch.OpensAtStart(False, True, "done", True))
        Check("w1056 update: failed -> no window, told as failed; after the last attempt told as stopped",
              UpdateWatch.Outcome("2.1.29", 1, "2.1.28", True, 3) = "failed" AndAlso UpdateWatch.Outcome("2.1.29", 3, "2.1.28", True, 3) = "stopped" AndAlso
              Not UpdateWatch.OpensAtStart(False, True, "failed", False) AndAlso Not UpdateWatch.OpensAtStart(False, True, "stopped", True))
        Check("w1056 update: a failed attempt is not told again at the next ordinary start", UpdateWatch.Outcome("2.1.29", 1, "2.1.28", False, 3) = "")
        Check("w1056 update: no update -> nothing to tell", UpdateWatch.Outcome("", 0, "2.1.28", True, 3) = "" AndAlso UpdateWatch.Outcome(Nothing, 0, "2.1.28", False, 3) = "")
        Check("w1056 update: started by the person -> window, also right after an update by hand", UpdateWatch.OpensAtStart(False, False, "", False) AndAlso UpdateWatch.OpensAtStart(False, False, "done", False))
        Check("w1056 update: sign-in to Windows as before (window only when not signed in)", Not UpdateWatch.OpensAtStart(True, False, "done", False) AndAlso UpdateWatch.OpensAtStart(True, False, "", True))
        Check("w1056 update: first installation by software distribution -> sign-in opens, nothing else", UpdateWatch.OpensAtStart(False, True, "", True) AndAlso Not UpdateWatch.OpensAtStart(False, True, "", False))

        ' ---- the installer without a window
        Dim command = UpdateWatch.InstallerCommand("C:\x y\AskInky-2.1.29-x64.msi")
        Check("w1056 update: installer runs without any window", command.ArgumentList.Contains("/quiet") AndAlso Not command.ArgumentList.Contains("/passive") AndAlso
              command.ArgumentList.Contains("AUTOSTARTAFTERINSTALL=1") AndAlso command.ArgumentList(1) = "C:\x y\AskInky-2.1.29-x64.msi")
        Dim folder = UpdateWatch.Folder
        Check("w1056 update: the helper installs only packages of the updates folder", UpdateWatch.IsOwnPackage(System.IO.Path.Combine(folder, "AskInky-2.1.29-x64.msi")) AndAlso
              Not UpdateWatch.IsOwnPackage("C:\Temp\AskInky-2.1.29-x64.msi") AndAlso Not UpdateWatch.IsOwnPackage(System.IO.Path.Combine(folder, "..\AskInky-2.1.29-x64.msi")) AndAlso
              Not UpdateWatch.IsOwnPackage(System.IO.Path.Combine(folder, "x.exe")) AndAlso Not UpdateWatch.IsOwnPackage(""))

        ' ---- the helper process
        Dim started As Integer = 0, asked As Integer = 0
        Dim restart As System.Action(Of String) = Sub(p As String) started += If(p = "AskInky.exe", 1, 100)
        Check("w1056 update: installed and the new version runs -> nothing started twice", UpdateWatch.Run("m", "AskInky.exe", Function() 0, Function() True, restart, 50) AndAlso started = 0)
        Check("w1056 update: installed but the new version does not appear -> started once", UpdateWatch.Run("m", "AskInky.exe", Function() 3010, Function() started > 0, restart, 50) AndAlso started = 1)
        started = 0
        Check("w1056 update: installation failed (1603), old Ask Inky has ended -> started again, once",
              Not UpdateWatch.Run("m", "AskInky.exe", Function() 1603, Function() started > 0, restart, 5000) AndAlso started = 1)
        ' W1040 round 5, U2: the old one still holds the instance mark; a start before its end would find it and end at once
        Dim endsAfter As Integer = 4, alive As Boolean = False, early As Integer = 0
        Dim oldOrNew As System.Func(Of Boolean) = Function()
                                                      asked += 1
                                                      Return asked <= endsAfter OrElse alive
                                                  End Function
        Dim startNew As System.Action(Of String) = Sub(p) If asked <= endsAfter Then early += 1 Else alive = True
        Check("w1040 r5 U2: refused at once while the old one still ends -> waits, then starts, and it runs",
              Not UpdateWatch.Run("m", "AskInky.exe", Function() 1625, oldOrNew, startNew, 5000) AndAlso early = 0 AndAlso alive)
        started = 0
        Check("w1040 r5 U2: the old one does not end -> no second one is started", Not UpdateWatch.Run("m", "AskInky.exe", Function() 1625, Function() True, restart, 50) AndAlso started = 0)
        Check("w1040 r5 U2: the first start does not hold -> repeated until it runs", Not UpdateWatch.Run("m", "AskInky.exe", Function() 1625, Function() started >= 2, restart, 50) AndAlso started = 2)
        started = 0
        Check("w1040 r5 U2: never more than three starts", Not UpdateWatch.Run("m", "AskInky.exe", Function() 1625, Function() False, restart, 50) AndAlso started = 3)
        started = 0
        Check("w1056 update: installer cannot be started at all -> Ask Inky starts again", Not UpdateWatch.Run("m", "AskInky.exe", Function() As Integer
                                                                                                                                      Throw New System.ComponentModel.Win32Exception(5)
                                                                                                                                  End Function, Function() started > 0, restart, 50) AndAlso started = 1)

        ' ---- 2.1.44: Windows wants a restart (3010, 1641): Ask Inky says so once and never restarts Windows
        Dim notes As Integer = 0
        For Each code In {0, 1603, 1602, 3010, 1641}
            Dim exitCode As Integer = code
            UpdateWatch.Run("m", "AskInky.exe", Function() exitCode, Function() exitCode = 0 OrElse exitCode > 3000 OrElse started > 1, Sub(p) started = 2, 50, noteRestart:=Sub() notes += exitCode)
        Next
        Check("w1091 update: only 3010 and 1641 leave the note about a restart", notes = 3010 + 1641)
        Dim note As String = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "askinky-selftest-" & System.Guid.NewGuid().ToString("N") & ".txt")
        Check("w1091 update: no note -> nothing told", Not UpdateWatch.TakeRestartNote(note, System.DateTime.MinValue))
        UpdateWatch.LeaveRestartNote(note)
        Check("w1091 update: the note is told once", UpdateWatch.TakeRestartNote(note, System.DateTime.UtcNow.AddHours(-1)) AndAlso Not UpdateWatch.TakeRestartNote(note, System.DateTime.UtcNow.AddHours(-1)))
        UpdateWatch.LeaveRestartNote(note)
        Check("w1091 update: Windows was restarted since -> not told, note gone", Not UpdateWatch.TakeRestartNote(note, System.DateTime.UtcNow.AddHours(1)) AndAlso Not System.IO.File.Exists(note))

        ' ---- W1040 round 5, U1: question, answers and conversation survive the update
        Dim keep As String = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "askinky-selftest-" & System.Guid.NewGuid().ToString("N") & ".bin")
        Dim session As New SavedSession With {.Selection = "Ausgewählter Text", .Question = "Noch nicht gesendet: größer?", .ConversationId = "c1", .ThreadId = "t1", .IncludeHistory = False, .Displayed = 0}
        session.Turns.Add(New SavedTurn With {.Question = "Frage 1", .Answer = "Antwort 1"})
        session.Turns.Add(New SavedTurn With {.Question = "Frage 2", .Answer = "Antwort 2"})
        SavedSession.Save(session, keep)
        Dim raw As String = System.IO.File.ReadAllText(keep)
        Dim back = SavedSession.Take(keep)
        Check("w1040 r5 U1: everything comes back", back IsNot Nothing AndAlso back.Selection = session.Selection AndAlso back.Question = session.Question AndAlso back.ConversationId = "c1" AndAlso
              back.ThreadId = "t1" AndAlso Not back.IncludeHistory AndAlso back.Displayed = 0 AndAlso back.Turns.Count = 2 AndAlso back.Turns(1).Answer = "Antwort 2")
        Check("w1040 r5 U1: the file is encrypted for this person and gone after reading", Not raw.Contains("Antwort") AndAlso Not raw.Contains("Noch") AndAlso Not System.IO.File.Exists(keep) AndAlso SavedSession.Take(keep) Is Nothing)
        System.IO.File.WriteAllText(keep, "broken")
        Check("w1040 r5 U1: a damaged file does not stop the start", SavedSession.Take(keep) Is Nothing AndAlso Not System.IO.File.Exists(keep))
        SavedSession.Save(New SavedSession(), keep)
        Check("w1040 r5 U1: nothing to keep -> no file", Not System.IO.File.Exists(keep))
        ' round 6, N1 + N2
        session.SavedUtc = System.DateTime.UtcNow.AddHours(-25)
        System.IO.File.WriteAllText(keep, ConfigStore.Protect(System.Text.Json.JsonSerializer.Serialize(session)))
        Check("w1040 r6 N1: older than one day -> not shown and gone", SavedSession.Take(keep) Is Nothing AndAlso Not System.IO.File.Exists(keep))
        System.IO.Directory.CreateDirectory(keep)                      ' the move onto a folder fails
        Dim refused As Boolean = False
        Try
            SavedSession.Save(session, keep)
        Catch ex As System.Exception
            refused = True
        End Try
        Check("w1040 r6 N2: saving fails -> told to the caller, no part of the file stays", refused AndAlso Not System.IO.File.Exists(keep & ".part"))
        System.IO.Directory.Delete(keep)
        Dim anna As New ClientConfig With {.HelperUrl = "https://helper.example/", .UserId = "u1", .DeviceTokenProtected = "x"}
        Dim change = Function(edit As System.Action(Of ClientConfig)) As ClientConfig
                         Dim other As ClientConfig = ConfigStore.Clone(anna)
                         edit(other)
                         Return other
                     End Function
        Check("w1040 r6 N1: sign-out, another person, another server -> conversation gone",
              SavedSession.OtherAccount(anna, change(Sub(c) c.UserId = "")) AndAlso SavedSession.OtherAccount(anna, change(Sub(c) c.UserId = "u2")) AndAlso
              SavedSession.OtherAccount(anna, change(Sub(c) c.HelperUrl = "https://other.example")))
        Check("w1040 r6 N1: same person signs in again, or the first sign-in -> conversation stays",
              Not SavedSession.OtherAccount(anna, change(Sub(c) c.DeviceTokenProtected = "y")) AndAlso Not SavedSession.OtherAccount(New ClientConfig(), anna))
        Dim keyed As New ClientConfig With {.HelperUrl = "https://helper.example", .ApiKeyProtected = ConfigStore.Protect("k1")}
        Dim sameKey As New ClientConfig With {.HelperUrl = "https://helper.example", .ApiKeyProtected = ConfigStore.Protect("k1")}
        Dim otherKey As New ClientConfig With {.HelperUrl = "https://helper.example", .ApiKeyProtected = ConfigStore.Protect("k2")}
        Check("w1040 r6 N1: account by key only: same key stays, other key gone", Not SavedSession.OtherAccount(keyed, sameKey) AndAlso SavedSession.OtherAccount(keyed, otherKey))

        ' ---- settings and texts
        Check("w1056 settings: last search for updates as a point in time, 0 = never", SettingsForm.LastCheckMilliseconds(System.DateTime.MinValue) = 0 AndAlso
              SettingsForm.LastCheckMilliseconds(New System.DateTime(2026, 12, 26, 7, 41, 0, System.DateTimeKind.Utc)) = 1798270860000L)
        For Each lang In {"de", "en", "fr", "it"}
            Dim bundle = UiStrings.GetBundle(lang)
            For Each entry In {("desktop.updateInstalling", "{version}"), ("desktop.updateDone", "{version}"), ("desktop.updateFailed", "{current}"), ("desktop.updateStopped", "{current}"), ("desktop.updateRestart", "Windows"),
                               ("desktop.version", "{version}"), ("desktop.lastUpdateCheck", "{time}"), ("desktop.neverChecked", "")}
                Dim value As String = Nothing : bundle.TryGetValue(entry.Item1, value)
                Check("w1056 text " & lang & " " & entry.Item1, Not String.IsNullOrWhiteSpace(value) AndAlso value.Contains(entry.Item2) AndAlso Not value.Contains(ChrW(&HDF)) AndAlso Not value.Contains(ChrW(&HC3)))
            Next
        Next

        ' ---- wiring (source of the project, when it is there)
        Dim context As String = ProjectFile("AssistantContext.vb"), main As String = ProjectFile("Program.vb"), setup As String = ProjectFile("Setup\Package.wxs")
        If context.Length > 0 Then
            Check("w1040 r5 U1 source: kept before the installation starts, taken back by the new window",
                  context.IndexOf("SavedSession.Save(form.CurrentSession()", System.StringComparison.Ordinal) > 0 AndAlso
                  context.IndexOf("SavedSession.Save(form.CurrentSession()", System.StringComparison.Ordinal) < context.IndexOf("UpdateWatch.Start(", System.StringComparison.Ordinal) AndAlso
                  ProjectFile("AssistantForm.vb").Contains("RestoreSession(parent.TakeKeptSession())"))
            Check("w1040 r6 N1 source: read and deleted at every start; both ways to change the account forget the conversation",
                  context.IndexOf("keptSession = SavedSession.Take(SavedSession.DefaultPath)", System.StringComparison.Ordinal) > context.IndexOf("Public Sub New(", System.StringComparison.Ordinal) AndAlso
                  context.Split("If SavedSession.OtherAccount(config, candidate) Then ForgetConversation()").Length = 3)
            Dim window As String = ProjectFile("AssistantForm.vb")
            Check("w1040 O1 source: answer, file and screen region asked for before an account change are dropped",
                  context.Contains("accountChanges += 1") AndAlso context.Contains("If exiting OrElse askedBy <> AccountNumber Then Return") AndAlso
                  window.Split("Dim askedBy As Integer = context.AccountNumber").Length = 3 AndAlso window.Split("If askedBy <> context.AccountNumber Then Return").Length = 5)      ' 2.1.40: also a fetched answer and the kept run id
            Check("w1056 update source: message first, then time to read it, then the installation; dictation counts as activity",
                  context.IndexOf("TellUpdate(""desktop.updateInstalling""", System.StringComparison.Ordinal) > 0 AndAlso
                  context.IndexOf("TellUpdate(""desktop.updateInstalling""", System.StringComparison.Ordinal) < context.IndexOf("Task.Delay(8000)", System.StringComparison.Ordinal) AndAlso
                  context.IndexOf("Task.Delay(8000)", System.StringComparison.Ordinal) < context.IndexOf("UpdateWatch.Start(", System.StringComparison.Ordinal) AndAlso
                  context.Contains("If busy OrElse capturing OrElse WindowFront.DictationTyping Then Return True"))
            Check("w1091 update source: the helper process leaves the note, the running Ask Inky looks for it regularly",
                  ProjectFile("UpdateWatch.vb").Contains("noteRestart:=Sub() LeaveRestartNote(RestartNotePath)") AndAlso
                  context.IndexOf("TellRestartWanted()", System.StringComparison.Ordinal) > context.IndexOf("AddHandler updateTimer.Tick", System.StringComparison.Ordinal) AndAlso
                  context.IndexOf("TellRestartWanted()", System.StringComparison.Ordinal) < context.IndexOf("updateTimer.Start()", System.StringComparison.Ordinal))
            Check("w1056 update source: the start after an update neither opens the running Ask Inky nor takes the focus",
                  main.Contains("If Not quiet Then WindowFront.PassForegroundToRunningInstance()") AndAlso main.Contains("setup.Length = 0 AndAlso Not quiet Then"))
            Check("w1056 update source: the installer of the new version passes the argument", setup.Contains("ExeCommand=""--after-update"""))
        End If
    End Sub
End Module
