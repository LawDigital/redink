' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: UpdateWatch.vb
' Purpose: 2.1.28 (DARO UID 2546, BUG-18930..18932): an automatic update stays in the background.
' Architecture: the installer replaces and closes AskInky.exe, so a small helper process runs it: a copy of this program
'          named AskInkyUpdate.exe (--update-watch <msi> <program to start>). It installs without a window, waits for the
'          result and starts Ask Inky again with --after-update, also when the installation failed (until 2.1.27 a
'          failed installation left the person without Ask Inky until the next sign-in to Windows).
' Notes: Red Ink License; third-party attribution is embedded in LICENSE.txt.
' =============================================================================
Public NotInheritable Class UpdateWatch
    Friend Const Argument As String = "--update-watch"
    Friend Const ProgramName As String = "AskInkyUpdate.exe"
    Friend Const InstanceName As String = "Local\RedInk.AskInky.Instance"

    Private Sub New()
    End Sub

    Friend Shared ReadOnly Property Folder As String
        Get
            Return System.IO.Path.Combine(StoragePaths.Root, "updates")
        End Get
    End Property

    ''' <summary>Starts the installation of a checked package. When the helper process cannot be used (for example refused by
    ''' an administrator's rule), the installer is started directly, as before.</summary>
    Friend Shared Sub Start(msiPath As String)
        Try
            Dim copy As String = System.IO.Path.Combine(Folder, ProgramName)
            System.IO.File.Copy(System.Environment.ProcessPath, copy, True)
            Dim info As New System.Diagnostics.ProcessStartInfo(copy) With {.UseShellExecute = False, .WorkingDirectory = Folder}
            info.ArgumentList.Add(Argument)
            info.ArgumentList.Add(msiPath)
            info.ArgumentList.Add(System.Environment.ProcessPath)
            System.Diagnostics.Process.Start(info).Dispose()
            Return
        Catch ex As System.Exception
            ClientLog.Write("update.watch.unavailable", ex)
        End Try
        System.Diagnostics.Process.Start(InstallerCommand(msiPath)).Dispose()
    End Sub

    ' No window at all (/quiet); the log next to the package is for support and holds no secrets.
    Friend Shared Function InstallerCommand(msiPath As String) As System.Diagnostics.ProcessStartInfo
        Dim info As New System.Diagnostics.ProcessStartInfo("msiexec.exe") With {.UseShellExecute = False}
        For Each item As String In {"/i", msiPath, "/quiet", "/norestart", "/l*", msiPath & ".install.log", "AUTOSTARTAFTERINSTALL=1"}
            info.ArgumentList.Add(item)
        Next
        Return info
    End Function

    ' Only a package that Ask Inky itself downloaded and checked: an .msi directly in the updates folder.
    Friend Shared Function IsOwnPackage(msiPath As String) As Boolean
        Try
            Dim full As String = System.IO.Path.GetFullPath(msiPath)
            Return String.Equals(System.IO.Path.GetDirectoryName(full), System.IO.Path.GetFullPath(Folder), System.StringComparison.OrdinalIgnoreCase) AndAlso
                full.EndsWith(".msi", System.StringComparison.OrdinalIgnoreCase)
        Catch
            Return False
        End Try
    End Function

    Friend Shared Function Succeeded(exitCode As Integer) As Boolean
        Return exitCode = 0 OrElse WantsRestart(exitCode)
    End Function

    Friend Shared Function WantsRestart(exitCode As Integer) As Boolean
        Return exitCode = 3010 OrElse exitCode = 1641     ' installed, but Windows has to be restarted (Ask Inky never does that)
    End Function

    Friend Shared ReadOnly Property RestartNotePath As String
        Get
            Return System.IO.Path.Combine(Folder, "restart-wanted.txt")
        End Get
    End Property

    ' 2.1.44: the installer starts the new Ask Inky before its exit code is known. The helper process leaves a note, the new Ask Inky
    ' takes it at its next regular look and tells the person.
    Friend Shared Sub LeaveRestartNote(path As String)
        Try
            System.IO.File.WriteAllText(path, "restart")
        Catch ex As System.Exception
            ClientLog.Write("update.restart-note.write.failed", ex)
        End Try
    End Sub

    ' True once per note. A note from before the last start of Windows is settled and only removed. A note that cannot be removed is
    ' not told, otherwise it would come back every five minutes.
    Friend Shared Function TakeRestartNote(path As String, windowsStartedUtc As System.DateTime) As Boolean
        Try
            If Not System.IO.File.Exists(path) Then Return False
            Dim written As System.DateTime = System.IO.File.GetLastWriteTimeUtc(path)
            System.IO.File.Delete(path)
            Return written > windowsStartedUtc
        Catch ex As System.Exception
            ClientLog.Write("update.restart-note.read.failed", ex)
            Return False
        End Try
    End Function

    ''' <summary>The helper process. After a good installation the new version starts by itself (installer); it is started here
    ''' only when it does not appear. After a failed one the present version is started, but only when the old Ask Inky has
    ''' really ended: while it still holds its instance mark, a new one would end at once and nobody would run (W1040 round 5,
    ''' U2). The start is checked and repeated, at most three times.</summary>
    Friend Shared Function Run(msiPath As String, restart As String, install As System.Func(Of Integer), running As System.Func(Of Boolean),
                               startProgram As System.Action(Of String), Optional waitMs As Integer = 30000, Optional noteRestart As System.Action = Nothing) As Boolean
        Dim code As Integer = -1
        Try
            code = install()
            ClientLog.Write("update.installer.exit=" & code.ToString(System.Globalization.CultureInfo.InvariantCulture))
        Catch ex As System.Exception
            ClientLog.Write("update.installer.failed", ex)
        End Try
        If WantsRestart(code) AndAlso noteRestart IsNot Nothing Then noteRestart()
        If Succeeded(code) Then
            If WaitFor(running, True, waitMs) Then Return True
        ElseIf Not WaitFor(running, False, waitMs) Then
            ClientLog.Write("update.restart.not-needed")            ' it did not end at all, so the person still has it
            Return False
        End If
        For attempt As Integer = 1 To 3
            Try
                startProgram(restart)
                If WaitFor(running, True, waitMs) Then Return Succeeded(code)
            Catch ex As System.Exception
                ClientLog.Write("update.restart.failed", ex)
            End Try
        Next
        ClientLog.Write("update.restart.gave-up")
        Return Succeeded(code)
    End Function

    Private Shared Function WaitFor(running As System.Func(Of Boolean), wanted As Boolean, waitMs As Integer) As Boolean
        Dim limit As Long = System.Environment.TickCount64 + waitMs
        Do
            If running() = wanted Then Return True
            System.Threading.Thread.Sleep(System.Math.Min(500, System.Math.Max(1, waitMs \ 10)))
        Loop While System.Environment.TickCount64 < limit
        Return False
    End Function

    Friend Shared Sub RunProcess(msiPath As String, restart As String)
        If Not IsOwnPackage(msiPath) OrElse Not String.Equals(System.IO.Path.GetFileName(restart), "AskInky.exe", System.StringComparison.OrdinalIgnoreCase) Then
            ClientLog.Write("update.watch.refused")
            Return
        End If
        Run(msiPath, restart, Function() InstallAndWait(msiPath), AddressOf IsAskInkyRunning, AddressOf StartQuietly, noteRestart:=Sub() LeaveRestartNote(RestartNotePath))
    End Sub

    Private Shared Function InstallAndWait(msiPath As String) As Integer
        Using process As System.Diagnostics.Process = System.Diagnostics.Process.Start(InstallerCommand(msiPath))
            process.WaitForExit()
            Return process.ExitCode
        End Using
    End Function

    Private Shared Function IsAskInkyRunning() As Boolean
        Dim instance As System.Threading.Mutex = Nothing
        If Not System.Threading.Mutex.TryOpenExisting(InstanceName, instance) Then Return False
        instance.Dispose()
        Return True
    End Function

    Private Shared Sub StartQuietly(path As String)
        Dim info As New System.Diagnostics.ProcessStartInfo(path) With {.UseShellExecute = False, .WorkingDirectory = System.IO.Path.GetDirectoryName(path)}
        info.ArgumentList.Add(Program.AfterUpdateArgument)
        System.Diagnostics.Process.Start(info).Dispose()
    End Sub

    ''' <summary>What a start has to tell about an update: "" (nothing), "done", "failed" (tried again later) or "stopped" (tried
    ''' as often as allowed). attempted = version the last installation was started for, by this or by an older Ask Inky.</summary>
    Friend Shared Function Outcome(attempted As String, attempts As Integer, installed As String, afterUpdate As Boolean, maximum As Integer) As String
        If String.IsNullOrEmpty(attempted) Then Return ""
        If Not HelperModern.IsNewer(attempted, installed) Then Return "done"
        If Not afterUpdate Then Return ""
        Return If(attempts >= maximum, "stopped", "failed")
    End Function

    ''' <summary>Does this start open a window by itself? After an update never; at the sign-in to Windows only when Ask Inky is
    ''' not signed in; started by the person always.</summary>
    Friend Shared Function OpensAtStart(autostart As Boolean, afterUpdate As Boolean, outcome As String, needsSignIn As Boolean) As Boolean
        If afterUpdate AndAlso outcome.Length > 0 Then Return False
        If autostart OrElse afterUpdate Then Return needsSignIn
        Return True
    End Function
End Class
