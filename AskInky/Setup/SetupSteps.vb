' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: Setup\SetupSteps.vb
' Purpose: 2.1.44: the two steps of the installer that Windows Installer cannot do itself, without any window and without
'          code of the WiX Toolset. Built by build\build-askinky.ps1 with the VB compiler of the .NET Framework (part of Windows),
'          stored in the MSI as AskInkySteps.exe and run by it as the signed-in person. Not part of AskInky.exe.
'   close  <program> [<program>]   ends the Ask Inky that runs from one of these paths, no other one
'   forget <program> [<program>]   removes the saved conversation and the autostart entry, the latter only when it starts one of these paths
' Exit code: 0 done, 1 something could not be done (the installer goes on), 2 wrong call.
' =============================================================================
Option Strict On
Option Explicit On

<Assembly: System.Reflection.AssemblyTitle("Ask Inky installation steps")>
<Assembly: System.Reflection.AssemblyCompany("LawDigital AG")>
<Assembly: System.Reflection.AssemblyProduct("Ask Inky (Red Ink)")>
<Assembly: System.Reflection.AssemblyCopyright("Copyright (c) LawDigital AG, Switzerland")>
<Assembly: System.Reflection.AssemblyVersion("1.0.0.0")>

Friend Module SetupSteps
    Private Const ProgramFile As String = "AskInky.exe"
    Private Const RunKey As String = "Software\Microsoft\Windows\CurrentVersion\Run"
    Private Const RunValue As String = "Ask Inky"

    <System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode, SetLastError:=True)>
    Private Function QueryFullProcessImageName(process As System.IntPtr, flags As Integer, name As System.Text.StringBuilder, ByRef size As Integer) As Boolean
    End Function

    Public Function Main(args As String()) As Integer
        If args.Length < 2 Then Return 2
        Dim programs As System.Collections.Generic.List(Of String) = InstalledPrograms(args)
        If programs.Count = 0 Then Return 2
        Try
            Select Case args(0)
                Case "close" : Return If(CloseRunning(programs), 0, 1)
                Case "forget" : Return If(ForgetSession() And ForgetAutostart(programs), 0, 1)
            End Select
        Catch ex As System.Exception
            Return 1
        End Try
        Return 2
    End Function

    ' The full paths among the arguments; anything that is not an AskInky.exe is left out.
    Friend Function InstalledPrograms(args As String()) As System.Collections.Generic.List(Of String)
        Dim found As New System.Collections.Generic.List(Of String)
        For i As Integer = 1 To args.Length - 1
            Try
                If args(i).Length = 0 OrElse Not System.IO.Path.IsPathRooted(args(i)) Then Continue For
                Dim full As String = System.IO.Path.GetFullPath(args(i))
                If String.Equals(System.IO.Path.GetFileName(full), ProgramFile, System.StringComparison.OrdinalIgnoreCase) Then found.Add(full)
            Catch ex As System.ArgumentException
            Catch ex As System.NotSupportedException
            Catch ex As System.IO.PathTooLongException
            End Try
        Next
        Return found
    End Function

    Friend Function IsOneOf(path As String, programs As System.Collections.Generic.List(Of String)) As Boolean
        For Each program As String In programs
            If String.Equals(path, program, System.StringComparison.OrdinalIgnoreCase) Then Return True
        Next
        Return False
    End Function

    ' Does this autostart entry ("<program>" --autostart) start one of the programs?
    Friend Function IsOwnEntry(entry As String, programs As System.Collections.Generic.List(Of String)) As Boolean
        If String.IsNullOrEmpty(entry) OrElse entry(0) <> """"c Then Return False
        Dim last As Integer = entry.IndexOf(""""c, 1)
        Return last > 1 AndAlso IsOneOf(entry.Substring(1, last - 1), programs)
    End Function

    ' First the normal request to close (Ask Inky saves its conversation then), up to ten seconds to do so, only then the end.
    Private Function CloseRunning(programs As System.Collections.Generic.List(Of String)) As Boolean
        Dim running As New System.Collections.Generic.List(Of System.Diagnostics.Process)
        For Each process As System.Diagnostics.Process In System.Diagnostics.Process.GetProcessesByName(System.IO.Path.GetFileNameWithoutExtension(ProgramFile))
            If IsOneOf(PathOf(process), programs) Then running.Add(process) Else process.Dispose()
        Next
        If running.Count = 0 Then Return True
        Dim request As String = ""
        For Each process As System.Diagnostics.Process In running
            request &= " /PID " & process.Id.ToString(System.Globalization.CultureInfo.InvariantCulture)
        Next
        Dim info As New System.Diagnostics.ProcessStartInfo(System.IO.Path.Combine(System.Environment.SystemDirectory, "taskkill.exe"), request.Trim()) With {
            .UseShellExecute = False, .CreateNoWindow = True}
        Try
            Using ask As System.Diagnostics.Process = System.Diagnostics.Process.Start(info)
                ask.WaitForExit(10000)
            End Using
        Catch ex As System.ComponentModel.Win32Exception          ' refused by an administrator's rule: the end below still works
        End Try
        Dim limit As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
        Dim closed As Boolean = True
        For Each process As System.Diagnostics.Process In running
            Try
                If Not process.WaitForExit(CInt(System.Math.Max(0L, 10000L - limit.ElapsedMilliseconds))) Then process.Kill()
            Catch ex As System.InvalidOperationException            ' it ended by itself in this moment
            Catch ex As System.ComponentModel.Win32Exception        ' it is ending already, or may not be ended
            End Try
            If Not process.WaitForExit(5000) Then closed = False
            process.Dispose()
        Next
        Return closed
    End Function

    ' "" for a process of somebody else. The handle stays open in the Process object, so its number cannot be given to another program.
    Private Function PathOf(process As System.Diagnostics.Process) As String
        Try
            Dim name As New System.Text.StringBuilder(32768)
            Dim size As Integer = name.Capacity
            Return If(QueryFullProcessImageName(process.Handle, 0, name, size), name.ToString(), "")
        Catch ex As System.ComponentModel.Win32Exception
            Return ""
        Catch ex As System.InvalidOperationException
            Return ""
        End Try
    End Function

    Private Function ForgetSession() As Boolean
        Dim folder As String = System.IO.Path.Combine(System.Environment.GetFolderPath(System.Environment.SpecialFolder.LocalApplicationData), "AskInky")
        Dim done As Boolean = True
        For Each name As String In New String() {"session.bin", "session.bin.part"}
            Try
                System.IO.File.Delete(System.IO.Path.Combine(folder, name))
            Catch ex As System.IO.DirectoryNotFoundException
            Catch ex As System.IO.IOException
                done = False
            Catch ex As System.UnauthorizedAccessException
                done = False
            End Try
        Next
        Return done
    End Function

    Private Function ForgetAutostart(programs As System.Collections.Generic.List(Of String)) As Boolean
        Using key As Microsoft.Win32.RegistryKey = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(RunKey, True)
            If key IsNot Nothing AndAlso IsOwnEntry(TryCast(key.GetValue(RunValue), String), programs) Then key.DeleteValue(RunValue, False)
        End Using
        Return True
    End Function
End Module
