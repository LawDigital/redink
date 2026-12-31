' Part of "Red Ink" (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
' 2.1.26 W1040 (BUG-18405): the separate reader process. The children here are this self-test program itself; nothing
' reads the desktop. "crash" is a real access violation in native code, the kind .NET cannot catch.
Imports AskInky

Friend Module ReaderChecks
    <System.Runtime.InteropServices.DllImport("msvcrt.dll", CallingConvention:=System.Runtime.InteropServices.CallingConvention.Cdecl)>
    Private Function memset(target As System.IntPtr, value As Integer, count As System.UIntPtr) As System.IntPtr
    End Function

    Private ReadOnly Big As String = New String("ä"c, 1999998) & "€z"
    Private Const Patience As Integer = 120000      ' ms for an answer that must come. 2.1.44: on a full computer 20 s was not enough; the limits of Ask Inky itself are not touched

    Friend Function RunAsChild() As Boolean
        Dim args As String() = System.Environment.GetCommandLineArgs()
        Dim at As Integer = System.Array.IndexOf(args, "--reader-child")
        If at < 0 Then Return False
        Dim mode As String = args(at + 1)
        If mode = "no-start" Then Return True
        If mode = "slow-start" Then System.Threading.Thread.Sleep(1500)
        If mode = "real" Then
            SelectionReaderChild.Run(AddressOf HiddenDesktop.AnswerFromWindow)
            Return True
        End If
        SelectionReaderChild.Run(Function(operation As Char) As SelectionResult
                                     If operation = "P"c Then Return New SelectionResult()
                                     Select Case mode
                                         Case "crash" : memset(New System.IntPtr(16), 1, New System.UIntPtr(8UI))
                                         Case "hang" : System.Threading.Thread.Sleep(System.Threading.Timeout.Infinite)
                                         Case "throw" : Throw New System.InvalidOperationException("secret text")
                                         Case "nothing" : Return Nothing
                                     End Select
                                     Return New SelectionResult With {.Text = Big, .Editable = False}
                                 End Function)
        Return True
    End Function

    Private Sub UseChild(mode As String)
        SelectionReader.StartCommand = Function()
                                           Dim info As New System.Diagnostics.ProcessStartInfo(System.Environment.ProcessPath)
                                           info.ArgumentList.Add("--reader-child") : info.ArgumentList.Add(mode)
                                           Return info
                                       End Function
        ' end the child of the previous mode; the next request starts the new one
        Dim id As Integer = SelectionReader.CurrentProcessId
        If id <> 0 Then
            Try
                Using p As System.Diagnostics.Process = System.Diagnostics.Process.GetProcessById(id)
                    p.Kill() : p.WaitForExit(5000)
                End Using
            Catch ex As System.ArgumentException
                System.Diagnostics.Debug.WriteLine("already ended")
            End Try
        End If
    End Sub

    Private Function Ask(operation As Char, ms As Integer) As SelectionResult
        Return SelectionReader.RequestAsync(operation, ms).GetAwaiter().GetResult()
    End Function

    Private Function Gone(id As Integer) As Boolean
        For i As Integer = 1 To 600
            Try
                Using p As System.Diagnostics.Process = System.Diagnostics.Process.GetProcessById(id)
                    If p.HasExited Then Return True
                End Using
            Catch ex As System.ArgumentException
                Return True
            End Try
            System.Threading.Thread.Sleep(100)
        Next
        Return False
    End Function

    Friend Sub Run(check As System.Action(Of String, Boolean))
        Dim code As Integer = HiddenDesktop.Launch()
        check("reader: text of a real provider in another process is read, and whether something stands beside the selection (exit" & code & ")", code = 0)
        UseChild("ok")
        Dim r As SelectionResult = Ask("S"c, Patience)
        check("reader: 2,000,000 characters arrive unchanged, read-only known", r IsNot Nothing AndAlso r.Text = Big AndAlso r.Editable.HasValue AndAlso Not r.Editable.Value AndAlso r.Method = "uia")
        Dim first As Integer = SelectionReader.CurrentProcessId
        Dim watch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
        For i As Integer = 1 To 200
            Ask("P"c, Patience)
        Next
        System.Console.WriteLine("INFO reader: 200 requests, average ms " & (watch.Elapsed.TotalMilliseconds / 200).ToString("0.00", System.Globalization.CultureInfo.InvariantCulture))
        check("reader: the same process answers again", first <> 0 AndAlso SelectionReader.CurrentProcessId = first)
        Dim both = {SelectionReader.RequestAsync("S"c, Patience), SelectionReader.RequestAsync("S"c, Patience)}
        System.Threading.Tasks.Task.WaitAll(both)
        check("reader: two requests at once both get their full answer", both(0).Result?.Text = Big AndAlso both(1).Result?.Text = Big)

        UseChild("crash")
        check("reader: ready before the crash", Ask("P"c, Patience) IsNot Nothing)
        Dim crashed As Integer = SelectionReader.CurrentProcessId
        watch.Restart()
        r = Ask("S"c, Patience)
        System.Console.WriteLine("INFO reader: crash noticed after ms " & watch.ElapsedMilliseconds)
        check("reader: native access violation -> no result, Ask Inky goes on", r Is Nothing AndAlso Gone(crashed))
        check("reader: a new process answers after the crash", Ask("P"c, Patience) IsNot Nothing AndAlso SelectionReader.CurrentProcessId <> crashed)

        UseChild("hang")
        check("reader: ready before the hang", Ask("P"c, Patience) IsNot Nothing)
        Dim hanging As Integer = SelectionReader.CurrentProcessId
        watch.Restart()
        r = Ask("S"c, 700)
        check("reader: hanging call -> no result at the time limit", r Is Nothing AndAlso watch.ElapsedMilliseconds >= 600 AndAlso watch.ElapsedMilliseconds < 12000)      ' the call itself never ends
        check("reader: the hanging process is ended", Gone(hanging))

        UseChild("throw")
        check("reader: ordinary error -> no result, process stays", Ask("P"c, Patience) IsNot Nothing AndAlso Ask("S"c, Patience) Is Nothing AndAlso Ask("P"c, Patience) IsNot Nothing)
        UseChild("nothing")
        check("reader: nothing focused -> no result", Ask("S"c, Patience) Is Nothing)
        UseChild("no-start")
        check("reader: child ends at once -> no result", Ask("S"c, Patience) Is Nothing)
        UseChild("slow-start")
        check("reader: child not ready in time -> no result", Ask("S"c, 300) Is Nothing)
        Dim starting As Integer = SelectionReader.CurrentProcessId
        check("reader: ... but it is kept and answers the next request", Ask("S"c, Patience)?.Text = Big AndAlso SelectionReader.CurrentProcessId = starting)
        SelectionReader.StartCommand = Function() New System.Diagnostics.ProcessStartInfo("C:\not-there\none.exe")
        UseChildKillOnly()
        check("reader: program missing -> no result", Ask("S"c, 5000) Is Nothing)

        ' the child ends when its Ask Inky is gone (pipe closed), even in the middle of a hanging call
        Dim info As New System.Diagnostics.ProcessStartInfo(System.Environment.ProcessPath) With {.UseShellExecute = False, .CreateNoWindow = True, .RedirectStandardInput = True, .RedirectStandardOutput = True}
        info.ArgumentList.Add("--reader-child") : info.ArgumentList.Add("hang")
        Using orphan As System.Diagnostics.Process = System.Diagnostics.Process.Start(info)
            orphan.StandardOutput.BaseStream.ReadByte()
            orphan.StandardInput.BaseStream.WriteByte(CByte(AscW("S"c))) : orphan.StandardInput.BaseStream.Flush()
            System.Threading.Thread.Sleep(200)
            orphan.StandardInput.Close()
            check("reader: ends with Ask Inky, also while hanging", orphan.WaitForExit(60000))
        End Using
        UseChild("ok")
        Ask("P"c, Patience)
        Dim last As Integer = SelectionReader.CurrentProcessId
        SelectionReader.Stop()
        check("reader: closing Ask Inky ends the process, none is started again", last <> 0 AndAlso Gone(last) AndAlso Ask("S"c, 1000) Is Nothing AndAlso SelectionReader.CurrentProcessId = 0)
    End Sub

    Private Sub UseChildKillOnly()
        Dim id As Integer = SelectionReader.CurrentProcessId
        If id = 0 Then Return
        Using p As System.Diagnostics.Process = System.Diagnostics.Process.GetProcessById(id)
            p.Kill() : p.WaitForExit(5000)
        End Using
    End Sub
End Module