' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: SelectionReader.vb
' Purpose: UI Automation reads in a separate, replaceable process of the same program.
' Architecture: Windows native host with embedded Office Web-based interface.
' Notes: Red Ink License and Ask Inky third-party attributions are embedded in LICENSE.txt.
' =============================================================================
' 2.1.26 W1040 (BUG-18405, crash of 25.12.2026): UI Automation runs native code of Windows and answers of a foreign program.
' An access violation in there cannot be caught in .NET; it ends the process. So Ask Inky no longer makes these calls
' itself: the same program file, started with --selection-reader, makes them. It has no window, no settings, no network
' and no credentials, and talks only over its two inherited anonymous pipes. If it crashes, hangs or cannot start, that
' read has no result and SelectionService goes on with the next step of its chain (edit control, clipboard).
' Protocol: child -> "R" when ready. Request: one byte (S = selection, K = control type of the focused element,
' P = ping). Reply: status byte, editable byte (0 unknown, 1 yes, 2 no), Int32 length, UTF-8 text.
Friend NotInheritable Class SelectionReader
    Friend Const Argument As String = "--selection-reader"
    Private Const MaxReplyBytes As Integer = 8000000   ' 2,000,000 characters, at most 3 bytes per UTF-16 unit, plus reserve

    Friend NotInheritable Class Child
        Public Property Process As System.Diagnostics.Process
        Public Property Ready As System.Threading.Tasks.Task(Of Boolean)
    End Class

    Private Shared ReadOnly gate As New System.Threading.SemaphoreSlim(1, 1)
    Private Shared ReadOnly sync As New Object()
    Private Shared current As Child
    Private Shared stopped As Boolean

    ' How the child is started; the self-test puts its own child here.
    Friend Shared Property StartCommand As System.Func(Of System.Diagnostics.ProcessStartInfo) =
        Function() New System.Diagnostics.ProcessStartInfo(System.Environment.ProcessPath, Argument)

    ' Starts the child in the background, so that the first read does not wait for it.
    Friend Shared Sub Warm()
        System.Threading.Tasks.Task.Run(Sub() EnsureChild())
    End Sub

    Friend Shared Sub [Stop]()
        SyncLock sync
            stopped = True
            If current IsNot Nothing Then Discard(current)
        End SyncLock
    End Sub

    Friend Shared ReadOnly Property CurrentProcessId As Integer
        Get
            SyncLock sync
                Return If(current Is Nothing, 0, current.Process.Id)
            End SyncLock
        End Get
    End Property

    Private Shared Function EnsureChild() As Child
        SyncLock sync
            If stopped Then Return Nothing
            If current IsNot Nothing Then
                If Not current.Process.HasExited Then Return current
                Discard(current)
            End If
            Try
                Dim info As System.Diagnostics.ProcessStartInfo = StartCommand.Invoke()
                info.UseShellExecute = False
                info.CreateNoWindow = True
                info.RedirectStandardInput = True
                info.RedirectStandardOutput = True
                info.WorkingDirectory = System.Environment.SystemDirectory   ' never keeps a folder of the person in use
                Dim p As System.Diagnostics.Process = System.Diagnostics.Process.Start(info)
                current = New Child With {.Process = p,
                    .Ready = System.Threading.Tasks.Task.Run(Function()
                                                                 Try
                                                                     Return p.StandardOutput.BaseStream.ReadByte() = AscW("R"c)
                                                                 Catch ex As System.Exception
                                                                     Return False
                                                                 End Try
                                                             End Function)}
                Return current
            Catch ex As System.Exception
                ClientLog.Write("selection.reader.start.failed", ex)
                current = Nothing
                Return Nothing
            End Try
        End SyncLock
    End Function

    Private Shared Sub Discard(target As Child)
        SyncLock sync
            If current Is target Then current = Nothing
            Try
                If Not target.Process.HasExited Then target.Process.Kill()
            Catch ex As System.Exception
                ClientLog.Write("selection.reader.end.failed", ex)
            End Try
        End SyncLock
    End Sub

    ' One request with one deadline for everything. Nothing = no result (crash, time limit, no child, nothing focused).
    Friend Shared Async Function RequestAsync(operation As Char, timeoutMs As Integer) As System.Threading.Tasks.Task(Of SelectionResult)
        Dim watch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
        If Not Await gate.WaitAsync(timeoutMs).ConfigureAwait(False) Then Return Nothing
        Try
            Dim active As Child = Await System.Threading.Tasks.Task.Run(Function() EnsureChild()).ConfigureAwait(False)
            If active Is Nothing Then Return Nothing
            ' Still starting at the deadline: this read has no result, but the child is kept for the next one.
            If Not Await Within(active.Ready, watch, timeoutMs).ConfigureAwait(False) Then
                ClientLog.Write("selection.reader.not-ready")
                Return Nothing
            End If
            If Not active.Ready.Result Then
                Ended(active, "start")
                Return Nothing
            End If
            Dim work As System.Threading.Tasks.Task(Of SelectionResult) = System.Threading.Tasks.Task.Run(Function() Exchange(active, operation))
            If Not Await Within(work, watch, timeoutMs).ConfigureAwait(False) Then
                ' The call hangs in the other program: end the child, never leave an old call running.
                ClientLog.Write("selection.reader.timeout ms=" & timeoutMs.ToString(System.Globalization.CultureInfo.InvariantCulture))
                Discard(active)
                Warm()
                Return Nothing
            End If
            Try
                Return Await work.ConfigureAwait(False)
            Catch ex As System.Exception When TypeOf ex Is System.IO.IOException OrElse TypeOf ex Is System.ObjectDisposedException OrElse TypeOf ex Is System.InvalidOperationException
                Ended(active, "read")
                Return Nothing
            End Try
        Finally
            gate.Release()
        End Try
    End Function

    Private Shared Sub Ended(active As Child, stage As String)
        Dim code As String = "-"
        Try
            If active.Process.WaitForExit(500) Then code = "0x" & active.Process.ExitCode.ToString("X8", System.Globalization.CultureInfo.InvariantCulture)
        Catch ex As System.Exception
            code = "unknown"
        End Try
        ClientLog.Write("selection.reader.ended stage=" & stage & " code=" & code)
        Discard(active)
        ' A child that does not even start is not started again and again; the next read tries once.
        If stage <> "start" Then Warm()
    End Sub

    Private Shared Async Function Within(work As System.Threading.Tasks.Task, watch As System.Diagnostics.Stopwatch, timeoutMs As Integer) As System.Threading.Tasks.Task(Of Boolean)
        If work.IsCompleted Then Return True
        Dim left As Integer = CInt(System.Math.Max(0L, timeoutMs - watch.ElapsedMilliseconds))
        Return Await System.Threading.Tasks.Task.WhenAny(work, System.Threading.Tasks.Task.Delay(left)).ConfigureAwait(False) Is work
    End Function

    Private Shared Function Exchange(active As Child, operation As Char) As SelectionResult
        Dim input As System.IO.Stream = active.Process.StandardInput.BaseStream
        input.WriteByte(CByte(AscW(operation)))
        input.Flush()
        Dim reader As New System.IO.BinaryReader(active.Process.StandardOutput.BaseStream, System.Text.Encoding.UTF8, True)
        Dim status As Byte = reader.ReadByte()
        Dim editable As Byte = reader.ReadByte()
        Dim length As Integer = reader.ReadInt32()
        If length < 0 OrElse length > MaxReplyBytes Then Throw New System.IO.IOException("reader reply length")
        Dim data As Byte() = reader.ReadBytes(length)
        If data.Length <> length Then Throw New System.IO.EndOfStreamException()
        If status = 2 Then Return Nothing
        If status <> 0 Then
            ClientLog.Write("selection.uia.failed type=" & System.Text.RegularExpressions.Regex.Replace(System.Text.Encoding.UTF8.GetString(data), "[^A-Za-z0-9._+]", ""))
            Return Nothing
        End If
        Return New SelectionResult With {.Method = "uia", .Text = System.Text.Encoding.UTF8.GetString(data),
            .Editable = If(editable = 0, New Boolean?(), New Boolean?(editable = 1))}
    End Function
End Class

' The other side. Runs in the child process only, on its main (STA) thread.
Friend NotInheritable Class SelectionReaderChild
    <System.Runtime.InteropServices.DllImport("kernel32.dll")>
    Private Shared Function SetErrorMode(mode As UInteger) As UInteger
    End Function

    Friend Shared Sub Run(answer As System.Func(Of Char, SelectionResult))
        ' SEM_FAILCRITICALERRORS + SEM_NOGPFAULTERRORBOX: a crash here ends the child at once, without a Windows dialog.
        SetErrorMode(3UI)
        Dim input As System.IO.Stream = System.Console.OpenStandardInput()
        Dim output As System.IO.Stream = System.Console.OpenStandardOutput()
        Using requests As New System.Collections.Concurrent.BlockingCollection(Of Char)()
            ' Own thread: when Ask Inky ends (pipe closed), the child ends too, even in the middle of a hanging call.
            Dim listener As New System.Threading.Thread(Sub()
                                                            Try
                                                                Do
                                                                    Dim value As Integer = input.ReadByte()
                                                                    If value < 0 Then Exit Do
                                                                    requests.Add(ChrW(value))
                                                                Loop
                                                            Catch ex As System.Exception
                                                                System.Diagnostics.Debug.WriteLine(ex.GetType().FullName)
                                                            End Try
                                                            System.Diagnostics.Process.GetCurrentProcess().Kill()
                                                        End Sub) With {.IsBackground = True, .Name = "AskInky.ReaderInput"}
            listener.Start()
            output.WriteByte(CByte(AscW("R"c)))
            output.Flush()
            For Each operation As Char In requests.GetConsumingEnumerable()
                Dim status As Byte = 0
                Dim editable As Byte = 0
                Dim text As String = ""
                Try
                    Dim result As SelectionResult = answer(operation)
                    If result Is Nothing Then
                        status = 2
                    Else
                        text = result.Text
                        If result.Editable.HasValue Then editable = If(result.Editable.Value, CByte(1), CByte(2))
                    End If
                Catch ex As System.Exception
                    status = 1
                    text = ex.GetType().FullName   ' the type only, never a message or text
                End Try
                Dim data As Byte() = System.Text.Encoding.UTF8.GetBytes(text)
                Using buffer As New System.IO.MemoryStream()
                    Using writer As New System.IO.BinaryWriter(buffer, System.Text.Encoding.UTF8, True)
                        writer.Write(status) : writer.Write(editable) : writer.Write(data.Length) : writer.Write(data)
                    End Using
                    buffer.WriteTo(output)
                End Using
                output.Flush()
            Next
        End Using
    End Sub

    ' The real work of the child.
    Friend Shared Function Answer(operation As Char) As SelectionResult
        Select Case operation
            Case "S"c
                Return SelectionService.UiaSelectionFrom(System.Windows.Automation.AutomationElement.FocusedElement)
            Case "K"c
                Dim element As System.Windows.Automation.AutomationElement = System.Windows.Automation.AutomationElement.FocusedElement
                If element Is Nothing Then Return Nothing
                Return New SelectionResult With {.Text = element.Current.ControlType.ProgrammaticName.Replace("ControlType.", "")}
            Case Else
                Return New SelectionResult()
        End Select
    End Function
End Class
