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
' F = identity of the focused element only, E = leave the line breaks at the end out of the selection, N = fingerprint of the neighbours of the selection,
' L = its position, V = what the target holds after a paste, P = ping). Reply: status byte,
' editable byte (0 unknown, 1 yes, 2 no), structure byte (1 = in a document, 2 = really nothing selected, 4 = a cell, 8 = selection reaches the end, 16 = nothing beside the selection), then twice Int32 length + UTF-8: identity of the focused element, text.
' 2.1.28 (P44-P001): the identity tells two fields apart that share one window handle (e.g. in a web page).
Friend NotInheritable Class SelectionReader
    Friend Const Argument As String = "--selection-reader"
    Private Const MaxReplyBytes As Integer = 8000000   ' 2,000,000 characters, at most 3 bytes per UTF-16 unit, plus reserve
    Private Const MaxIdBytes As Integer = 4096
    Private Shared notReady As Integer                 ' misses in a row of a child that never said "R"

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
            ' 2.1.28 (W1040 round 3, S4-2): give the handles back. A read that is still running then ends with an exception,
            ' which RequestAsync already takes as "ended".
            target.Process.Dispose()
        End SyncLock
    End Sub

    ' One request with one deadline for everything. Nothing = no result (crash, time limit, no child, nothing focused).
    Friend Shared Async Function RequestAsync(operation As Char, timeoutMs As Integer) As System.Threading.Tasks.Task(Of SelectionResult)
        Dim watch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
        If Not Await gate.WaitAsync(timeoutMs).ConfigureAwait(False) Then Return NoAnswer(operation, "busy")
        Try
            Dim active As Child = Await System.Threading.Tasks.Task.Run(Function() EnsureChild()).ConfigureAwait(False)
            If active Is Nothing Then Return NoAnswer(operation, "no-process")
            ' Still starting at the deadline: this read has no result, but the child is kept for the next one. 2.1.28 (W1040
            ' round 3, S4-1): a second miss in a row = it hangs while starting; end it and start a new one.
            If Not Await Within(active.Ready, watch, timeoutMs).ConfigureAwait(False) Then
                notReady += 1
                ClientLog.Write("selection.reader.not-ready")
                If notReady >= 2 Then
                    notReady = 0
                    Discard(active)
                    Warm()
                End If
                Return Nothing
            End If
            notReady = 0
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
                Dim reply As SelectionResult = Await work.ConfigureAwait(False)
                Return If(reply, NoAnswer(operation, "nothing-focused-or-error"))
            Catch ex As System.Exception When TypeOf ex Is System.IO.IOException OrElse TypeOf ex Is System.ObjectDisposedException OrElse TypeOf ex Is System.InvalidOperationException
                Ended(active, "read")
                Return Nothing
            End Try
        Finally
            gate.Release()
        End Try
    End Function

    ' 2.1.34: no way without a line in the log. K and F are asked again and again (dictation, waiting for the focus): not logged.
    Private Shared Function NoAnswer(operation As Char, why As String) As SelectionResult
        If operation <> "K"c AndAlso operation <> "F"c Then ClientLog.Write("selection.reader.no-answer op=" & operation & " why=" & why)
        Return Nothing
    End Function

    ' W1040 round 5, D1: on a busy computer one short read can miss its time; one more try with twice the time. For the
    ' dictation thread only (it waits here).
    Friend Shared Function ReadTwice(operation As Char, Optional ask As System.Func(Of Char, Integer, SelectionResult) = Nothing) As SelectionResult
        If ask Is Nothing Then ask = Function(o, ms) System.Threading.Tasks.Task.Run(Function() RequestAsync(o, ms)).GetAwaiter().GetResult()
        Return If(ask(operation, 400), ask(operation, 800))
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
        Dim document As Byte = reader.ReadByte()
        Dim id As Byte() = ReadBlock(reader, MaxIdBytes)
        Dim data As Byte() = ReadBlock(reader, MaxReplyBytes)
        If status = 2 Then Return Nothing
        If status <> 0 Then
            ClientLog.Write("selection.uia.failed type=" & System.Text.RegularExpressions.Regex.Replace(System.Text.Encoding.UTF8.GetString(data), "[^A-Za-z0-9._+]", ""))
            Return Nothing
        End If
        Return New SelectionResult With {.Method = "uia", .Text = System.Text.Encoding.UTF8.GetString(data),
            .ElementId = System.Text.Encoding.UTF8.GetString(id), .InDocument = (document And 1) <> 0,
            .NothingSelected = (document And 2) <> 0, .InCell = (document And 4) <> 0, .AtEnd = (document And 8) <> 0, .Alone = (document And 16) <> 0,
            .Editable = If(editable = 0, New Boolean?(), New Boolean?(editable = 1))}
    End Function

    Private Shared Function ReadBlock(reader As System.IO.BinaryReader, limit As Integer) As Byte()
        Dim length As Integer = reader.ReadInt32()
        If length < 0 OrElse length > limit Then Throw New System.IO.IOException("reader reply length")
        Dim data As Byte() = reader.ReadBytes(length)
        If data.Length <> length Then Throw New System.IO.EndOfStreamException()
        Return data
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
                Dim document As Byte = 0
                Dim id As String = ""
                Dim text As String = ""
                Try
                    Dim result As SelectionResult = answer(operation)
                    If result Is Nothing Then
                        status = 2
                    Else
                        text = result.Text
                        id = If(result.ElementId.Length > 1000, "", result.ElementId)
                        document = CByte(If(result.InDocument, 1, 0) + If(result.NothingSelected, 2, 0) + If(result.InCell, 4, 0) + If(result.AtEnd, 8, 0) + If(result.Alone, 16, 0))
                        If result.Editable.HasValue Then editable = If(result.Editable.Value, CByte(1), CByte(2))
                    End If
                Catch ex As System.Exception
                    status = 1
                    text = ex.GetType().FullName   ' the type only, never a message or text
                End Try
                Dim data As Byte() = System.Text.Encoding.UTF8.GetBytes(text)
                Dim idData As Byte() = System.Text.Encoding.UTF8.GetBytes(id)
                Using buffer As New System.IO.MemoryStream()
                    Using writer As New System.IO.BinaryWriter(buffer, System.Text.Encoding.UTF8, True)
                        writer.Write(status) : writer.Write(editable) : writer.Write(document)
                        writer.Write(idData.Length) : writer.Write(idData)
                        writer.Write(data.Length) : writer.Write(data)
                    End Using
                    buffer.WriteTo(output)
                End Using
                output.Flush()
                ' 2.1.28 (W1040 round 4, S3-2): release the elements and text ranges of the other program now, not at some
                ' later clean-up. The answer is already out, so nobody waits for it.
                System.GC.Collect()
                System.GC.WaitForPendingFinalizers()
            Next
        End Using
    End Sub

    ' The real work of the child.
    Friend Shared Function Answer(operation As Char) As SelectionResult
        If operation <> "S"c AndAlso operation <> "K"c AndAlso operation <> "F"c AndAlso operation <> "N"c AndAlso operation <> "L"c AndAlso operation <> "H"c AndAlso operation <> "V"c AndAlso operation <> "E"c Then Return New SelectionResult()
        Dim automation As IUiAutomation = UiaCom.Create()
        Return AnswerFor(operation, automation, automation.GetFocusedElement())
    End Function

    Friend Shared Function AnswerFor(operation As Char, automation As IUiAutomation, element As IUiaElement) As SelectionResult
        If element Is Nothing Then Return Nothing
        If operation = "S"c Then Return SelectionService.UiaSelectionFrom(automation, element)
        If operation = "F"c Then Return New SelectionResult With {.ElementId = UiaCom.IdOf(element)}
        If operation = "E"c Then Return New SelectionResult With {.Text = UiaCom.LeaveLastBreaks(element)}
        If operation = "V"c Then Return New SelectionResult With {.ElementId = UiaCom.IdOf(element), .Text = UiaCom.HeldText(element)}
        If operation = "L"c Then Return New SelectionResult With {.Text = UiaCom.PositionOf(element)}
        If operation = "H"c Then Return New SelectionResult With {.Text = If(UiaCom.ShowsMark(automation, element), "1", "0")}
        If operation = "N"c Then
            Dim atEnd As Boolean = False, alone As Boolean = False
            Dim place As String = UiaCom.PlaceOf(element, atEnd, alone)
            Return New SelectionResult With {.Text = place, .AtEnd = atEnd, .Alone = alone}
        End If
        ' LineBreakKindFor only asks whether it is a document.
        Return New SelectionResult With {.Text = If(element.GetCurrentControlType() = UiaCom.DocumentControlTypeId, "Document", "Other")}
    End Function
End Class
