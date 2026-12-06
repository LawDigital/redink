' Part of "Red Ink" (Word and Excel)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: LargePdfQpdf.vb
' Purpose: Read page counts and bookmarks and copy physical page ranges from
'          large PDFs without loading the source into the Office process.
'
' Architecture:
'  - Locate the packaged Windows executable beside the active add-in. Select its
'    architecture from the operating system so 32-bit Office can use a 64-bit worker.
'  - Launch one worker per operation, drain both pipes, bound metadata and
'    temporary output, and stop the worker when the caller cancels.
'  - Copy original page streams and report PDF verification failures to the caller.
' =============================================================================

Option Strict On
Option Explicit On
Option Infer On

Friend NotInheritable Class LargePdfQpdf
    Private ReadOnly executable As System.String
    Private ReadOnly trace As System.Action(Of System.String)
    Private Const MaxMetadataChars As System.Int32 = 4194304

    Friend Sub New(writeLog As System.Action(Of System.String))
        executable = FindExecutable()
        trace = writeLog
    End Sub

    Private Shared Function FindExecutable() As System.String
        Dim assembly = GetType(LargePdfQpdf).Assembly
        Dim architecture = If(System.Environment.Is64BitOperatingSystem, "x64", "x86")
        Dim relative = System.IO.Path.Combine("Resources", "PdfTools", architecture, "qpdf.exe")
        Dim besideAssembly = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(assembly.Location), relative)
        If System.IO.File.Exists(besideAssembly) Then Return besideAssembly

        ' VSTO can shadow-copy the host assembly. CodeBase identifies its original location.
        Dim origin As System.Uri = Nothing
        If System.Uri.TryCreate(assembly.CodeBase, System.UriKind.Absolute, origin) AndAlso origin.IsFile Then
            Dim deployed = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(origin.LocalPath), relative)
            If System.IO.File.Exists(deployed) Then Return deployed
        End If
        Throw New System.IO.FileNotFoundException("The Red Ink add-in installation is missing its bundled PDF engine (" & architecture & "). Repair or redeploy the Word add-in.")
    End Function

    ' Only internal switches, decimal numbers and absolute Windows file paths are passed.
    ' They cannot contain a quote and file arguments never end in a directory separator.
    Private Shared Function QuoteArgument(value As System.String) As System.String
        If value.Contains("""") OrElse value.EndsWith("\", System.StringComparison.Ordinal) Then Throw New System.ArgumentException("Invalid qpdf file argument.")
        Return """" & value & """"
    End Function

    Private Shared Async Function ReadPipeAsync(reader As System.IO.StreamReader, limit As System.Int32) As System.Threading.Tasks.Task(Of System.String)
        Dim buffer(4095) As System.Char
        Dim output As New System.Text.StringBuilder()
        Do
            Dim read = Await reader.ReadAsync(buffer, 0, buffer.Length).ConfigureAwait(False)
            If read = 0 Then Exit Do
            Dim keep = System.Math.Min(read, limit + 1 - output.Length)
            If keep > 0 Then output.Append(buffer, 0, keep)
        Loop
        Return output.ToString()
    End Function

    Friend Async Function RunAsync(args As System.String(), token As System.Threading.CancellationToken,
            Optional boundedOutput As System.String = Nothing, Optional byteLimit As System.Int64 = 0) As System.Threading.Tasks.Task(Of System.String)
        token.ThrowIfCancellationRequested()
        Dim info As New System.Diagnostics.ProcessStartInfo(executable, System.String.Join(" ", args.Select(AddressOf QuoteArgument))) With {
            .UseShellExecute = False, .CreateNoWindow = True, .WorkingDirectory = System.IO.Path.GetDirectoryName(executable),
            .RedirectStandardOutput = True, .RedirectStandardError = True, .StandardOutputEncoding = System.Text.Encoding.UTF8,
            .StandardErrorEncoding = System.Text.Encoding.UTF8}
        Using child As New System.Diagnostics.Process() With {.StartInfo = info}
            Dim finished As New System.Threading.Tasks.TaskCompletionSource(Of System.Boolean)(System.Threading.Tasks.TaskCreationOptions.RunContinuationsAsynchronously)
            child.EnableRaisingEvents = True
            AddHandler child.Exited, Sub(sender, e) finished.TrySetResult(True)
            child.Start()
            Dim stdout = ReadPipeAsync(child.StandardOutput, MaxMetadataChars)
            Dim stderr = ReadPipeAsync(child.StandardError, 4096)
            Dim tooLarge As System.Boolean = False
            Try
                Using registration = token.Register(Sub() finished.TrySetResult(False))
                    If boundedOutput Is Nothing Then
                        Await finished.Task.ConfigureAwait(False)
                    Else
                        Do Until child.HasExited
                            If token.IsCancellationRequested Then Exit Do
                            Dim growing As New System.IO.FileInfo(boundedOutput)
                            If growing.Exists AndAlso growing.Length > byteLimit Then
                                tooLarge = True
                                Exit Do
                            End If
                            Await System.Threading.Tasks.Task.WhenAny(finished.Task, System.Threading.Tasks.Task.Delay(100)).ConfigureAwait(False)
                        Loop
                    End If
                End Using
            Finally
                If Not child.HasExited Then
                    Try
                        child.Kill()
                    Catch ex As System.InvalidOperationException When child.HasExited
                    End Try
                    child.WaitForExit()
                End If
            End Try
            Dim output = Await stdout.ConfigureAwait(False)
            Dim errors = Await stderr.ConfigureAwait(False)
            token.ThrowIfCancellationRequested()
            If tooLarge OrElse (boundedOutput IsNot Nothing AndAlso System.IO.File.Exists(boundedOutput) AndAlso New System.IO.FileInfo(boundedOutput).Length > byteLimit) Then Return Nothing
            If child.ExitCode <> 0 Then
                Dim category As System.String = "pdf_or_io_error"
                For Each term In New System.String() {"invalid password", "permission denied", "no space left", "damaged", "unexpected eof", "warning"}
                    If errors.IndexOf(term, System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                        category = term
                        Exit For
                    End If
                Next
                trace("qpdf exit=" & child.ExitCode.ToString() & " operation=" & args(0) & " detail=" & category)
                Throw New System.IO.InvalidDataException("qpdf could not verify this operation (exit " & child.ExitCode.ToString() & "). " & errors.Trim())
            End If
            If output.Length > MaxMetadataChars Then Throw New System.IO.InvalidDataException("PDF bookmark metadata exceeds the review limit.")
            Return output.Trim()
        End Using
    End Function

    Friend Async Function CountAsync(path As System.String, token As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of System.Int32)
        Dim value = Await RunAsync({"--show-npages", path}, token).ConfigureAwait(False)
        Dim pages As System.Int32
        If Not System.Int32.TryParse(value, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, pages) OrElse pages < 1 Then
            Throw New System.IO.InvalidDataException("qpdf returned an invalid page count.")
        End If
        Return pages
    End Function

    Friend Async Function VerifyPagesAsync(path As System.String, expected As System.Int32, token As System.Threading.CancellationToken) As System.Threading.Tasks.Task
        Dim result = Await RunAsync({"--check", "--show-npages", path}, token).ConfigureAwait(False)
        Dim counts = result.Split({Microsoft.VisualBasic.ChrW(10)}, System.StringSplitOptions.RemoveEmptyEntries).
            Select(Function(line) line.Trim()).Where(Function(line) System.Text.RegularExpressions.Regex.IsMatch(line, "\A[0-9]+\z")).ToArray()
        If counts.Length <> 1 OrElse counts(0) <> expected.ToString(System.Globalization.CultureInfo.InvariantCulture) Then
            Throw New System.IO.InvalidDataException("The verified exhibit page count differs from the approved range.")
        End If
    End Function

    Friend Async Function CopyPagesAsync(source As System.String, first As System.Int32, last As System.Int32, target As System.String,
            token As System.Threading.CancellationToken, Optional byteLimit As System.Int64 = 0) As System.Threading.Tasks.Task(Of System.Boolean)
        Dim interval = first.ToString(System.Globalization.CultureInfo.InvariantCulture) & "-" & last.ToString(System.Globalization.CultureInfo.InvariantCulture)
        Dim output = Await RunAsync({"--empty", "--stream-data=preserve", "--pages", source, interval, "--", target},
            token, If(byteLimit > 0, target, Nothing), byteLimit).ConfigureAwait(False)
        Return output IsNot Nothing
    End Function
End Class
