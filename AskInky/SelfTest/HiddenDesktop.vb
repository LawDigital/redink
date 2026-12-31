' Part of "Red Ink" (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
' 2.1.27 W1040 (BUG-18406): reads a real text provider of ANOTHER process (WPF RichTextBox) through the real reader code.
' Everything runs on a private desktop object without display and input: nothing is visible, the person's desktop and
' focus are never touched. The managed layer (2.1.26 and older) crashes here every time.
Imports AskInky

Friend Module HiddenDesktop
    Private Const Sample As String = "Größe W1040 €"

    <System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential, CharSet:=System.Runtime.InteropServices.CharSet.Unicode)>
    Private Structure STARTUPINFO
        Public cb As Integer
        Public reserved, desktop, title As String
        Public x, y, xs, ys, xc, yc, fill, flags As Integer
        Public show, cb2 As Short
        Public r2, i, o, e As System.IntPtr
    End Structure
    <System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)>
    Private Structure PROCESS_INFORMATION
        Public process, thread As System.IntPtr
        Public pid, tid As Integer
    End Structure
    <System.Runtime.InteropServices.DllImport("user32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode, SetLastError:=True)>
    Private Function CreateDesktopW(name As String, device As System.IntPtr, mode As System.IntPtr, flags As Integer, access As UInteger, security As System.IntPtr) As System.IntPtr
    End Function
    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function CloseDesktop(handle As System.IntPtr) As Boolean
    End Function
    <System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode, SetLastError:=True)>
    Private Function CreateProcessW(app As String, command As System.Text.StringBuilder, pa As System.IntPtr, ta As System.IntPtr, inherit As Boolean, flags As UInteger, env As System.IntPtr, folder As String, ByRef si As STARTUPINFO, ByRef pi As PROCESS_INFORMATION) As Boolean
    End Function

    Friend Function Launch() As Integer
        Dim name As String = "W1040-" & System.Environment.ProcessId
        Dim desktop As System.IntPtr = CreateDesktopW(name, System.IntPtr.Zero, System.IntPtr.Zero, 0, &H10000000UI, System.IntPtr.Zero)
        If desktop = System.IntPtr.Zero Then Return 90
        Try
            Dim si As New STARTUPINFO With {.desktop = name}
            si.cb = System.Runtime.InteropServices.Marshal.SizeOf(si)
            Dim pi As PROCESS_INFORMATION
            Dim exe As String = System.Environment.ProcessPath
            If Not CreateProcessW(exe, New System.Text.StringBuilder("""" & exe & """ --uia-hidden"), System.IntPtr.Zero, System.IntPtr.Zero, False, &H8000000UI, System.IntPtr.Zero, Nothing, si, pi) Then Return 91
            Using p As System.Diagnostics.Process = System.Diagnostics.Process.GetProcessById(pi.pid)
                Dim keep As System.IntPtr = p.Handle   ' opened before the end, so the exit code stays readable
                If Not p.WaitForExit(600000) Then      ' some 35 readings of a long text, one after the other; 60 s was not enough on a full computer
                    p.Kill(True)
                    Return 92
                End If
                Return p.ExitCode
            End Using
        Finally
            CloseDesktop(desktop)
        End Try
    End Function

    ' On the private desktop: a server process with the text, then the real SelectionReader with its own child.
    Friend Function RunInside() As Integer
        Dim info As New System.Diagnostics.ProcessStartInfo(System.Environment.ProcessPath, "--uia-server") With {.UseShellExecute = False, .CreateNoWindow = True, .RedirectStandardOutput = True}
        Using server As System.Diagnostics.Process = System.Diagnostics.Process.Start(info)
            Try
                Dim window As String = server.StandardOutput.ReadLine()
                If String.IsNullOrEmpty(window) Then Return 10
                SelectionReader.StartCommand = Function()
                                                   Dim child As New System.Diagnostics.ProcessStartInfo(System.Environment.ProcessPath, "--reader-child real")
                                                   child.Environment("ASKINKY_TEST_WINDOW") = window
                                                   Return child
                                               End Function
                Dim process As Integer = 0
                For round As Integer = 1 To 20
                    Dim r As SelectionResult = SelectionReader.RequestAsync("S"c, 120000).GetAwaiter().GetResult()
                    If r Is Nothing Then Return 11
                    If Not r.Text.Contains(Sample) OrElse r.Text.Length < 100000 Then Return 12
                    If r.Method <> "uia" Then Return 13
                    If process <> 0 AndAlso SelectionReader.CurrentProcessId <> process Then Return 14
                    process = SelectionReader.CurrentProcessId
                Next
                ' 2.1.28 (P44-P001): the identity of a field stays, another field of the same window has another one
                Dim read As SelectionResult = SelectionReader.RequestAsync("S"c, 120000).GetAwaiter().GetResult()
                Dim first As SelectionResult = SelectionReader.RequestAsync("F"c, 120000).GetAwaiter().GetResult()
                Dim second As SelectionResult = SelectionReader.RequestAsync("2"c, 120000).GetAwaiter().GetResult()
                If read Is Nothing OrElse first Is Nothing OrElse second Is Nothing Then Return 15
                If read.ElementId.Length = 0 OrElse read.ElementId <> first.ElementId OrElse first.Text.Length > 0 Then Return 16
                If second.ElementId.Length = 0 OrElse second.ElementId = first.ElementId Then Return 17
                If Not read.InDocument Then Return 18        ' a WPF RichTextBox says "document"
                If second.InDocument Then Return 19           ' the plain TextBox next to it does not
                ' W1040 round 5 through the real interface: place, nothing selected, handle-only window
                If read.NothingSelected OrElse read.InCell OrElse read.Text.Length = 0 Then Return 20
                Dim places As New System.Collections.Generic.List(Of String)()
                For Each operation As Char In {"3"c, "4"c, "3"c, "5"c}      ' first "same", second "same", first again, cursor only
                    Dim place As SelectionResult = SelectionReader.RequestAsync(operation, 120000).GetAwaiter().GetResult()
                    If place Is Nothing Then Return 21
                    If place.Text.Length <> 64 Then Return 22
                    If place.NothingSelected <> (operation = "5"c) Then Return 23
                    If operation <> "5"c AndAlso place.ElementId <> "same" Then Return 24
                    places.Add(place.Text)
                Next
                If places(0) = places(1) OrElse places(0) <> places(2) Then Return 25
                Dim bare As SelectionResult = SelectionReader.RequestAsync("6"c, 120000).GetAwaiter().GetResult()
                If bare Is Nothing Then Return 26
                If bare.ElementId.Length > 0 Then Return 27
                Dim shorter As SelectionResult = SelectionReader.RequestAsync("7"c, 120000).GetAwaiter().GetResult()
                If shorter Is Nothing Then Return 28
                If shorter.Text <> "done|first line" Then Return 29
                ' 2.1.30 (check round 8, E3): the position through the real interface
                Dim positions As SelectionResult = SelectionReader.RequestAsync("8"c, 120000).GetAwaiter().GetResult()
                If positions Is Nothing Then Return 30
                If positions.Text <> "0|12|5" Then Return 31
                Dim held As SelectionResult = SelectionReader.RequestAsync("9"c, 120000).GetAwaiter().GetResult()
                If held Is Nothing Then Return 32
                If held.Text <> "[][same ]" Then Return 33          ' something marked = nothing; cursor behind "same "
                ' 2.1.34: everything marked = nothing beside it; one of two words = not
                Dim whole As SelectionResult = SelectionReader.RequestAsync("N"c, 120000).GetAwaiter().GetResult()
                If whole Is Nothing Then Return 34
                If whole.Text.Length <> 64 OrElse Not whole.Alone Then Return 35
                Dim part As SelectionResult = SelectionReader.RequestAsync("3"c, 120000).GetAwaiter().GetResult()
                If part Is Nothing OrElse part.Alone Then Return 36
                ' 2.1.43 (W1091): a field that shows its marked text, and one that lies behind another element
                Dim seen As SelectionResult = SelectionReader.RequestAsync("A"c, 120000).GetAwaiter().GetResult()
                Dim behind As SelectionResult = SelectionReader.RequestAsync("B"c, 120000).GetAwaiter().GetResult()
                If seen Is Nothing OrElse behind Is Nothing Then Return 37
                If seen.Text <> "1" Then Return 38
                If behind.Text <> "0" Then Return 39
                Return 0
            Finally
                SelectionReader.Stop()
                server.Kill()
            End Try
        End Using
    End Function

    Friend Function AnswerFromWindow(operation As Char) As SelectionResult
        Dim automation As IUiAutomation = UiaCom.Create()
        Dim walker As IUiaTreeWalker = automation.GetControlViewWalker()
        Dim element As IUiaElement = automation.ElementFromHandle(New System.IntPtr(Long.Parse(System.Environment.GetEnvironmentVariable("ASKINKY_TEST_WINDOW"))))
        Dim found As IUiaElement = FindText(walker, element, 0)
        If operation = "6"c Then Return New SelectionResult With {.ElementId = UiaCom.IdOf(element)}      ' the bare window
        If operation = "7"c Then
            For i As Integer = 1 To 5
                found = walker.GetNextSiblingElement(found)
            Next
            Dim done As SelectionResult = SelectionReaderChild.AnswerFor("E"c, automation, found)
            Return New SelectionResult With {.Text = done.Text & "|" & SelectionReaderChild.AnswerFor("S"c, automation, found).Text}
        End If
        If operation = "A"c OrElse operation = "B"c Then
            For i As Integer = 1 To If(operation = "A"c, 6, 7)
                found = walker.GetNextSiblingElement(found)
            Next
            Return SelectionReaderChild.AnswerFor("H"c, automation, found)
        End If
        If operation = "9"c Then
            found = walker.GetNextSiblingElement(walker.GetNextSiblingElement(found))
            Dim marked As String = SelectionReaderChild.AnswerFor("V"c, automation, found).Text
            found = walker.GetNextSiblingElement(walker.GetNextSiblingElement(found))
            Return New SelectionResult With {.Text = "[" & marked & "][" & SelectionReaderChild.AnswerFor("V"c, automation, found).Text & "]"}
        End If
        If operation = "8"c Then
            Dim told As New System.Collections.Generic.List(Of String)()
            found = walker.GetNextSiblingElement(found)
            For i As Integer = 1 To 3
                found = walker.GetNextSiblingElement(found)
                told.Add(SelectionReaderChild.AnswerFor("L"c, automation, found).Text)
            Next
            Return New SelectionResult With {.Text = String.Join("|", told)}
        End If
        If operation >= "3"c AndAlso operation <= "5"c Then
            For i As Integer = 1 To AscW(operation) - AscW("1"c)
                found = walker.GetNextSiblingElement(found)
            Next
            Dim answer As SelectionResult = SelectionReaderChild.AnswerFor("S"c, automation, found)
            Dim alone As Boolean = False
            Return New SelectionResult With {.Text = UiaCom.PlaceOf(found, , alone), .Alone = alone, .NothingSelected = answer.NothingSelected, .ElementId = answer.Text}
        End If
        If operation = "2"c Then
            found = walker.GetNextSiblingElement(found)
            Return New SelectionResult With {.ElementId = UiaCom.IdOf(found), .InDocument = UiaCom.InDocument(automation, found)}
        End If
        Return SelectionReaderChild.AnswerFor(operation, automation, found)
    End Function

    Private Function FindText(walker As IUiaTreeWalker, element As IUiaElement, depth As Integer) As IUiaElement
        If element Is Nothing OrElse depth > 10 Then Return Nothing
        If element.GetCurrentPattern(UiaCom.TextPatternId) IsNot Nothing Then Return element
        Dim child As IUiaElement = walker.GetFirstChildElement(element)
        While child IsNot Nothing
            Dim found As IUiaElement = FindText(walker, child, depth + 1)
            If found IsNot Nothing Then Return found
            child = walker.GetNextSiblingElement(child)
        End While
        Return Nothing
    End Function

    Friend Function RunServer() As Integer
        Dim box As New System.Windows.Controls.RichTextBox()
        box.Document = New System.Windows.Documents.FlowDocument(New System.Windows.Documents.Paragraph(New System.Windows.Documents.Run(Sample & New String("x"c, 100000))))
        Dim panel As New System.Windows.Controls.StackPanel()
        panel.Children.Add(box)
        panel.Children.Add(New System.Windows.Controls.TextBox With {.Text = "second"})
        For Each part In {(0, 4), (12, 4), (5, 0)}          ' the first "same", the second one, only the cursor
            Dim field As New System.Windows.Controls.TextBox With {.Text = "same middle same"}
            field.Select(part.Item1, part.Item2)
            panel.Children.Add(field)
        Next
        Dim twoLines As New System.Windows.Controls.TextBox With {.AcceptsReturn = True, .Text = "first line" & vbCrLf & "second line"}
        twoLines.Select(0, 12)
        panel.Children.Add(twoLines)
        box.Height = 60                                     ' the fields below stay inside the window
        For Each covered In {False, True}
            Dim field As New System.Windows.Controls.TextBox With {.Text = "same middle same"}
            field.Select(0, 4)
            Dim place As New System.Windows.Controls.Grid()
            place.Children.Add(field)
            If covered Then place.Children.Add(New System.Windows.Controls.Button With {.Content = "in front"})
            panel.Children.Add(place)
        Next
        Dim window As New System.Windows.Window With {.Content = panel, .Width = 400, .Height = 400}
        AddHandler window.Loaded, Sub()
                                      box.SelectAll()
                                      System.Console.WriteLine(New System.Windows.Interop.WindowInteropHelper(window).Handle.ToInt64())
                                      System.Console.Out.Flush()
                                  End Sub
        Return New System.Windows.Application().Run(window)
    End Function
End Module