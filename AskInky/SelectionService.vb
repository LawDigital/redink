' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: SelectionService.vb
' Purpose: Robust capture of the selected text in the foreground application, and optional paste-back.
' Architecture: Windows native host with embedded Office Web-based interface.
' Notes: Red Ink License and Ask Inky third-party attributions are embedded in LICENSE.txt.
' =============================================================================
' Part of Red Ink (AskInky). P18 W367 (DARO UID 550): a chain instead of one blind Ctrl+C.
'  1. UI Automation TextPattern selection of the focused element (no clipboard involved).
'  2. Classic Win32 edit controls: EM_GETSEL + WM_GETTEXT (no clipboard involved).
'  3. Clipboard: byte snapshot, SendInput Ctrl+C, adaptive wait up to 2.5 s, one Ctrl+Insert retry,
'     restore only when nobody else changed the clipboard meanwhile.
'  4. Otherwise a named reason (no selection / elevated target / copying blocked) for the user.
' Only the method and the reason are logged, never the text.
Public NotInheritable Class SelectionResult
    Public Property Text As String = ""
    Public Property Method As String = ""
    Public Property Reason As String = ""
    Public Property SourceWindow As System.IntPtr
    Public Property ProcessName As String = ""
    ' True = the source element is known editable, False = known read-only, Nothing = unknown.
    Public Property Editable As Boolean?
    ' 2.1.28 (P44-P001): where the text came from. Field = window + focused control (DictationKeys.FieldNow); ElementId =
    ' identity of the focused element ("" = the program gave none); InDocument = the element is part of a document.
    Public Property Field As String = ""
    Public Property ElementId As String = ""
    Public Property InDocument As Boolean
    ' W1040 round 5. NothingSelected = the program said through UI Automation that nothing is selected; InCell = a cell of a grid
    ' has the focus; Place = where the program itself says the marked text is: neighbours, position, length ("" = unknown).
    ' Alone = the place cannot tell two identical places apart: nothing beside the marked text, or (2.1.43) see DoubtPlaceAsync.
    Public Property NothingSelected As Boolean
    Public Property InCell As Boolean
    Public Property Place As String = ""
    ' 2.1.29: line breaks at the end of the selection as UI Automation tells them (Word leaves the last paragraph mark out of the
    ' copied text); AtEnd = the selection reaches the end of the field.
    Public Property LastBreaks As Integer
    Public Property AtEnd As Boolean
    ' 2.1.34: Alone = nothing beside the marked text. Watch = the proof that nobody can have marked another place since the reading,
    ' Nothing = there is none; Visited = somebody can have, or the proof is missing (SourceWatch.vb). InputsBefore: LastInput.LookAll before the check.
    Public Property Alone As Boolean
    Friend Property Watch As FrontChain
    Public Property Visited As Boolean
    Friend Property InputsBefore As Integer
    ' What the program itself showed at this reading: the marked text, in a cell its content ("" = not told). Only for the comparison before the paste.
    Friend Property ToldText As String = ""
End Class

' What "Ersetzen" did (decision: ReplaceRule.vb). Changed / Blocked: nothing was replaced and the answer is on the clipboard.
' Cells: the same, because only one line for one cell is written. Unproven: the same, because the place of the marked text could
' not be read again. Visited: the same, because nothing stands beside the marked text and it is not proven that the person was not in the source again. Asked: the program answered the paste command with a window of its own. Unconfirmed: the command was sent, but
' the new text could not be read in the target. Failed: nothing was replaced and the answer is not on the clipboard.
Public Enum PasteOutcome
    Replaced
    Asked
    Unconfirmed
    Changed
    Unproven
    Visited
    Cells
    Blocked
    Failed
End Enum

Public NotInheritable Class SelectionService
    Public Const ReasonNone As String = "none"
    Public Const ReasonElevated As String = "elevated"
    Public Const ReasonCopyBlocked As String = "copyBlocked"
    Public Const ReasonForeground As String = "foregroundChanged"
    Private Const MaxChars As Integer = 2000000

    Public Shared Async Function CaptureAsync(expectedWindow As System.IntPtr) As System.Threading.Tasks.Task(Of SelectionResult)
        Dim result As New SelectionResult With {.SourceWindow = expectedWindow}
        Dim processId As UInteger
        Native.GetWindowThreadProcessId(expectedWindow, processId)
        result.ProcessName = SafeProcessName(processId)
        ' A registered shortcut can fire while Ctrl/Shift/Alt are still held.
        For attempt As Integer = 0 To 39
            If expectedWindow = System.IntPtr.Zero OrElse Native.GetForegroundWindow() <> expectedWindow Then
                result.Reason = ReasonForeground
                Log(result)
                Return result
            End If
            If Not ModifiersDown() Then Exit For
            Await System.Threading.Tasks.Task.Delay(50)
        Next
        Await LastInput.QuietAsync(80, 400)                        ' the keys of the shortcut are let go
        SourceWatch.Begin(result)                                  ' from here on nobody may use a key or a mouse button in the source
        Await ReadSelectionAsync(expectedWindow, processId, result)
        Await DoubtPlaceAsync(result)
        Log(result)
        Return result
    End Function

    ' 2.1.43 (W1091): two identical places. The place alone decides later only when its position is known and the field itself shows the marked
    ' text (UiaCom.ShowsMark). Otherwise "Ersetzen" needs the same proof as a text with nothing beside it: nobody was in the source meanwhile.
    ' The classic edit control tells its true positions itself.
    Private Shared Async Function DoubtPlaceAsync(result As SelectionResult) As System.Threading.Tasks.Task
        If result.InCell OrElse result.Alone OrElse result.Place.Length = 0 OrElse result.Method = "win32edit" Then Return
        Dim shown As SelectionResult = Nothing
        If ReplaceRule.KnowsPosition(result.Place) Then shown = Await SelectionReader.RequestAsync("H"c, 700)
        result.Alone = shown Is Nothing OrElse shown.Text <> "1"
        If result.Alone Then ClientLog.Write("selection.position in-doubt shown=" & If(shown Is Nothing, "-", shown.Text))
    End Function

    ' Reads the selection of the window in front into result. The capture and the check before "Ersetzen" both use this
    ' one way, so that the two readings can be compared (2.1.28, P44-P001).
    Private Shared Async Function ReadSelectionAsync(window As System.IntPtr, processId As UInteger, result As SelectionResult, Optional again As Boolean = False) As System.Threading.Tasks.Task
        result.Field = DictationKeys.FieldNow()
        ' 1. UI Automation (bounded: a hung target must never block Ask Inky).
        Dim uiaText As String = Await ProgramTellsAsync(result, 1500)
        ' 2.1.28 (W1040 round 3, S3-2): the person changed the window during the read -> it may be the text of the other one.
        If Native.GetForegroundWindow() <> window Then
            result.ElementId = "" : result.Reason = ReasonForeground
            Return
        End If
        ' 2.1.28 (W1040 round 4): in a document (Word, PDF, web page, mail) the copy command of the program gives the better
        ' text (tables, numbering, right-to-left). UI Automation text only when copying gives nothing. In a cell only the copy
        ' command tells how many cells are marked.
        If uiaText.Length > 0 AndAlso Not result.InDocument AndAlso Not result.InCell Then
            result.Text = uiaText : result.Method = "uia"
            Return
        End If

        ' 2. Classic Win32 edit control.
        If uiaText.Length = 0 Then
            Try
                Dim place As String = "", alone As Boolean = False
                Dim edit As String = Win32EditSelection(window, place, alone)
                If Not String.IsNullOrEmpty(edit) Then
                    result.Place = place : result.Alone = alone : result.NothingSelected = False      ' the control itself tells text and place
                    result.Text = Limit(edit) : result.Method = "win32edit" : result.Editable = True : result.ToldText = edit
                    Return
                End If
            Catch ex As System.Exception
                ClientLog.Write("selection.win32edit.failed", ex)
            End Try
        End If

        If again AndAlso Not MayCopyAgain(result) Then
            result.Reason = ReasonNone
            Return
        End If

        ' 3. Clipboard with snapshot and adaptive wait. Synthetic input into an elevated window is silently dropped by
        ' Windows (UIPI).
        Dim reason As String
        If IsElevated(processId) AndAlso Not IsElevated(CUInt(System.Environment.ProcessId)) Then
            reason = ReasonElevated
        ElseIf Native.GetForegroundWindow() <> window OrElse ModifiersDown() Then
            reason = ReasonForeground
        Else
            Dim copied As CopyOutcome = Await ClipboardCopyAsync(window)
            If copied.Text.Length > 0 Then
                result.Text = Limit(copied.Text) : result.Method = "clipboard"
                If uiaText.Length = 0 AndAlso Not result.NothingSelected AndAlso Not result.InCell Then Await AskAgainAsync(window, result)
                Return
            End If
            reason = If(copied.ClipboardChanged, ReasonCopyBlocked, ReasonNone)
        End If
        If uiaText.Length > 0 Then
            result.Text = uiaText : result.Method = "uia"
        Else
            result.Reason = reason
        End If
    End Function

    ' What the program itself tells about the marked text, through the reader process. Returns the text, "" = none told.
    Private Shared Async Function ProgramTellsAsync(result As SelectionResult, limitMs As Integer) As System.Threading.Tasks.Task(Of String)
        Dim uiaText As String = ""
        Try
            ' 2.1.26 W1040 (BUG-18405): in a separate process, because a crash in there cannot be caught.
            Dim uia As SelectionResult = Await SelectionReader.RequestAsync("S"c, limitMs)
            If uia IsNot Nothing Then
                result.Editable = uia.Editable : result.ElementId = uia.ElementId : result.InDocument = uia.InDocument
                result.NothingSelected = uia.NothingSelected : result.InCell = uia.InCell
                uiaText = CleanUiaText(uia.Text)
                result.ToldText = uiaText
                result.LastBreaks = ReplaceRule.BreaksAtEnd(uiaText)
                If uiaText.Length = 0 Then
                    ClientLog.Write("selection.told none nothing-marked=" & If(uia.NothingSelected, "1", "0") & " cell=" & If(uia.InCell, "1", "0") & " identity=" & If(uia.ElementId.Length > 0, "1", "0"))
                Else
                    Dim around As SelectionResult = Nothing
                    For attempt As Integer = 1 To 2                ' no answer (busy program): once more
                        around = Await SelectionReader.RequestAsync("N"c, 500)
                        If around IsNot Nothing Then Exit For
                    Next
                    If around IsNot Nothing AndAlso around.Text.Length > 0 Then
                        ' 2.1.30 (check round 8, E3): the position tells identical blocks apart. Not told in time (very long text)
                        ' = "": the neighbours decide, and a position that is known in only one reading is not the same place.
                        Dim watch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
                        Dim before As SelectionResult = Await SelectionReader.RequestAsync("L"c, 1000)
                        result.Place = UiaCom.PlaceText(around.Text, If(before Is Nothing, "", before.Text), uia.Text.Length)
                        result.AtEnd = around.AtEnd : result.Alone = around.Alone
                        ClientLog.Write("selection.position known=" & If(before IsNot Nothing AndAlso before.Text.Length > 0, "1", "0") & " alone=" & If(around.Alone, "1", "0") &
                                        " ms=" & watch.ElapsedMilliseconds.ToString(System.Globalization.CultureInfo.InvariantCulture))
                    Else
                        ClientLog.Write("selection.position missing answer=" & If(around Is Nothing, "0", "1"))
                    End If
                End If
            End If
        Catch ex As System.Exception
            ClientLog.Write("selection.uia.failed", ex)
        End Try
        Return uiaText
    End Function

    ' 2.1.34 (series of 10 on 26.12.2026): the copy command gave a text, so something is marked, but the program had not told any and
    ' had not said "nothing marked" either. A browser answers its first contact before it knows its own page. It is asked again
    ' for a short time; what it says then counts, also "nothing marked".
    Private Shared Async Function AskAgainAsync(window As System.IntPtr, result As SelectionResult) As System.Threading.Tasks.Task
        Dim watch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
        Dim tries As Integer = 0
        Do
            tries += 1
            Dim later As New SelectionResult()
            Dim told As String = Await ProgramTellsAsync(later, 500)
            If Native.GetForegroundWindow() <> window Then Exit Do
            If told.Length > 0 OrElse later.NothingSelected OrElse later.InCell Then
                result.Field = DictationKeys.FieldNow()
                result.Editable = later.Editable : result.ElementId = later.ElementId : result.InDocument = later.InDocument
                result.NothingSelected = later.NothingSelected : result.InCell = later.InCell
                result.Place = later.Place : result.LastBreaks = later.LastBreaks : result.AtEnd = later.AtEnd : result.Alone = later.Alone : result.ToldText = later.ToldText
                Exit Do
            End If
            Await System.Threading.Tasks.Task.Delay(150)
        Loop While watch.ElapsedMilliseconds < 800
        ClientLog.Write("selection.asked-again tries=" & tries.ToString(System.Globalization.CultureInfo.InvariantCulture) & " place=" & If(result.Place.Length > 0, "1", "0") &
                        " ms=" & watch.ElapsedMilliseconds.ToString(System.Globalization.CultureInfo.InvariantCulture))
    End Function

    ' W1040 round 5, R4: with nothing selected, Ctrl+C is a command of its own in some programs (a console stops the running
    ' program). So "Ersetzen" does not send it when the program says that nothing is selected. A marked cell is not marked text.
    Friend Shared Function MayCopyAgain(now As SelectionResult) As Boolean
        Return now.InCell OrElse Not now.NothingSelected
    End Function

    ' 2.1.28 (W1040 round 4, S3-1): control characters of rich text as they come from UI Automation. A single CR or VT is a
    ' line break, BEL the end of a table cell, U+FFF9 / U+FFFB / U+FFFC are marks for footnotes and embedded objects.
    Friend Shared Function CleanUiaText(value As String) As String
        If String.IsNullOrEmpty(value) Then Return ""
        Dim sb As New System.Text.StringBuilder(value.Length)
        For i As Integer = 0 To value.Length - 1
            Select Case value(i)
                Case ChrW(13)
                    sb.Append(vbCrLf)
                    If i + 1 < value.Length AndAlso value(i + 1) = ChrW(10) Then i += 1
                Case ChrW(11) : sb.Append(vbCrLf)
                Case ChrW(7) : sb.Append(vbTab)
                Case ChrW(&HFFF9), ChrW(&HFFFB), ChrW(&HFFFC)
                Case Else : sb.Append(value(i))
            End Select
        Next
        Return sb.ToString()
    End Function

    Private Shared Function ModifiersDown() As Boolean
        Return (CInt(Native.GetAsyncKeyState(Native.VK_CONTROL)) And &H8000) <> 0 OrElse
               (CInt(Native.GetAsyncKeyState(Native.VK_MENU)) And &H8000) <> 0 OrElse
               (CInt(Native.GetAsyncKeyState(Native.VK_SHIFT)) And &H8000) <> 0
    End Function

    Private Shared Function Limit(value As String) As String
        Dim text As String = If(value, "")
        Return If(text.Length > MaxChars, text.Substring(0, MaxChars), text)
    End Function

    Private Shared Sub Log(result As SelectionResult)
        ClientLog.Write("selection.capture method=" & If(result.Method = "", "-", result.Method) &
                        " reason=" & If(result.Reason = "", "-", result.Reason) &
                        " app=" & If(result.ProcessName = "", "-", result.ProcessName) &
                        " chars=" & result.Text.Length.ToString(System.Globalization.CultureInfo.InvariantCulture))
    End Sub

    Private Shared Function SafeProcessName(processId As UInteger) As String
        Try
            Using p As System.Diagnostics.Process = System.Diagnostics.Process.GetProcessById(CInt(processId))
                Dim name As String = System.Text.RegularExpressions.Regex.Replace(p.ProcessName, "[^A-Za-z0-9._-]", "")
                Return name.Substring(0, System.Math.Min(40, name.Length))
            End Using
        Catch
            Return ""
        End Try
    End Function

    ' Runs a function on a fresh STA thread with a deadline (UIA and clipboard calls can hang on a frozen target).
    Friend Shared Function RunStaAsync(Of T)(work As System.Func(Of T), timeoutMs As Integer) As System.Threading.Tasks.Task(Of T)
        Dim completion As New System.Threading.Tasks.TaskCompletionSource(Of T)(System.Threading.Tasks.TaskCreationOptions.RunContinuationsAsynchronously)
        Dim worker As New System.Threading.Thread(Sub()
                                                      Try
                                                          completion.TrySetResult(work())
                                                      Catch ex As System.Exception
                                                          completion.TrySetException(ex)
                                                      End Try
                                                  End Sub) With {.IsBackground = True, .Name = "AskInky.Capture"}
        worker.SetApartmentState(System.Threading.ApartmentState.STA)
        worker.Start()
        Return WaitWithTimeout(completion.Task, timeoutMs)
    End Function

    Private Shared Async Function WaitWithTimeout(Of T)(work As System.Threading.Tasks.Task(Of T), timeoutMs As Integer) As System.Threading.Tasks.Task(Of T)
        Dim finished As System.Threading.Tasks.Task = Await System.Threading.Tasks.Task.WhenAny(work, System.Threading.Tasks.Task.Delay(timeoutMs))
        If finished IsNot work Then
            ClientLog.Write("selection.step.timeout ms=" & timeoutMs.ToString(System.Globalization.CultureInfo.InvariantCulture))
            Return Nothing
        End If
        Return Await work
    End Function

    ' Runs only in the reader process (SelectionReaderChild) and in the self-test, never in Ask Inky itself.
    ' 2.1.27 (BUG-18406): over the COM interface; the managed layer crashed on every real text provider (see UiaCom.vb).
    Friend Shared Function UiaSelectionFrom(automation As IUiAutomation, focused As IUiaElement) As SelectionResult
        If focused Is Nothing Then Return Nothing
        Dim result As New SelectionResult With {.Method = "uia"}
        Try
            result.ElementId = UiaCom.IdOf(focused)
            result.InDocument = UiaCom.InDocument(automation, focused)
            result.InCell = UiaCom.IsCell(focused)
        Catch ex As System.Runtime.InteropServices.COMException
            System.Diagnostics.Debug.WriteLine(ex.GetType().FullName)      ' the text is still worth reading
        End Try
        Dim element As IUiaElement = focused
        For level As Integer = 0 To 3
            If element Is Nothing Then Exit For
            If result.Editable Is Nothing Then
                Dim value As IUiaValuePattern = TryCast(element.GetCurrentPattern(UiaCom.ValuePatternId), IUiaValuePattern)
                If value IsNot Nothing Then result.Editable = value.GetCurrentIsReadOnly() = 0
            End If
            Dim pattern As IUiaTextPattern = TryCast(element.GetCurrentPattern(UiaCom.TextPatternId), IUiaTextPattern)
            If pattern IsNot Nothing Then
                Dim builder As New System.Text.StringBuilder()
                Dim ranges As IUiaTextRangeArray = pattern.GetSelection()
                Dim count As Integer = If(ranges Is Nothing, 0, ranges.GetLength())
                For i As Integer = 0 To count - 1
                    Dim part As String = ranges.GetElement(i).GetText(MaxChars - builder.Length)
                    If Not String.IsNullOrEmpty(part) Then
                        If builder.Length > 0 Then builder.Append(vbLf)
                        builder.Append(part)
                    End If
                    If builder.Length >= MaxChars Then Exit For
                Next
                result.NothingSelected = builder.Length = 0
                If builder.ToString().Trim().Length > 0 Then result.Text = builder.ToString()
                Return result
            End If
            element = automation.GetControlViewWalker().GetParentElement(element)
        Next
        Return result
    End Function

    Private Shared Function FocusOf(foreground As System.IntPtr) As System.IntPtr
        Dim processId As UInteger
        Dim threadId As UInteger = Native.GetWindowThreadProcessId(foreground, processId)
        Dim info As New NativeCapture.GUITHREADINFO With {.cbSize = System.Runtime.InteropServices.Marshal.SizeOf(Of NativeCapture.GUITHREADINFO)()}
        Return If(NativeCapture.GetGUIThreadInfo(threadId, info), info.hwndFocus, System.IntPtr.Zero)
    End Function

    Private Shared Function Win32EditSelection(foreground As System.IntPtr, ByRef place As String, ByRef alone As Boolean) As String
        Dim focus As System.IntPtr = FocusOf(foreground)
        Return If(focus = System.IntPtr.Zero, "", Win32EditText(focus, place, alone))
    End Function

    ' Text of the classic edit control up to the cursor, "" = no such control or something is marked.
    Private Shared Function Win32BeforeCursor(foreground As System.IntPtr) As String
        Dim text As String = "", first As Integer = 0, last As Integer = 0
        Dim focus As System.IntPtr = FocusOf(foreground)
        If focus = System.IntPtr.Zero OrElse Not ReadEdit(focus, text, first, last) OrElse first <> last Then Return ""
        Return text.Substring(0, first)
    End Function

    ' place = fingerprint of the text around the selection, as with UI Automation or the cursor ("" = not readable).
    Friend Shared Function Win32EditText(focusWindow As System.IntPtr, ByRef place As String, Optional ByRef alone As Boolean = False) As String
        Dim text As String = "", first As Integer = 0, last As Integer = 0
        If Not ReadEdit(focusWindow, text, first, last) Then Return ""
        place = UiaCom.PlaceIn(text, first, last)
        alone = ReplaceRule.StandsAlone(text.Substring(0, first), text.Substring(last))
        Return text.Substring(first, last - first)
    End Function

    Private Shared Function ReadEdit(focusWindow As System.IntPtr, ByRef text As String, ByRef startPos As Integer, ByRef endPos As Integer) As Boolean
        Dim info As New NativeCapture.GUITHREADINFO With {.hwndFocus = focusWindow}
        Dim name As New System.Text.StringBuilder(64)
        NativeCapture.GetClassName(info.hwndFocus, name, name.Capacity)
        ' Only the plain EDIT class: RichEdit uses other line-break positions for EM_GETSEL.
        If Not String.Equals(name.ToString(), "Edit", System.StringComparison.OrdinalIgnoreCase) Then Return False
        Dim packed As System.IntPtr
        If NativeCapture.SendMessageTimeout(info.hwndFocus, NativeCapture.EM_GETSEL, System.IntPtr.Zero, System.IntPtr.Zero, NativeCapture.SMTO_ABORTIFHUNG, 500UI, packed) = System.IntPtr.Zero Then Return False
        Dim value As Long = packed.ToInt64()
        startPos = CInt(value And &HFFFFL)
        endPos = CInt((value >> 16) And &HFFFFL)
        If endPos < startPos Then Return False
        Dim lengthResult As System.IntPtr
        If NativeCapture.SendMessageTimeout(info.hwndFocus, NativeCapture.WM_GETTEXTLENGTH, System.IntPtr.Zero, System.IntPtr.Zero, NativeCapture.SMTO_ABORTIFHUNG, 500UI, lengthResult) = System.IntPtr.Zero Then Return False
        Dim length As Integer = CInt(System.Math.Min(lengthResult.ToInt64(), 65535L))
        ' EM_GETSEL is 16-bit in the packed form: beyond 65535 characters the positions are unreliable.
        If length < 0 OrElse length >= 65535 OrElse endPos > length Then Return False
        Dim buffer As New System.Text.StringBuilder(length + 1)
        Dim copiedResult As System.IntPtr
        If NativeCapture.SendMessageTimeoutText(info.hwndFocus, NativeCapture.WM_GETTEXT, New System.IntPtr(length + 1), buffer, NativeCapture.SMTO_ABORTIFHUNG, 500UI, copiedResult) = System.IntPtr.Zero Then Return False
        text = buffer.ToString()
        Return endPos <= text.Length
    End Function

    Friend Shared Function IsElevated(processId As UInteger) As Boolean
        Dim own As Boolean = processId = CUInt(System.Environment.ProcessId)
        Dim process As System.IntPtr = If(own, NativeCapture.GetCurrentProcess(), NativeCapture.OpenProcess(NativeCapture.PROCESS_QUERY_LIMITED_INFORMATION, False, processId))
        If process = System.IntPtr.Zero Then Return False
        Dim token As System.IntPtr
        Try
            If Not NativeCapture.OpenProcessToken(process, NativeCapture.TOKEN_QUERY, token) Then
                ' Access denied to the token of an elevated process.
                Return System.Runtime.InteropServices.Marshal.GetLastWin32Error() = 5
            End If
            Dim elevation As Integer
            Dim returned As Integer
            Return NativeCapture.GetTokenInformation(token, NativeCapture.TokenElevationClass, elevation, 4, returned) AndAlso elevation <> 0
        Finally
            If token <> System.IntPtr.Zero Then NativeCapture.CloseHandle(token)
            If Not own Then NativeCapture.CloseHandle(process)
        End Try
    End Function

    Private NotInheritable Class CopyOutcome
        Public Property Text As String = ""
        Public Property ClipboardChanged As Boolean
    End Class

    ' 2.1.28 (P44-P002): the seam of the self-test; normal use = the real SendInput.
    Friend Shared Property SendEvents As System.Func(Of NativeCapture.INPUT(), Integer) =
        Function(events) CInt(NativeCapture.SendInput(CUInt(events.Length), events, System.Runtime.InteropServices.Marshal.SizeOf(Of NativeCapture.INPUT)()))

    ' Returns True only when Windows accepted the key-down of both keys, i.e. the command really went out.
    Friend Shared Function SendChord(modifier As UShort, key As UShort, extended As Boolean) As Boolean
        Dim inputs(3) As NativeCapture.INPUT
        Dim extra As UInteger = If(extended, NativeCapture.KEYEVENTF_EXTENDEDKEY, 0UI)
        inputs(0).type = NativeCapture.INPUT_KEYBOARD : inputs(0).ki.wVk = modifier
        inputs(1).type = NativeCapture.INPUT_KEYBOARD : inputs(1).ki.wVk = key : inputs(1).ki.dwFlags = extra
        inputs(2).type = NativeCapture.INPUT_KEYBOARD : inputs(2).ki.wVk = key : inputs(2).ki.dwFlags = extra Or NativeCapture.KEYEVENTF_KEYUP
        inputs(3).type = NativeCapture.INPUT_KEYBOARD : inputs(3).ki.wVk = modifier : inputs(3).ki.dwFlags = NativeCapture.KEYEVENTF_KEYUP
        LastInput.BeginOwn()
        Dim sent As Integer = SendEvents.Invoke(inputs)
        ' 2.1.20 W951 (P43-P013 sibling, BUG-16045): Windows accepted only part of the chord -> release what is still
        ' pressed (never press a key again), so Ctrl does not stay down for the person's next keystrokes.
        If sent < 4 Then
            Dim release As NativeCapture.INPUT() = ReleaseRest(inputs, sent)
            If release.Length > 0 Then SendEvents.Invoke(release)
            ClientLog.Write("selection.chord.partial sent=" & sent.ToString(System.Globalization.CultureInfo.InvariantCulture))
        End If
        LastInput.EndOwn()
        Return sent >= 2
    End Function

    ' W951 round 2 (F1): paste only when the field did not change during the modifier wait and no modifier is held.
    Friend Shared Function PasteStillAllowed(fieldBefore As String, fieldNow As String, modifiersHeld As Boolean, targetInFront As Boolean) As Boolean
        Return targetInFront AndAlso Not modifiersHeld AndAlso Not String.IsNullOrEmpty(fieldBefore) AndAlso fieldBefore = fieldNow
    End Function

    ' W951: the key-up events of the not accepted rest of a chord, only for keys whose key-down WAS accepted (no key is
    ' pressed again, no stray key-up). Pure (self-test).
    Friend Shared Function ReleaseRest(inputs As NativeCapture.INPUT(), accepted As Integer) As NativeCapture.INPUT()
        Dim down As New System.Collections.Generic.HashSet(Of UShort)()
        For i As Integer = 0 To System.Math.Min(accepted, inputs.Length) - 1
            If (inputs(i).ki.dwFlags And NativeCapture.KEYEVENTF_KEYUP) <> 0UI Then down.Remove(inputs(i).ki.wVk) Else down.Add(inputs(i).ki.wVk)
        Next
        Dim rest As New System.Collections.Generic.List(Of NativeCapture.INPUT)()
        For i As Integer = System.Math.Max(0, accepted) To inputs.Length - 1
            If (inputs(i).ki.dwFlags And NativeCapture.KEYEVENTF_KEYUP) <> 0UI AndAlso down.Contains(inputs(i).ki.wVk) Then
                rest.Add(inputs(i))
                down.Remove(inputs(i).ki.wVk)
            End If
        Next
        Return rest.ToArray()
    End Function

    Private Shared Async Function ClipboardCopyAsync(expectedWindow As System.IntPtr) As System.Threading.Tasks.Task(Of CopyOutcome)
        Dim outcome As New CopyOutcome()
        Dim owner As New ClipboardOwnerWindow()
        Try
            Dim snapshot As ClipboardSnapshot = Await RunStaAsync(Function() ClipboardSnapshot.Capture(), 3000)
            Dim sequenceBefore As UInteger = Native.GetClipboardSequenceNumber()
            If Native.GetForegroundWindow() <> expectedWindow Then Return outcome
            SendChord(NativeCapture.VK_CONTROL_U, NativeCapture.VK_C, False)
            Dim sequenceAfter As UInteger = sequenceBefore
            Dim watch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
            Dim retried As Boolean = False
            Do While watch.ElapsedMilliseconds < 2500
                Await System.Threading.Tasks.Task.Delay(40)
                sequenceAfter = Native.GetClipboardSequenceNumber()
                If sequenceAfter <> sequenceBefore Then Exit Do
                If Not retried AndAlso watch.ElapsedMilliseconds > 1200 AndAlso Native.GetForegroundWindow() = expectedWindow Then
                    ' Some viewers ignore Ctrl+C in a pane but honour Ctrl+Insert.
                    SendChord(NativeCapture.VK_CONTROL_U, NativeCapture.VK_INSERT, True)
                    retried = True
                End If
            Loop
            If sequenceAfter = sequenceBefore Then Return outcome
            outcome.ClipboardChanged = True
            ' Delayed rendering: give the source a moment to finish writing the formats.
            Await System.Threading.Tasks.Task.Delay(60)
            Dim text As String = Await RunStaAsync(Function() ClipboardSnapshot.ReadUnicodeText(), 2000)
            outcome.Text = If(text, "")
            Dim current As UInteger = Native.GetClipboardSequenceNumber()
            If snapshot IsNot Nothing AndAlso snapshot.Complete AndAlso current = sequenceAfter Then
                Dim restored As Boolean = Await RunStaAsync(Function() snapshot.Restore(owner.Handle), 3000)
                If Not restored Then ClientLog.Write("selection.clipboard.restore.failed")
            ElseIf snapshot Is Nothing OrElse Not snapshot.Complete Then
                ClientLog.Write("selection.clipboard.restore.skipped-incomplete-snapshot")
            End If
        Catch ex As System.Exception
            ClientLog.Write("selection.clipboard.failed", ex)
        Finally
            owner.DestroyHandle()
        End Try
        Return outcome
    End Function

    ' Optional "Ersetzen": paste the answer as plain text over the selection it was made for, then restore the clipboard.
    ' When it may be pasted: ReplaceRule.vb. In every other case nothing is pasted, the answer is left on the clipboard and the
    ' person is told so.
    Public Shared Async Function PasteBackAsync(original As SelectionResult, text As String) As System.Threading.Tasks.Task(Of PasteOutcome)
        If String.IsNullOrEmpty(text) Then Return PasteOutcome.Failed
        Dim owner As New ClipboardOwnerWindow()
        Dim known As PasteOutcome = PasteOutcome.Failed            ' what may be said when something goes wrong
        Dim commandSent As Boolean = False
        Try
            Dim snapshot As ClipboardSnapshot = Nothing
            Dim cellBefore As String = ""
            Dim checkedNow As New SelectionResult()
            Dim outcome As PasteOutcome = PasteOutcome.Blocked
            Dim pasted As String = text
            Try
                outcome = Await PreparePasteAsync(original, checkedNow, text)
                If outcome = PasteOutcome.Replaced AndAlso ReplaceRule.LeavesBreaks(checkedNow) Then
                    Dim left As SelectionResult = Await SelectionReader.RequestAsync("E"c, 2500)
                    If left Is Nothing OrElse left.Text <> "done" Then outcome = PasteOutcome.Blocked
                    ClientLog.Write("selection.paste-back.last-mark " & If(left Is Nothing, "no-answer", left.Text))
                End If
                If outcome = PasteOutcome.Replaced Then snapshot = Await RunStaAsync(Function() ClipboardSnapshot.Capture(), 3000)
            Catch ex As System.Exception
                outcome = PasteOutcome.Blocked
                ClientLog.Write("selection.paste-back.failed", ex)
            End Try
            If outcome = PasteOutcome.Replaced Then pasted = ReplaceRule.TextFor(checkedNow, text)
            If Not Await RunStaAsync(Function() ClipboardSnapshot.WriteUnicodeText(pasted, owner.Handle), 3000) Then
                ClientLog.Write("selection.paste-back.clipboard-failed")
                Return PasteOutcome.Failed
            End If
            Dim ours As UInteger = Native.GetClipboardSequenceNumber()
            If outcome = PasteOutcome.Replaced Then
                If original.InCell Then cellBefore = checkedNow.ToldText
                ' Right before Ctrl+V: still the same element (R3: a web page can move the focus itself), window and control,
                ' no shortcut key held and still the same mark.
                Dim sameElement As Boolean = Await StillSameElementAsync(original.ElementId, Function() SelectionReader.RequestAsync("F"c, 500))
                Dim needsProof As Boolean = ReplaceRule.NeedsProof(original, checkedNow)
                ' Any input since the check, also a movement of the mouse: text and place are read once more. That settles it for a text with
                ' neighbours; without them it shows another text, and a key or a button is refused by the proof below.
                If sameElement AndAlso LastInput.LookAll() <> checkedNow.InputsBefore Then sameElement = Await StillMarkedAsync(checkedNow)
                If Not sameElement OrElse Not PasteStillAllowed(checkedNow.Field, DictationKeys.FieldNow(), ModifiersDown(), Native.GetForegroundWindow() = original.SourceWindow) Then
                    outcome = PasteOutcome.Changed
                ElseIf needsProof AndAlso Not SourceWatch.Proven(original, "paste") Then
                    outcome = PasteOutcome.Visited
                Else
                    commandSent = True
                    If Not SendChord(NativeCapture.VK_CONTROL_U, NativeCapture.VK_V, False) Then outcome = PasteOutcome.Blocked      ' P44-P002: Windows did not take the paste command
                End If
            End If
            If outcome = PasteOutcome.Replaced Then
                known = PasteOutcome.Unconfirmed                   ' check round 9, F3: the command is out, never "nothing was replaced"
                outcome = Await ConfirmAsync(original, pasted, cellBefore)
            End If
            known = outcome
            ClientLog.Write("selection.paste-back." & outcome.ToString().ToLowerInvariant())
            ' Only a proven paste gives the old clipboard back: a program that is slow or asks first reads the clipboard later.
            If outcome <> PasteOutcome.Replaced Then Return outcome
            If snapshot IsNot Nothing AndAlso snapshot.Complete AndAlso Native.GetClipboardSequenceNumber() = ours Then
                Await RunStaAsync(Function() snapshot.Restore(owner.Handle), 3000)
            End If
            Return PasteOutcome.Replaced
        Catch ex As System.Exception
            ClientLog.Write("selection.paste-back.failed", ex)
            Return known
        Finally
            SourceWatch.Finish(original, commandSent)
            owner.DestroyHandle()
        End Try
    End Function

    ' 2.1.30 (screen test of 2.1.29): "Replaced" only when the target was read again and holds the new text.
    Private Shared Async Function ConfirmAsync(original As SelectionResult, pasted As String, cellBefore As String) As System.Threading.Tasks.Task(Of PasteOutcome)
        Dim watch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
        Dim proven As Boolean = False
        Do
            Await System.Threading.Tasks.Task.Delay(120)
            If ReplaceRule.IsQuestion(original.SourceWindow, Native.GetForegroundWindow(), AddressOf ProcessOf) Then Return PasteOutcome.Asked
            If Not proven AndAlso Native.GetForegroundWindow() = original.SourceWindow Then
                Dim seen As SelectionResult = Await SelectionReader.RequestAsync("V"c, 500)
                If seen IsNot Nothing AndAlso seen.Text.Length > 0 AndAlso seen.ElementId = original.ElementId Then
                    proven = If(original.InCell, ReplaceRule.CellTook(cellBefore, seen.Text, pasted), ReplaceRule.Holds(seen.Text, pasted, False))
                End If
                If Not proven AndAlso Not original.InCell Then proven = ReplaceRule.Holds(Win32BeforeCursor(original.SourceWindow), pasted, False)
            End If
            If proven AndAlso watch.ElapsedMilliseconds >= 700 Then Return PasteOutcome.Replaced      ' the target may read the clipboard twice
        Loop While watch.ElapsedMilliseconds < 3000
        Return If(proven, PasteOutcome.Replaced, PasteOutcome.Unconfirmed)
    End Function

    Private Shared Function ProcessOf(window As System.IntPtr) As UInteger
        Dim id As UInteger
        Native.GetWindowThreadProcessId(window, id)
        Return id
    End Function

    ' Unknown after two tries = not the same.
    Friend Shared Async Function StillSameElementAsync(id As String, ask As System.Func(Of System.Threading.Tasks.Task(Of SelectionResult))) As System.Threading.Tasks.Task(Of Boolean)
        If id.Length = 0 Then Return True                          ' never known: window, control and selection decide
        For attempt As Integer = 1 To 2
            Dim focused As SelectionResult = Await ask()
            If focused IsNot Nothing Then Return focused.ElementId = id
        Next
        Return False
    End Function

    ' Brings the original window to the front and reads field and selection again. Replaced = may be pasted now.
    Private Shared Async Function PreparePasteAsync(original As SelectionResult, now As SelectionResult, answer As String) As System.Threading.Tasks.Task(Of PasteOutcome)
        If original Is Nothing OrElse original.SourceWindow = System.IntPtr.Zero Then Return PasteOutcome.Blocked
        Dim target As System.IntPtr = original.SourceWindow
        Dim processId As UInteger
        Native.GetWindowThreadProcessId(target, processId)
        If processId = 0UI OrElse (IsElevated(processId) AndAlso Not IsElevated(CUInt(System.Environment.ProcessId))) Then Return PasteOutcome.Blocked
        If ReplaceRule.NeedsProof(original, now) Then Await LastInput.QuietAsync(120, 1000)      ' the key or the button of the click is let go
        ' Asked before our own step brings the source to the front.
        now.Visited = SourceWatch.WasThere(original)
        If now.Visited AndAlso ReplaceRule.NeedsProof(original, now) Then Return PasteOutcome.Visited
        Native.SetForegroundWindow(target)
        For attempt As Integer = 0 To 19
            If Native.GetForegroundWindow() = target Then Exit For
            Await System.Threading.Tasks.Task.Delay(25)
        Next
        If Native.GetForegroundWindow() <> target Then Return PasteOutcome.Blocked
        Dim waited As Integer = 0
        Do While ModifiersDown() AndAlso waited < 3000
            Await System.Threading.Tasks.Task.Delay(30)
            waited += 30
        Loop
        ' The program gives the focus back to its field a moment after its window is in front.
        For attempt As Integer = 0 To 9
            If original.ElementId.Length = 0 Then
                If DictationKeys.FieldNow() = original.Field Then Exit For
            Else
                Dim focused As SelectionResult = Await SelectionReader.RequestAsync("F"c, 500)
                If focused IsNot Nothing AndAlso focused.ElementId = original.ElementId AndAlso DictationKeys.FieldNow() = original.Field Then Exit For
            End If
            Await System.Threading.Tasks.Task.Delay(100)
        Next
        now.InputsBefore = LastInput.LookAll()                     ' a mark set before the check is seen by the check
        now.SourceWindow = target
        Dim content As String = If(original.InCell, Await CellContentAsync(original.ElementId), "")
        Await ReadSelectionAsync(target, processId, now, again:=True)
        If original.InCell Then now.ToldText = content
        Return ReplaceRule.Decide(original, now, answer)
    End Function

    ' Content of the cell with this identity, "" = not told or another cell.
    Private Shared Async Function CellContentAsync(id As String) As System.Threading.Tasks.Task(Of String)
        Dim held As SelectionResult = Await SelectionReader.RequestAsync("V"c, 500)
        Return If(held IsNot Nothing AndAlso held.ElementId = id, held.Text, "")
    End Function

    ' The same mark as at the check, read again in the same way.
    Private Shared Async Function StillMarkedAsync(checkedNow As SelectionResult) As System.Threading.Tasks.Task(Of Boolean)
        Dim again As New SelectionResult()
        If checkedNow.Method = "win32edit" Then
            Dim place As String = "", alone As Boolean = False
            again.ToldText = Win32EditSelection(checkedNow.SourceWindow, place, alone)
            again.ElementId = checkedNow.ElementId : again.Place = place
        Else
            Await ProgramTellsAsync(again, 500)
            If checkedNow.InCell Then again.ToldText = Await CellContentAsync(checkedNow.ElementId)
        End If
        Dim same As Boolean = ReplaceRule.SameMark(checkedNow, again)
        ClientLog.Write("selection.paste-back.read-again same=" & If(same, "1", "0"))
        Return same
    End Function
End Class

' A message-only window: EmptyClipboard + SetClipboardData need a real clipboard owner window.
Friend NotInheritable Class ClipboardOwnerWindow
    Inherits System.Windows.Forms.NativeWindow
    Public Sub New()
        CreateHandle(New System.Windows.Forms.CreateParams With {.Caption = "AskInky.ClipboardOwner", .Parent = New System.IntPtr(-3)})
    End Sub
End Class
