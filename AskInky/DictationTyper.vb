' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: DictationTyper.vb
' Purpose: 2.1.15 W911 (DARO UID 2225, BUG-13915, round 2 BUG-13919..13923): turns the dictation segments of the
'          Helper into keystrokes.
' Architecture: Windows native host; SendInput with KEYEVENTF_UNICODE only.
' Notes: Red Ink License and Ask Inky third-party attributions are embedded in LICENSE.txt.
' =============================================================================
' Rules: characters are typed as Unicode keystrokes (never as key combinations). A dictated line break is the Enter key
' ONLY when the person switched "Zeilenumbruch als Eingabetaste senden" on (default off: a space). Control and format
' characters are dropped here too, whatever the Helper sent. Backspace only removes characters this typer itself typed
' in the CURRENT, not yet final segment and only while the same field has the focus (foreground window + focused
' control, and no input of the person since our last keystroke). A segment that is final is never touched again. No
' clipboard, no window or field selection: the text goes where the person's cursor is.
' 2.1.20 W951 (P18V43 audit P43-P010, BUG-16040..16043): the field (foreground window + focused control) is checked
' before EVERY keystroke batch and after every pause, not only before backspaces. When the field changes in the middle
' of a segment, the rest of THAT segment is dropped (never typed into the new field) and the person sees a short hint;
' the next segment follows the cursor. (P43-P013, BUG-16044): when Windows accepts only part of a batch, only the
' characters that did not arrive are typed again (never twice).
Friend NotInheritable Class DictationPlan
    Public Property Backspaces As Integer
    Public Property Text As String = ""
    Public Property Enter As Boolean                ' "\n" -> VK_RETURN (only when the person allowed it)
    Public Property Dropped As Boolean              ' W951: the field changed mid-segment -> the rest of it is not typed
    Friend NextTyped As String = ""
    Friend NextBase As Integer
    Friend NextFocus As String = ""
    Friend NextSeparator As String
    Friend NextFinal As Boolean
    Friend Seg As Integer
    Friend Session As String = ""
    Friend PreviousTyped As Boolean
    Friend PreviousEndsSpace As Boolean             ' W925: the text before this segment ends with a space/line break
    Friend Typed As String = ""                     ' what the segment had typed before this plan
    Friend Keep As Integer                          ' Typed(0..Keep-1) stays
    ' 2.1.22 W978 (ops-v1): fixed key chords (DictationOps.Chord*) sent after the backspaces and before the text.
    ' Only DictationOps fills them; the segment typer never does.
    Friend ReadOnly Chords As New System.Collections.Generic.List(Of String)()

    Public ReadOnly Property IsEmpty As Boolean
        Get
            Return Backspaces = 0 AndAlso Text.Length = 0 AndAlso Chords.Count = 0
        End Get
    End Property
End Class

Friend NotInheritable Class DictationTyper
    Public Const MaxCodePoints As Integer = 2000    ' same unit and limit as the Helper (code points of the text)
    ' 2.1.28 (P44-P031): a whole own segment with its separator space can be taken back (before: 300, then the deletion was
    ' left out and its replacement typed all the same).
    Public Const MaxBackspaces As Integer = MaxCodePoints + 1

    Private session As String = ""
    Private curSeg As Integer
    Private curTyped As String = ""        ' what this segment typed so far (logical)
    Private curBase As Integer             ' curTyped(0..curBase-1) is in another field or out of reach: never deleted
    Private curFocus As String = ""
    Private curSeparator As String         ' Nothing until the segment has text
    Private curFinal As Boolean
    Private curDropped As Boolean          ' W951: rest of the current segment dropped after a field change
    Private anyTyped As Boolean
    Private prevEndsSpace As Boolean       ' W925: what was typed before the current segment ends with white space
    Private ReadOnly gate As New Object()

    Public Sub Reset()
        SyncLock gate
            session = ""
            curSeg = 0
            curTyped = ""
            curBase = 0
            curFocus = ""
            curSeparator = Nothing
            curFinal = False
            curDropped = False
            anyTyped = False
            prevEndsSpace = False
        End SyncLock
    End Sub

    ' W951: the field part of a focus key ("window:control:inputCount" -> "window:control").
    Friend Shared Function FieldOf(focusKey As String) As String
        Dim parts As String() = If(focusKey, "").Split(":"c)
        Return If(parts.Length >= 2, parts(0) & ":" & parts(1), If(focusKey, ""))
    End Function

    ' 2.1.28 (P44-P003, BUG-18826): the control part is "handle", "handle#identity" or "handle#?" (the program was asked
    ' and gave no identity). Unknown = no identity and no handle, or asked without result.
    Friend Shared Function ControlUnknown(focusKey As String) As Boolean
        Dim parts As String() = If(focusKey, "").Split(":"c)
        If parts.Length < 2 Then Return True
        Return parts(1).EndsWith("#?", System.StringComparison.Ordinal) OrElse parts(1) = "0" OrElse parts(1).Length = 0
    End Function

    ' The one comparison of two focus keys as fields. A field that could not be recognised counts as the same only while
    ' the person did nothing in between (whole key equal except the identity); before, "unknown" equalled "unknown".
    Friend Shared Function SameField(a As String, b As String) As Boolean
        Dim pa As String() = If(a, "").Split(":"c), pb As String() = If(b, "").Split(":"c)
        If pa.Length < 2 OrElse pb.Length < 2 Then Return If(a, "") = If(b, "")
        If pa(0) <> pb(0) OrElse pa(1).Split("#"c)(0) <> pb(1).Split("#"c)(0) Then Return False
        If ControlUnknown(a) OrElse ControlUnknown(b) Then Return pa.Length > 2 AndAlso pb.Length > 2 AndAlso pa(2) = pb(2)
        Return pa(1) = pb(1)
    End Function

    ' S3-1 (round 2): the client filters too. Drops C0 except line break, DEL, C1, lone surrogates and format
    ' characters (bidi controls, LRM/RLM, ZWSP, BOM, tags ...) except ZWJ/ZWNJ; tab becomes a space. S2-1: without
    ' Enter a run of line breaks becomes one space (none at the start or after white space).
    Friend Shared Function Sanitize(text As String, enterForNewline As Boolean) As String
        If String.IsNullOrEmpty(text) Then Return ""
        Dim sb As New System.Text.StringBuilder(text.Length)
        Dim i As Integer = 0
        While i < text.Length
            Dim ch As Char = text(i)
            If System.Char.IsHighSurrogate(ch) AndAlso i + 1 < text.Length AndAlso System.Char.IsLowSurrogate(text(i + 1)) Then
                If System.Globalization.CharUnicodeInfo.GetUnicodeCategory(text, i) <> System.Globalization.UnicodeCategory.Format Then
                    sb.Append(ch).Append(text(i + 1))
                End If
                i += 2
                Continue While
            End If
            i += 1
            Dim code As Integer = System.Convert.ToInt32(ch)
            If System.Char.IsSurrogate(ch) Then Continue While
            If ch = vbCr(0) Then
                If i < text.Length AndAlso text(i) = vbLf(0) Then Continue While     ' CRLF = one line break
                ch = vbLf(0)
            End If
            If ch = vbLf(0) Then
                If enterForNewline Then
                    sb.Append(ch)
                ElseIf sb.Length > 0 AndAlso Not System.Char.IsWhiteSpace(sb(sb.Length - 1)) Then
                    sb.Append(" "c)
                End If
                Continue While
            End If
            If ch = vbTab(0) Then
                sb.Append(" "c)
                Continue While
            End If
            If code < &H20 OrElse (code >= &H7F AndAlso code <= &H9F) Then Continue While
            If code = &H2028 OrElse code = &H2029 Then
                If enterForNewline Then
                    sb.Append(vbLf(0))
                ElseIf sb.Length > 0 AndAlso Not System.Char.IsWhiteSpace(sb(sb.Length - 1)) Then
                    sb.Append(" "c)
                End If
                Continue While
            End If
            If System.Char.GetUnicodeCategory(ch) = System.Globalization.UnicodeCategory.Format AndAlso code <> &H200D AndAlso code <> &H200C Then Continue While
            sb.Append(ch)
        End While
        Return sb.ToString()
    End Function

    ' No separator before a segment that starts with white space or punctuation, and none for the first text.
    Friend Shared Function SeparatorFor(previousTyped As Boolean, text As String) As String
        If Not previousTyped OrElse text.Length = 0 Then Return ""
        Dim first As Char = text(0)
        If System.Char.IsWhiteSpace(first) OrElse ".,;:!?)".IndexOf(first) >= 0 Then Return ""
        Return " "
    End Function

    Private Shared Function CommonPrefix(a As String, b As String) As Integer
        Dim n As Integer = System.Math.Min(a.Length, b.Length)
        Dim i As Integer = 0
        While i < n AndAlso a(i) = b(i)
            i += 1
        End While
        ' never split a surrogate pair
        If i > 0 AndAlso i < a.Length AndAlso System.Char.IsHighSurrogate(a(i - 1)) Then i -= 1
        Return i
    End Function

    ' One character as the person sees it is one code point (a surrogate pair counts once). S3-5: the same unit as the
    ' Helper's 2000 limit.
    Friend Shared Function CodePoints(value As String) As Integer
        Dim count As Integer = 0
        Dim i As Integer = 0
        While i < value.Length
            If System.Char.IsHighSurrogate(value(i)) AndAlso i + 1 < value.Length AndAlso System.Char.IsLowSurrogate(value(i + 1)) Then i += 1
            count += 1
            i += 1
        End While
        Return count
    End Function

    ' value without its last n code points
    Friend Shared Function DropCodePoints(value As String, n As Integer) As String
        Dim e As Integer = value.Length
        For k As Integer = 1 To n
            If e <= 0 Then Exit For
            e -= 1
            If e > 0 AndAlso System.Char.IsLowSurrogate(value(e)) AndAlso System.Char.IsHighSurrogate(value(e - 1)) Then e -= 1
        Next
        Return value.Substring(0, e)
    End Function

    ' Plan for one segment update. Commit() only after the keystrokes were sent; CommitPartial() after an abort.
    ' focus = key of the field that has the focus now (DictationKeys.FocusKey).
    Public Function Plan(sessionTag As String, seg As Integer, text As String, isFinal As Boolean, focus As String, enterForNewline As Boolean) As DictationPlan
        SyncLock gate
            Dim p As New DictationPlan With {.Session = If(sessionTag, ""), .Seg = seg, .Enter = enterForNewline}
            Dim typed As String = curTyped, base As Integer = curBase, window As String = curFocus
            Dim separator As String = curSeparator, final As Boolean = curFinal, current As Integer = curSeg
            Dim dropped As Boolean = curDropped
            Dim previousTyped As Boolean = anyTyped
            Dim previousSpace As Boolean = prevEndsSpace
            focus = If(focus, "")
            If p.Session <> session Then
                typed = "" : base = 0 : window = "" : separator = Nothing : final = False : current = 0 : previousTyped = False
                previousSpace = False : dropped = False
            End If
            If seg < current OrElse (seg = current AndAlso (final OrElse dropped)) Then
                p.Seg = -1                                  ' old, closed or dropped segment: nothing to do
                Return p
            End If
            If seg > current Then
                previousTyped = previousTyped OrElse typed.Length > 0
                ' 2.1.20 W951 round 2 (F4, BUG-16049): the new segment starts in another field than the previous one -> no
                ' separator space in front of it (the space belonged to the old field's text).
                If window.Length > 0 AndAlso Not SameField(window, focus) Then previousTyped = False
                ' 2.1.18 W925 (BUG-14486): after a dictated line break ("Enter" at the end of a segment) the next
                ' segment starts on the new line without a leading space.
                If typed.Length > 0 Then previousSpace = System.Char.IsWhiteSpace(typed(typed.Length - 1))
                typed = "" : base = 0 : window = focus : separator = Nothing : final = False : dropped = False
            End If
            text = Sanitize(text, enterForNewline)
            If separator Is Nothing AndAlso text.Length > 0 Then separator = SeparatorFor(previousTyped AndAlso Not previousSpace, text)
            p.PreviousEndsSpace = previousSpace
            Dim desired As String = If(separator, "") & text
            If window <> focus Then
                ' W951 P43-P010 (DARO decision 1): another field has the focus while this segment already typed text
                ' in the old one -> the rest of THIS segment is dropped (never typed into the new field). The next
                ' segment starts where the cursor is then. Same field, only an input of the person -> nothing typed
                ' before may be deleted, the rest follows (unchanged).
                If typed.Length > 0 AndAlso Not SameField(window, focus) Then
                    p.Dropped = True
                    p.Typed = typed
                    p.Keep = typed.Length
                    p.NextTyped = typed
                    p.NextBase = typed.Length
                    p.NextFocus = window
                    p.NextSeparator = separator
                    p.NextFinal = isFinal
                    p.PreviousTyped = previousTyped
                    p.PreviousEndsSpace = previousSpace
                    Return p                                ' Backspaces 0, Text "": nothing is sent
                End If
                base = typed.Length                         ' the focus moved: nothing typed before may be deleted
                window = focus
            End If
            Dim prefix As Integer = CommonPrefix(typed, desired)
            Dim keep As Integer = System.Math.Max(prefix, base)
            If CodePoints(typed.Substring(keep)) > MaxBackspaces Then
                base = typed.Length
                keep = typed.Length
            End If
            ' 2.1.20 W951 round 2 (F2, BUG-16047): the new text differs from the field inside the protected part (keep >
            ' prefix): its tail cannot be lined up without deleting protected text -> nothing is typed for this update
            ' (before: desired.Substring(base) was appended, e.g. 'Hello word' -> 'Hello wordd'). A later update that fits
            ' the field again continues normally.
            If keep > prefix Then keep = typed.Length
            p.Typed = typed
            p.Keep = keep
            p.Backspaces = CodePoints(typed.Substring(keep))
            p.Text = If(keep <= prefix AndAlso keep < desired.Length, desired.Substring(keep), "")
            p.NextTyped = typed.Substring(0, keep) & p.Text
            p.NextBase = System.Math.Min(base, p.NextTyped.Length)
            p.NextFocus = window
            p.NextSeparator = separator
            p.NextFinal = isFinal
            p.PreviousTyped = previousTyped
            Return p
        End SyncLock
    End Function

    Public Sub Commit(p As DictationPlan)
        If p Is Nothing OrElse p.Seg < 0 Then Return
        SyncLock gate
            session = p.Session
            anyTyped = p.PreviousTyped
            prevEndsSpace = p.PreviousEndsSpace
            curSeg = p.Seg
            curTyped = p.NextTyped
            curBase = p.NextBase
            curFocus = p.NextFocus
            curSeparator = p.NextSeparator
            curFinal = p.NextFinal
            curDropped = p.Dropped                         ' W951: a dropped plan closes the rest of its segment
        End SyncLock
    End Sub

    ' Only part of the plan reached the field (modifier held, focus changed, "Aus"). Record exactly what was typed and
    ' never delete any of it later (base = everything); the next update continues after it.
    ' W951: dropRest = the field changed -> the rest of this segment is closed (later updates of it are skipped).
    ' 2.1.20 W951 round 2 (F3, BUG-16048): protectAll only after an input of the person ('input') or a field change;
    ' after a stop without person input (sendinput, modifier, own window) the old protection stays, so the retry can
    ' finish a correction exactly.
    Public Sub CommitPartial(p As DictationPlan, backspacesDone As Integer, unitsDone As Integer, Optional dropRest As Boolean = False, Optional protectAll As Boolean = True)
        If p Is Nothing OrElse p.Seg < 0 OrElse (Not dropRest AndAlso backspacesDone <= 0 AndAlso unitsDone <= 0) Then Return
        Dim now As String
        If backspacesDone < p.Backspaces Then
            now = DropCodePoints(p.Typed, backspacesDone)
        Else
            now = p.Typed.Substring(0, p.Keep) & p.Text.Substring(0, System.Math.Min(unitsDone, p.Text.Length))
        End If
        SyncLock gate
            session = p.Session
            anyTyped = p.PreviousTyped
            prevEndsSpace = p.PreviousEndsSpace
            curSeg = p.Seg
            curTyped = now
            curBase = If(protectAll OrElse dropRest, now.Length, System.Math.Min(p.NextBase, now.Length))
            curFocus = p.NextFocus
            curSeparator = p.NextSeparator
            curFinal = False                               ' the rest of the segment may still come
            curDropped = dropRest
        End SyncLock
    End Sub

    ' 2.1.22 W978 (ops-v1): does a text step of a step segment need a separator space in front of it? Same rule as a
    ' new segment in Plan(): something was typed before in this dictation, in the same field, and it does not end with
    ' white space.
    Friend Function PreviousNeedsSpace(sessionTag As String, focus As String) As Boolean
        SyncLock gate
            If If(sessionTag, "") <> session Then Return False
            If curFocus.Length > 0 AndAlso Not SameField(curFocus, focus) Then Return False
            If curTyped.Length > 0 Then Return Not System.Char.IsWhiteSpace(curTyped(curTyped.Length - 1))
            Return anyTyped AndAlso Not prevEndsSpace
        End SyncLock
    End Function

    ' 2.1.22 W978: an older or already final segment of this dictation (never executed twice).
    Friend Function IsClosed(sessionTag As String, seg As Integer) As Boolean
        SyncLock gate
            If If(sessionTag, "") <> session Then Return False
            Return seg < curSeg OrElse (seg = curSeg AndAlso (curFinal OrElse curDropped))
        End SyncLock
    End Function

    ' 2.1.22 W978: a step segment was executed outside this typer. Record it as the current, final segment so later
    ' segments (with or without steps) know what came before: tail = our text in this field now ("" = unknown, e.g.
    ' the cursor stayed somewhere inside the text), focus = the field it went to.
    Friend Sub CommitExternal(sessionTag As String, seg As Integer, tail As String, focus As String)
        SyncLock gate
            If If(sessionTag, "") <> session Then
                anyTyped = False
                prevEndsSpace = False
            End If
            session = If(sessionTag, "")
            If seg > curSeg Then curSeg = seg
            anyTyped = tail.Length > 0
            prevEndsSpace = tail.Length > 0 AndAlso System.Char.IsWhiteSpace(tail(tail.Length - 1))
            curTyped = If(tail.Length > 0, tail.Substring(tail.Length - 1), "")      ' only the last character matters
            curBase = curTyped.Length
            curFocus = If(focus, "")
            curSeparator = ""
            curFinal = True
            curDropped = False
        End SyncLock
    End Sub

    ' W951: the waiting rest of a segment was not typed because another field has the focus now: later updates of
    ' that segment are skipped too (only when it is the current segment of this typer).
    Public Sub MarkDropped(sessionTag As String, seg As Integer)
        SyncLock gate
            If If(sessionTag, "") = session AndAlso seg = curSeg Then curDropped = True
        End SyncLock
    End Sub
End Class

' Result of one Send: Complete, or how far it got before it stopped.
Friend NotInheritable Class DictationSendResult
    Public Property Complete As Boolean
    Public Property BackspacesDone As Integer
    Public Property UnitsDone As Integer               ' UTF-16 units of plan.Text that were typed
    Public Property Reason As String = ""              ' modifier | ownwindow | focus | input (W951) | stopped | sendinput
End Class

' SendInput executor. Unicode keystrokes for text (VK_PACKET), VK_RETURN for an allowed line break, VK_BACK for
' corrections.
Friend Module DictationKeys
    Private Const INPUT_KEYBOARD As UInteger = 1UI
    Private Const KEYEVENTF_KEYUP As UInteger = 2UI
    Private Const KEYEVENTF_UNICODE As UInteger = 4UI
    Private Const VK_BACK As UShort = &H8US
    Private Const VK_RETURN As UShort = &HDUS
    Private Const VK_LWIN As Integer = &H5B
    Private Const VK_RWIN As Integer = &H5C
    Private Const MaxEventsPerBatch As Integer = 64

    <System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)>
    Private Structure KEYBDINPUT
        Public wVk As UShort
        Public wScan As UShort
        Public dwFlags As UInteger
        Public time As UInteger
        Public dwExtraInfo As System.IntPtr
    End Structure

    ' INPUT is a union of MOUSEINPUT (the largest member), KEYBDINPUT and HARDWAREINPUT: pad to the mouse size.
    <System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)>
    Private Structure INPUT
        Public type As UInteger
        Public ki As KEYBDINPUT
        Public padding1 As Long
    End Structure

    <System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)>
    Private Structure GUIRECT
        Public left As Integer
        Public top As Integer
        Public right As Integer
        Public bottom As Integer
    End Structure

    <System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)>
    Private Structure GUITHREADINFO
        Public cbSize As Integer
        Public flags As Integer
        Public hwndActive As System.IntPtr
        Public hwndFocus As System.IntPtr
        Public hwndCapture As System.IntPtr
        Public hwndMenuOwner As System.IntPtr
        Public hwndMoveSize As System.IntPtr
        Public hwndCaret As System.IntPtr
        Public rcCaret As GUIRECT
    End Structure

    <System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)>
    Private Structure LASTINPUTINFO
        Public cbSize As UInteger
        Public dwTime As UInteger
    End Structure

    <System.Runtime.InteropServices.DllImport("user32.dll", SetLastError:=True)>
    Private Function SendInput(count As UInteger, inputs As INPUT(), size As Integer) As UInteger
    End Function

    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function GetForegroundWindow() As System.IntPtr
    End Function

    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function GetWindowThreadProcessId(hwnd As System.IntPtr, ByRef processId As UInteger) As UInteger
    End Function

    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function GetGUIThreadInfo(threadId As UInteger, ByRef info As GUITHREADINFO) As Boolean
    End Function

    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function GetLastInputInfo(ByRef info As LASTINPUTINFO) As Boolean
    End Function

    Private lastOwnInput As UInteger                   ' tick of our last keystroke (0 = none yet)
    Private inputGeneration As Long

    Private Function Key(vk As UShort, scan As UShort, flags As UInteger) As INPUT
        Return New INPUT With {.type = INPUT_KEYBOARD, .ki = New KEYBDINPUT With {.wVk = vk, .wScan = scan, .dwFlags = flags}}
    End Function

    ' S3-2: the field that has the focus = foreground window + focused control of its thread. When the person used the
    ' keyboard or mouse since our last keystroke (they may have clicked another field inside the same control, e.g. a
    ' browser page), the key changes too, so no earlier text is deleted.
    Friend Function FocusKey() As String
        Dim fg As System.IntPtr = GetForegroundWindow()
        Dim focus As System.IntPtr = System.IntPtr.Zero
        Dim pid As UInteger
        Dim tid As UInteger = GetWindowThreadProcessId(fg, pid)
        If tid <> 0UI Then
            Dim info As New GUITHREADINFO With {.cbSize = System.Runtime.InteropServices.Marshal.SizeOf(GetType(GUITHREADINFO))}
            If GetGUIThreadInfo(tid, info) Then focus = info.hwndFocus
        End If
        If ConsumePersonInput() Then inputGeneration += 1
        Dim place As String = fg.ToInt64().ToString(System.Globalization.CultureInfo.InvariantCulture) & ":" &
               focus.ToInt64().ToString(System.Globalization.CultureInfo.InvariantCulture)
        Dim generation As String = inputGeneration.ToString(System.Globalization.CultureInfo.InvariantCulture)
        SyncLock identityGate
            If identityFor <> place & ":" & generation Then
                identity = ReadIdentity.Invoke()
                identityFor = place & ":" & generation
            End If
            Return place & "#" & If(identity.Length = 0, "?", identity) & ":" & generation
        End SyncLock
    End Function

    ' 2.1.28 (P44-P001 / P44-P003 sibling for dictation): all fields of a web page share one window handle, so after a
    ' click into another field of the page the rest of a sentence went there. The identity of the focused element is read
    ' again only when the window, the control or an input of the person changed, not for every batch of our own keys.
    Private ReadOnly identityGate As New Object()
    Private identityFor As String = ""
    Private identity As String = ""
    Friend Property ReadIdentity As System.Func(Of String) =
        Function()
            Dim read As SelectionResult = SelectionReader.ReadTwice("F"c)
            Return If(read Is Nothing, "", read.ElementId)
        End Function

    ' 2.1.20 W951 round 2 (F1): the field (foreground window + focused control) WITHOUT the input counter and without
    ' consuming the person's input (for other key paths, e.g. the 'Ersetzen' paste-back).
    Friend Function FieldNow() As String
        Dim fg As System.IntPtr = GetForegroundWindow()
        Dim focus As System.IntPtr = System.IntPtr.Zero
        Dim pid As UInteger
        Dim tid As UInteger = GetWindowThreadProcessId(fg, pid)
        If tid <> 0UI Then
            Dim info As New GUITHREADINFO With {.cbSize = System.Runtime.InteropServices.Marshal.SizeOf(GetType(GUITHREADINFO))}
            If GetGUIThreadInfo(tid, info) Then focus = info.hwndFocus
        End If
        Return fg.ToInt64().ToString(System.Globalization.CultureInfo.InvariantCulture) & ":" &
               focus.ToInt64().ToString(System.Globalization.CultureInfo.InvariantCulture)
    End Function

    ' True once per input of the person after our own last keystroke (the input is then counted as seen).
    Private Function ConsumePersonInput() As Boolean
        Dim info As New LASTINPUTINFO With {.cbSize = CUInt(System.Runtime.InteropServices.Marshal.SizeOf(GetType(LASTINPUTINFO)))}
        If Not GetLastInputInfo(info) Then Return False
        If lastOwnInput = 0UI Then
            lastOwnInput = info.dwTime
            Return False
        End If
        Dim delta As Long = CLng(info.dwTime) - CLng(lastOwnInput)
        If delta < 0 Then delta += 4294967296L                                  ' tick wrap after 49.7 days
        If delta = 0 Then Return False
        lastOwnInput = info.dwTime
        Return True
    End Function

    Private Sub NoteOwnInput()
        Dim info As New LASTINPUTINFO With {.cbSize = CUInt(System.Runtime.InteropServices.Marshal.SizeOf(GetType(LASTINPUTINFO)))}
        If GetLastInputInfo(info) Then lastOwnInput = info.dwTime
    End Sub

    ' The person holds Ctrl, Alt or the Windows key: typing now would become a shortcut (e.g. Ctrl+Enter = send).
    Friend Function ModifierHeld() As Boolean
        For Each vk As Integer In {Native.VK_CONTROL, Native.VK_MENU, VK_LWIN, VK_RWIN}
            If (Native.GetAsyncKeyState(vk) And &H8000S) <> 0 Then Return True
        Next
        Return False
    End Function

    ' 2.1.16 (W911 check S3-1): Ask Inky never types into its own windows (e.g. the set-up/connect question: a dictated
    ' line break would answer "Ja"). Own window in front, or a window of ours is about to come to the front
    ' (WindowFront.PauseTyping) = pause, like a held modifier.
    Friend Function OwnWindowInFront() As Boolean
        Dim fg As System.IntPtr = GetForegroundWindow()
        If fg = System.IntPtr.Zero Then Return False
        Dim pid As UInteger
        If GetWindowThreadProcessId(fg, pid) = 0UI Then Return False
        Return CLng(pid) = CLng(System.Environment.ProcessId)
    End Function

    ' "" = may type; else the reason for the pause (modifier | ownwindow).
    Friend Function PauseReason() As String
        If ModifierHeld() Then Return "modifier"
        If WindowFront.TypingHeld() OrElse OwnWindowInFront() Then Return "ownwindow"
        Return ""
    End Function

    Friend Function TypingPaused() As Boolean
        Return PauseReason().Length > 0
    End Function

    ' One visible step: a backspace (units 0) or one character (units = its UTF-16 length), with its key events.
    Friend NotInheritable Class Stroke
        Public IsBack As Boolean
        Public Units As Integer
        Public Keys As New System.Collections.Generic.List(Of System.Tuple(Of UShort, UShort, UInteger))()
    End Class

    Friend Function Strokes(p As DictationPlan) As System.Collections.Generic.List(Of Stroke)
        Dim list As New System.Collections.Generic.List(Of Stroke)()
        For i As Integer = 1 To p.Backspaces
            Dim s As New Stroke With {.IsBack = True}
            s.Keys.Add(System.Tuple.Create(VK_BACK, 0US, 0UI))
            s.Keys.Add(System.Tuple.Create(VK_BACK, 0US, KEYEVENTF_KEYUP))
            list.Add(s)
        Next
        ' 2.1.22 W978: one stroke per chord (all its key events together, never split). Counted like a backspace: it is
        ' only sent while the field is the same AND the person did not type or click since the plan (SendCore "input").
        For Each chord As String In p.Chords
            Dim s As New Stroke With {.IsBack = True}
            s.Keys.AddRange(ChordKeys(chord))
            list.Add(s)
        Next
        Dim text As String = p.Text
        Dim j As Integer = 0
        While j < text.Length
            Dim ch As Char = text(j)
            Dim s As New Stroke()
            If System.Char.IsHighSurrogate(ch) AndAlso j + 1 < text.Length AndAlso System.Char.IsLowSurrogate(text(j + 1)) Then
                s.Units = 2
                For Each unit As Char In {ch, text(j + 1)}
                    s.Keys.Add(System.Tuple.Create(0US, System.Convert.ToUInt16(unit), KEYEVENTF_UNICODE))
                Next
                For Each unit As Char In {ch, text(j + 1)}
                    s.Keys.Add(System.Tuple.Create(0US, System.Convert.ToUInt16(unit), KEYEVENTF_UNICODE Or KEYEVENTF_KEYUP))
                Next
                list.Add(s)
                j += 2
                Continue While
            End If
            s.Units = 1
            j += 1
            Dim code As Integer = System.Convert.ToInt32(ch)
            If ch = vbLf(0) AndAlso p.Enter Then
                s.Keys.Add(System.Tuple.Create(VK_RETURN, 0US, 0UI))
                s.Keys.Add(System.Tuple.Create(VK_RETURN, 0US, KEYEVENTF_KEYUP))
            ElseIf ch = vbLf(0) OrElse ch = vbTab(0) Then
                s.Keys.Add(System.Tuple.Create(0US, 32US, KEYEVENTF_UNICODE))       ' line break without Enter: space
                s.Keys.Add(System.Tuple.Create(0US, 32US, KEYEVENTF_UNICODE Or KEYEVENTF_KEYUP))
            ElseIf code < &H20 OrElse (code >= &H7F AndAlso code <= &H9F) OrElse System.Char.IsSurrogate(ch) Then
                ' never typed (Sanitize removed it already; defence in depth)
            Else
                s.Keys.Add(System.Tuple.Create(0US, System.Convert.ToUInt16(ch), KEYEVENTF_UNICODE))
                s.Keys.Add(System.Tuple.Create(0US, System.Convert.ToUInt16(ch), KEYEVENTF_UNICODE Or KEYEVENTF_KEYUP))
            End If
            list.Add(s)
        End While
        Return list
    End Function

    ' 2.1.22 W978 (ops-v1, contract section 5.1): the ONLY key sequences an op can produce, fixed here. Nothing from the
    ' Helper or the model becomes a key code. Modifiers are pressed and released inside the same stroke.
    Private Const VK_SHIFT As UShort = &H10US
    Private Const VK_CONTROL_KEY As UShort = &H11US
    Private Const VK_MENU_KEY As UShort = &H12US
    Private Const VK_END As UShort = &H23US
    Private Const VK_HOME As UShort = &H24US
    Private Const VK_LEFT As UShort = &H25US
    Private Const VK_RIGHT As UShort = &H27US
    Private Const KEYEVENTF_EXTENDEDKEY As UInteger = 1UI

    Friend Function ChordKeys(chord As String) As System.Collections.Generic.List(Of System.Tuple(Of UShort, UShort, UInteger))
        Dim keys As New System.Collections.Generic.List(Of System.Tuple(Of UShort, UShort, UInteger))()
        Dim mods As New System.Collections.Generic.List(Of UShort)()
        Dim main As UShort
        Dim ext As UInteger = KEYEVENTF_EXTENDEDKEY
        Select Case chord
            Case DictationOps.ChordEnter : main = VK_RETURN : ext = 0UI
            Case DictationOps.ChordSoftBreak : mods.Add(VK_SHIFT) : main = VK_RETURN : ext = 0UI
            Case DictationOps.ChordCellBreak : mods.Add(VK_MENU_KEY) : main = VK_RETURN : ext = 0UI
            Case DictationOps.ChordWordLeft : mods.Add(VK_CONTROL_KEY) : main = VK_LEFT
            Case DictationOps.ChordWordRight : mods.Add(VK_CONTROL_KEY) : main = VK_RIGHT
            Case DictationOps.ChordLineStart : main = VK_HOME
            Case DictationOps.ChordLineEnd : main = VK_END
            Case DictationOps.ChordLeft : main = VK_LEFT
            Case DictationOps.ChordRight : main = VK_RIGHT
            Case DictationOps.ChordSelectLeft : mods.Add(VK_SHIFT) : main = VK_LEFT
            Case Else
                Return keys                              ' unknown chord: nothing at all
        End Select
        For Each m As UShort In mods
            keys.Add(System.Tuple.Create(m, 0US, 0UI))
        Next
        keys.Add(System.Tuple.Create(main, 0US, ext))
        keys.Add(System.Tuple.Create(main, 0US, ext Or KEYEVENTF_KEYUP))
        For k As Integer = mods.Count - 1 To 0 Step -1
            keys.Add(System.Tuple.Create(mods(k), 0US, KEYEVENTF_KEYUP))
        Next
        Return keys
    End Function

    ' 2.1.22 W978 round 2 (S2-1, decision main): which line break the focused field takes safely when the person did
    ' NOT enable "Enter sends". Shift+Enter submits or executes in terminals, single-line web inputs, address bars and
    ' the Run box, and leaves the cell in Excel. So: Excel -> Alt+Enter (line break in the cell); known multi-line
    ' targets -> Shift+Enter; everything else (terminals, single-line edits, dialogs, unknown) -> a space.
    ' Pure part (testable): window classes, the focused control's class and style, and the UI Automation control type.
    Private Const ES_MULTILINE As Integer = &H4
    Private Const ES_WANTRETURN As Integer = &H1000
    Private ReadOnly ConsoleClasses As String() = {"ConsoleWindowClass", "CASCADIA_HOSTING_WINDOW_CLASS", "PuTTY", "mintty", "VirtualConsoleClass", "TMobaXtermForm"}
    Private ReadOnly EditClasses As String() = {"Edit", "RichEdit20W", "RichEdit20A", "RICHEDIT50W", "RichEditD2DPT", "RICHEDIT60W"}
    Private ReadOnly WebFocusClasses As String() = {"Chrome_RenderWidgetHostHWND", "MozillaWindowClass", "Windows.UI.Core.CoreWindow", "Internet Explorer_Server"}

    Friend Function LineBreakKindFor(foregroundClass As String, focusClass As String, focusStyle As Integer, uiaControlType As String) As String
        Dim fg As String = If(foregroundClass, ""), fc As String = If(focusClass, "")
        If System.Array.IndexOf(ConsoleClasses, fg) >= 0 OrElse System.Array.IndexOf(ConsoleClasses, fc) >= 0 Then Return DictationOps.LineSpace
        If fg = "XLMAIN" Then Return DictationOps.LineCell                        ' Excel (cell or formula bar)
        If fc = "_WwG" Then Return DictationOps.LineSoft                          ' Word document, Outlook mail body
        If System.Array.IndexOf(EditClasses, fc) >= 0 Then
            ' R2-1: a multi-line edit inside a dialog (#32770) without ES_WANTRETURN passes Enter to the dialog's default
            ' button (OK/Send) -> a space there.
            Dim multi As Boolean = (focusStyle And ES_MULTILINE) <> 0
            Dim dialogSafe As Boolean = fg <> "#32770" OrElse (focusStyle And ES_WANTRETURN) <> 0
            Return If(multi AndAlso dialogSafe, DictationOps.LineSoft, DictationOps.LineSpace)
        End If
        ' Browsers, WebView2 (new Outlook, Teams), UWP: only an editable document (contenteditable, rich text area)
        ' counts as multi-line. UI Automation cannot tell a <textarea> from an <input>: those get the space.
        If uiaControlType = "Document" Then Return DictationOps.LineSoft
        Return DictationOps.LineSpace
    End Function

    <System.Runtime.InteropServices.DllImport("user32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode)>
    Private Function GetClassNameW(hWnd As System.IntPtr, buffer As System.Text.StringBuilder, size As Integer) As Integer
    End Function

    <System.Runtime.InteropServices.DllImport("user32.dll", EntryPoint:="GetWindowLongW")>
    Private Function GetWindowLongW(hWnd As System.IntPtr, index As Integer) As Integer
    End Function

    Private Function ClassOf(hwnd As System.IntPtr) As String
        If hwnd = System.IntPtr.Zero Then Return ""
        Dim sb As New System.Text.StringBuilder(256)
        Return If(GetClassNameW(hwnd, sb, sb.Capacity) > 0, sb.ToString(), "")
    End Function

    ' Live: foreground window class, focused control class + style, and (only when needed) the UI Automation control
    ' type of the focused element, read with a short limit, twice at most (a hanging app must not stop the dictation).
    Friend Function LineBreakKind() As String
        Try
            Dim fg As System.IntPtr = GetForegroundWindow()
            Dim focus As System.IntPtr = System.IntPtr.Zero
            Dim pid As UInteger
            Dim tid As UInteger = GetWindowThreadProcessId(fg, pid)
            If tid <> 0UI Then
                Dim info As New GUITHREADINFO With {.cbSize = System.Runtime.InteropServices.Marshal.SizeOf(GetType(GUITHREADINFO))}
                If GetGUIThreadInfo(tid, info) Then focus = info.hwndFocus
            End If
            Dim fgClass As String = ClassOf(fg), focusClass As String = ClassOf(focus)
            Dim style As Integer = If(focus = System.IntPtr.Zero, 0, GetWindowLongW(focus, -16))
            Dim quick As String = LineBreakKindFor(fgClass, focusClass, style, "")
            If quick <> DictationOps.LineSpace OrElse System.Array.IndexOf(ConsoleClasses, fgClass) >= 0 OrElse
               System.Array.IndexOf(EditClasses, focusClass) >= 0 Then Return quick
            ' 2.1.26 W1040 (BUG-18405): UI Automation only in the separate reader process, never in Ask Inky itself.
            Dim read As SelectionResult = SelectionReader.ReadTwice("K"c)
            Dim uia As String = If(read Is Nothing, "", read.Text)
            Return LineBreakKindFor(fgClass, focusClass, style, uia)
        Catch
            Return DictationOps.LineSpace
        End Try
    End Function
    ' The keystrokes of one plan, in order. Pure (testable).
    Friend Function Build(p As DictationPlan) As System.Collections.Generic.List(Of System.Tuple(Of UShort, UShort, UInteger))
        Dim keys As New System.Collections.Generic.List(Of System.Tuple(Of UShort, UShort, UInteger))()
        For Each s As Stroke In Strokes(p)
            keys.AddRange(s.Keys)
        Next
        Return keys
    End Function

    ' Sends the plan in small batches with the real keyboard (SendInput). The rules are in SendCore.
    Friend Function Send(p As DictationPlan, stopRequested As System.Func(Of Boolean), focusNow As System.Func(Of String)) As DictationSendResult
        Return SendCore(p, stopRequested, focusNow, AddressOf PauseReason, AddressOf InjectKeys,
                        Sub(ms As Integer) System.Threading.Thread.Sleep(ms))
    End Function

    ' The real injection of one batch: number of key events Windows accepted (SendInput inserts them in order).
    Private Function InjectKeys(keys As System.Collections.Generic.List(Of System.Tuple(Of UShort, UShort, UInteger))) As Integer
        If keys.Count = 0 Then Return 0
        Dim batch(keys.Count - 1) As INPUT
        For i As Integer = 0 To keys.Count - 1
            batch(i) = Key(keys(i).Item1, keys(i).Item2, keys(i).Item3)
        Next
        Dim sent As UInteger = SendInput(CUInt(batch.Length), batch, System.Runtime.InteropServices.Marshal.SizeOf(GetType(INPUT)))
        NoteOwnInput()
        Return CInt(System.Math.Min(sent, CUInt(batch.Length)))
    End Function

    ' Before EVERY batch (S3-3, S3-4, S3-2): stop requested -> end at once and drop the rest; a modifier key held or an
    ' Ask Inky window in front (S3-1) -> wait up to 2 s, then end. 2.1.20 W951 (P43-P010): AFTER that wait and before
    ' every batch the field is compared with the one the plan was made for: a backspace batch needs the same field AND
    ' no input of the person (full focus key, as before); a text batch needs the same field (window + control). Another
    ' field -> end with "focus" (the receiver drops the rest of the segment). A batch never splits a character or a key
    ' press. (P43-P013): when Windows accepts only part of a batch, every keystroke whose first key event was accepted
    ' counts as typed (its missing key events are sent to finish it, never the whole character again); only the
    ' keystrokes that did not start are left for the retry.
    ' Seams (self-test): pauseNow, inject (returns the number of accepted key events), sleepMs. No real key is sent
    ' unless inject is the real one.
    Friend Function SendCore(p As DictationPlan, stopRequested As System.Func(Of Boolean), focusNow As System.Func(Of String),
                             pauseNow As System.Func(Of String),
                             inject As System.Func(Of System.Collections.Generic.List(Of System.Tuple(Of UShort, UShort, UInteger)), Integer),
                             sleepMs As System.Action(Of Integer)) As DictationSendResult
        Dim r As New DictationSendResult()
        If p Is Nothing OrElse p.IsEmpty Then
            r.Complete = True
            Return r
        End If
        Dim inv As System.Globalization.CultureInfo = System.Globalization.CultureInfo.InvariantCulture
        Dim all = Strokes(p)
        Dim index As Integer = 0
        While index < all.Count
            If stopRequested IsNot Nothing AndAlso stopRequested() Then
                r.Reason = "stopped"
                Return r
            End If
            Dim waited As Integer = 0
            Dim pause As String = If(pauseNow Is Nothing, "", pauseNow())
            While pause.Length > 0
                If waited >= 2000 OrElse (stopRequested IsNot Nothing AndAlso stopRequested()) Then
                    r.Reason = pause
                    Return r
                End If
                If sleepMs IsNot Nothing Then sleepMs(50)
                waited += 50
                pause = If(pauseNow Is Nothing, "", pauseNow())
            End While
            If focusNow IsNot Nothing Then
                Dim nowKey As String = focusNow()
                If Not DictationTyper.SameField(nowKey, p.NextFocus) Then
                    r.Reason = "focus"                         ' another field: the rest of the segment is dropped
                    Return r
                End If
                If all(index).IsBack AndAlso nowKey <> p.NextFocus Then
                    r.Reason = "input"                         ' same field, but the person typed/clicked: no backspace
                    Return r
                End If
            End If
            Dim keys As New System.Collections.Generic.List(Of System.Tuple(Of UShort, UShort, UInteger))()
            Dim last As Integer = index
            While last < all.Count AndAlso (keys.Count = 0 OrElse keys.Count + all(last).Keys.Count <= MaxEventsPerBatch) AndAlso
                  (last = index OrElse all(last).IsBack = all(index).IsBack)
                keys.AddRange(all(last).Keys)
                last += 1
            End While
            If keys.Count > 0 Then
                Dim sent As Integer = System.Math.Max(0, System.Math.Min(inject(keys), keys.Count))
                If sent < keys.Count Then
                    ClientLog.Write("dictation.sendinput.partial sent=" & sent.ToString(inv) & " of=" & keys.Count.ToString(inv))
                    Dim pos As Integer = 0
                    For k As Integer = index To last - 1
                        Dim n As Integer = all(k).Keys.Count
                        If n = 0 Then                                  ' nothing to send for it (defence path)
                            r.UnitsDone += all(k).Units
                            Continue For
                        End If
                        If sent <= pos Then Exit For                  ' this keystroke did not start: left for the retry
                        If sent < pos + n Then
                            ' started but not finished (e.g. key down without key up): finish it, never type it again
                            Dim rest = all(k).Keys.GetRange(sent - pos, pos + n - sent)
                            If inject(rest) <> rest.Count Then ClientLog.Write("dictation.sendinput.unfinished")
                        End If
                        If all(k).IsBack Then r.BackspacesDone += 1 Else r.UnitsDone += all(k).Units
                        pos += n
                    Next
                    r.Reason = "sendinput"
                    Return r
                End If
            End If
            For k As Integer = index To last - 1
                If all(k).IsBack Then r.BackspacesDone += 1 Else r.UnitsDone += all(k).Units
            Next
            index = last
        End While
        r.Complete = True
        Return r
    End Function
End Module
