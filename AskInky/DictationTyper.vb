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
Friend NotInheritable Class DictationPlan
    Public Property Backspaces As Integer
    Public Property Text As String = ""
    Public Property Enter As Boolean                ' "\n" -> VK_RETURN (only when the person allowed it)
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

    Public ReadOnly Property IsEmpty As Boolean
        Get
            Return Backspaces = 0 AndAlso Text.Length = 0
        End Get
    End Property
End Class

Friend NotInheritable Class DictationTyper
    Public Const MaxBackspaces As Integer = 300
    Public Const MaxCodePoints As Integer = 2000    ' same unit and limit as the Helper (code points of the text)

    Private session As String = ""
    Private curSeg As Integer
    Private curTyped As String = ""        ' what this segment typed so far (logical)
    Private curBase As Integer             ' curTyped(0..curBase-1) is in another field or out of reach: never deleted
    Private curFocus As String = ""
    Private curSeparator As String         ' Nothing until the segment has text
    Private curFinal As Boolean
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
            anyTyped = False
            prevEndsSpace = False
        End SyncLock
    End Sub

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
            Dim previousTyped As Boolean = anyTyped
            Dim previousSpace As Boolean = prevEndsSpace
            focus = If(focus, "")
            If p.Session <> session Then
                typed = "" : base = 0 : window = "" : separator = Nothing : final = False : current = 0 : previousTyped = False
                previousSpace = False
            End If
            If seg < current OrElse (seg = current AndAlso final) Then
                p.Seg = -1                                  ' old or closed segment: nothing to do
                Return p
            End If
            If seg > current Then
                previousTyped = previousTyped OrElse typed.Length > 0
                ' 2.1.18 W925 (BUG-14486): after a dictated line break ("Enter" at the end of a segment) the next
                ' segment starts on the new line without a leading space.
                If typed.Length > 0 Then previousSpace = System.Char.IsWhiteSpace(typed(typed.Length - 1))
                typed = "" : base = 0 : window = focus : separator = Nothing : final = False
            End If
            text = Sanitize(text, enterForNewline)
            If separator Is Nothing AndAlso text.Length > 0 Then separator = SeparatorFor(previousTyped AndAlso Not previousSpace, text)
            p.PreviousEndsSpace = previousSpace
            Dim desired As String = If(separator, "") & text
            If window <> focus Then
                base = typed.Length                         ' the focus moved: nothing typed before may be deleted
                window = focus
            End If
            Dim keep As Integer = System.Math.Max(CommonPrefix(typed, desired), base)
            If CodePoints(typed.Substring(keep)) > MaxBackspaces Then
                base = typed.Length
                keep = typed.Length
            End If
            p.Typed = typed
            p.Keep = keep
            p.Backspaces = CodePoints(typed.Substring(keep))
            p.Text = If(keep < desired.Length, desired.Substring(keep), "")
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
        End SyncLock
    End Sub

    ' Only part of the plan reached the field (modifier held, focus changed, "Aus"). Record exactly what was typed and
    ' never delete any of it later (base = everything); the next update continues after it.
    Public Sub CommitPartial(p As DictationPlan, backspacesDone As Integer, unitsDone As Integer)
        If p Is Nothing OrElse p.Seg < 0 OrElse (backspacesDone <= 0 AndAlso unitsDone <= 0) Then Return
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
            curBase = now.Length
            curFocus = p.NextFocus
            curSeparator = p.NextSeparator
            curFinal = False                               ' the rest of the segment may still come
        End SyncLock
    End Sub
End Class

' Result of one Send: Complete, or how far it got before it stopped.
Friend NotInheritable Class DictationSendResult
    Public Property Complete As Boolean
    Public Property BackspacesDone As Integer
    Public Property UnitsDone As Integer               ' UTF-16 units of plan.Text that were typed
    Public Property Reason As String = ""              ' modifier | ownwindow | focus | stopped | sendinput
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
        Return fg.ToInt64().ToString(System.Globalization.CultureInfo.InvariantCulture) & ":" &
               focus.ToInt64().ToString(System.Globalization.CultureInfo.InvariantCulture) & ":" &
               inputGeneration.ToString(System.Globalization.CultureInfo.InvariantCulture)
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

    ' The keystrokes of one plan, in order. Pure (testable).
    Friend Function Build(p As DictationPlan) As System.Collections.Generic.List(Of System.Tuple(Of UShort, UShort, UInteger))
        Dim keys As New System.Collections.Generic.List(Of System.Tuple(Of UShort, UShort, UInteger))()
        For Each s As Stroke In Strokes(p)
            keys.AddRange(s.Keys)
        Next
        Return keys
    End Function

    ' Sends the plan in small batches. Before EVERY batch (S3-3, S3-4, S3-2): stop requested -> end at once and drop
    ' the rest; a modifier key held or an Ask Inky window in front (S3-1) -> wait up to 2 s, then end; a backspace batch while another field has the focus
    ' than the one the plan was made for -> end. A batch never splits a character or a key press.
    Friend Function Send(p As DictationPlan, stopRequested As System.Func(Of Boolean), focusNow As System.Func(Of String)) As DictationSendResult
        Dim r As New DictationSendResult()
        If p Is Nothing OrElse p.IsEmpty Then
            r.Complete = True
            Return r
        End If
        Dim all = Strokes(p)
        Dim size As Integer = System.Runtime.InteropServices.Marshal.SizeOf(GetType(INPUT))
        Dim index As Integer = 0
        While index < all.Count
            If stopRequested IsNot Nothing AndAlso stopRequested() Then
                r.Reason = "stopped"
                Return r
            End If
            Dim waited As Integer = 0
            Dim pause As String = PauseReason()
            While pause.Length > 0
                If waited >= 2000 OrElse (stopRequested IsNot Nothing AndAlso stopRequested()) Then
                    r.Reason = pause
                    Return r
                End If
                System.Threading.Thread.Sleep(50)
                waited += 50
                pause = PauseReason()
            End While
            If all(index).IsBack AndAlso focusNow IsNot Nothing AndAlso focusNow() <> p.NextFocus Then
                r.Reason = "focus"
                Return r
            End If
            Dim batch As New System.Collections.Generic.List(Of INPUT)()
            Dim last As Integer = index
            While last < all.Count AndAlso (batch.Count = 0 OrElse batch.Count + all(last).Keys.Count <= MaxEventsPerBatch) AndAlso
                  (last = index OrElse all(last).IsBack = all(index).IsBack)
                For Each k In all(last).Keys
                    batch.Add(Key(k.Item1, k.Item2, k.Item3))
                Next
                last += 1
            End While
            If batch.Count > 0 Then
                Dim sent As UInteger = SendInput(CUInt(batch.Count), batch.ToArray(), size)
                NoteOwnInput()
                If sent <> CUInt(batch.Count) Then
                    ClientLog.Write("dictation.sendinput.partial sent=" & sent.ToString(System.Globalization.CultureInfo.InvariantCulture) &
                                    " of=" & batch.Count.ToString(System.Globalization.CultureInfo.InvariantCulture))
                    r.Reason = "sendinput"
                    Return r                                  ' unknown how much arrived: nothing of this batch counted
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
