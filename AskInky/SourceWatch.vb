' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: SourceWatch.vb
' Purpose: Can the person have marked another place in the program a text came from, since the text was read?
' Architecture: one chain of looks from the reading to the paste command (FrontChain), made by a thread of its own.
' Notes: Red Ink License and Ask Inky third-party attributions are embedded in LICENSE.txt.
' =============================================================================
' 2.1.38 (W1040). Two facts make the proof:
'   While Ask Inky reads or writes, the source program is in front because of us: nobody used keyboard, mouse button, touch or pen.
'   In between: the source program was not in front at all. All its windows count: its search window can change the marked place too.
' A gap in the looks is no proof, except when the last input of all was before the gap: without an input nobody marks anything.
' Windows tells only WHEN the last input was (GetLastInputInfo), never what it was. The state of a key is never asked for and nothing listens to
' the keyboard.
' 2.1.39 (decision of 27.12.2026): people move the mouse away after a click, and a movement alone marks nothing. A new time together with a new
' place of the pointer is a movement, unless one of the five mouse buttons was used. The buttons are asked for only while Ask Inky reads or
' writes and in the short wait before. A new time without a new place (a key, the wheel) counts. A movement can hide a key: so after a movement
' the marked text and its place are read once more right before the paste (SelectionService). What stays open is a key in the moment after that.
' The event of Windows (EVENT_SYSTEM_FOREGROUND) only adds visits: it does not come for every change (seen after AttachThreadInput).
Friend NotInheritable Class FrontChain
    Friend Const LongestGap As Long = 300        ' ms; nobody goes there, marks a text and comes back in that time
    Friend Const LongestStep As Long = 15000     ' ms; reading or writing never takes longer: then the looks end
    Private ReadOnly source As UInteger
    Private ReadOnly own As UInteger
    Private last As Long
    Private broken As Boolean
    Private visited As Boolean
    Private touched As Boolean                   ' somebody used keyboard or mouse during our own step
    Private worst As Long
    Private quietGaps As Integer                 ' gaps without any input
    Private looks As Integer
    Private ourStep As Boolean = True            ' Ask Inky reads or writes
    Private writing As Boolean
    Private stepBegan As Long
    Private inputs As Integer                    ' of LastInput.Look, known up to here
    Private readTook As Long

    Friend Sub New(sourceProcess As UInteger, ownProcess As UInteger, inputsNow As Integer, now As Long)
        source = sourceProcess
        own = ownProcess
        inputs = inputsNow
        last = now
        stepBegan = now
    End Sub

    ' The time of the last input is asked for only in our own steps.
    Friend ReadOnly Property NeedsInput As Boolean
        Get
            SyncLock Me
                Return ourStep
            End SyncLock
        End Get
    End Property

    ' One look, made between the times before and after. Counted is the longest time that can lie between two looks, also when the
    ' thread is held up in the middle of one. process = 0: Windows named no window; that is no look, so the gap grows.
    ' lastInput = asked for the time of the last input, only when there is a gap.
    Friend Sub See(process As UInteger, inputsNow As Integer, before As Long, after As Long, Optional lastInput As System.Func(Of Long) = Nothing)
        SyncLock Me
            worst = System.Math.Max(worst, after - last)
            Dim there As Boolean = process = source, ours As Boolean = process = own
            If after - last > LongestGap Then
                Dim time As Long = If(lastInput Is Nothing, -1L, lastInput())
                If time >= 0 AndAlso time < last - SourceWatch.TimeStep Then quietGaps += 1 Else broken = True
            End If
            If ourStep Then
                ' Our own step ends when it takes too long or when a third program is in front: then nothing is proven.
                If after - stepBegan > LongestStep OrElse Not (there OrElse ours OrElse process = 0UI) Then broken = True
                ' While we write, every input counts. While we read, until the first look with Ask Inky in front.
                If inputsNow <> inputs Then touched = True
                inputs = inputsNow
            End If
            If process = 0UI Then Return
            last = before
            looks += 1
            If there AndAlso Not ourStep Then visited = True
            If ours AndAlso ourStep AndAlso Not writing Then         ' the question window is in front: from now on the source must stay behind
                ourStep = False
                readTook = after - stepBegan
            End If
        End SyncLock
    End Sub

    ' Nothing can be proven any more.
    Friend ReadOnly Property Lost As Boolean
        Get
            SyncLock Me
                Return visited OrElse touched OrElse broken
            End SyncLock
        End Get
    End Property

    ' "" = proven up to now.
    Friend Function Doubt(now As Long) As String
        SyncLock Me
            Return If(visited, "visited", If(touched, "input", If(broken OrElse now - last > LongestGap, "gap", "")))
        End SyncLock
    End Function

    ' The click on "Ersetzen": Ask Inky brings the source to the front itself.
    Friend Sub Write(inputsNow As Integer, now As Long)
        SyncLock Me
            ourStep = True : writing = True : stepBegan = now : inputs = inputsNow
        End SyncLock
    End Sub

    ' A message of Windows: the source came to the front.
    Friend Sub CameToFront()
        SyncLock Me
            If Not ourStep Then visited = True
        End SyncLock
    End Sub

    ' written: the paste command was sent, the proof is used up. Otherwise nothing was written and the chain goes on: the source may still
    ' be in front because of us, as after the reading.
    Friend Sub Finish(written As Boolean, now As Long)
        SyncLock Me
            If written Then broken = True
            If writing Then stepBegan = now
            writing = False
        End SyncLock
    End Sub

    Friend Function Told(now As Long) As String
        SyncLock Me
            Return "looks=" & looks.ToString(System.Globalization.CultureInfo.InvariantCulture) & " longest-gap-ms=" & worst.ToString(System.Globalization.CultureInfo.InvariantCulture) &
                " quiet-gaps=" & quietGaps.ToString(System.Globalization.CultureInfo.InvariantCulture) &
                " read-ms=" & readTook.ToString(System.Globalization.CultureInfo.InvariantCulture) & " write-ms=" & If(writing, now - stepBegan, 0L).ToString(System.Globalization.CultureInfo.InvariantCulture)
        End SyncLock
    End Function
End Class

' Did somebody use a key or a mouse button? Windows gives only the time of the last input. The keys Ask Inky sends itself change that time too: an
' input between the moment before our sending and a moment after it is ours, every other one is not.
Friend Module LastInput
    <System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)>
    Private Structure LASTINPUTINFO
        Public cbSize As UInteger
        Public dwTime As UInteger
    End Structure
    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function GetLastInputInfo(ByRef info As LASTINPUTINFO) As Boolean
    End Function

    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function GetCursorPos(ByRef point As System.Drawing.Point) As Boolean
    End Function

    ' The mouse and nothing else: this type is the reason why no key can be asked for here.
    Private Enum MouseButton As Integer
        Left = 1
        Right = 2
        Middle = 4
        Side1 = 5
        Side2 = 6
    End Enum
    <System.Runtime.InteropServices.DllImport("user32.dll", EntryPoint:="GetAsyncKeyState")>
    Private Function MouseButtonState(button As MouseButton) As Short
    End Function

    ' Replaced in the self-test.
    Friend At As System.Func(Of Long) = AddressOf TimeOfLast
    Friend Pointer As System.Func(Of Long) = AddressOf PlaceOfPointer
    Friend ButtonUsed As System.Func(Of Boolean) = AddressOf AnyMouseButton
    Private ReadOnly gate As New Object()
    Private seen As Long = -1
    Private place As Long = -1
    Private moves As Integer
    Private ownFrom As Long = Long.MaxValue
    Private ownUntil As Long = Long.MinValue
    Private count As Integer

    ' On the clock of SourceWatch, -1 = Windows does not tell.
    Private Function TimeOfLast() As Long
        Dim info As New LASTINPUTINFO With {.cbSize = CUInt(System.Runtime.InteropServices.Marshal.SizeOf(Of LASTINPUTINFO)())}
        If Not GetLastInputInfo(info) Then Return -1
        Dim now As Long = System.Environment.TickCount64
        Dim ago As Long = ((now And &HFFFFFFFFL) - CLng(info.dwTime)) And &HFFFFFFFFL      ' Windows counts in 32 bits
        Return now - If(ago > &H7FFFFFFFL, ago - &H100000000L, ago)
    End Function

    ' -1 = Windows does not tell: then nothing passes as a movement.
    Private Function PlaceOfPointer() As Long
        Dim point As System.Drawing.Point
        Return If(GetCursorPos(point), (CLng(point.X) + 1000000L) * 10000000L + CLng(point.Y) + 1000000L, -1L)
    End Function

    ' Held now or pressed since the last question. Every button is asked, so that the next question starts afresh.
    Private Function AnyMouseButton() As Boolean
        Dim used As Boolean = False
        For Each button As MouseButton In {MouseButton.Left, MouseButton.Right, MouseButton.Middle, MouseButton.Side1, MouseButton.Side2}
            If MouseButtonState(button) <> 0 Then used = True
        Next
        Return used
    End Function

    ' How many times an input was found so far that was neither ours nor a mere movement of the mouse. Not told = one more each time: no proof.
    Friend Function Look() As Integer
        SyncLock gate
            Dim time As Long, now As Long, tries As Integer = 0
            Do                                                     ' the time and the place of the same moment
                time = At() : now = Pointer() : tries += 1
            Loop While tries < 5 AndAlso At() <> time
            Dim ours As Boolean = time = seen OrElse (time >= ownFrom AndAlso time <= ownUntil)
            If time < 0 OrElse ButtonUsed() Then
                count += 1
            ElseIf Not ours Then
                If now >= 0 AndAlso place >= 0 AndAlso now <> place Then moves += 1 Else count += 1
            End If
            seen = time : place = now
            Return count
        End SyncLock
    End Function

    ' The movements too: after any of them the mark is read once more before the paste.
    Friend Function LookAll() As Integer
        SyncLock gate
            Return Look() + moves
        End SyncLock
    End Function

    ' Around every sending of our own keys.
    Friend Sub BeginOwn()
        SyncLock gate
            Look()                                                 ' what came before is not ours
            ownFrom = SourceWatch.Clock() : ownUntil = Long.MaxValue
        End SyncLock
    End Sub

    Friend Sub EndOwn()
        SyncLock gate
            ownUntil = SourceWatch.Clock() + SourceWatch.TimeStep
        End SyncLock
    End Sub

    ' Waits until nobody has used a key or a mouse button for a moment: the shortcut or the button is let go. A movement is not waited for.
    ' Never longer than limitMs; what comes later is noticed by the step after it.
    Friend Async Function QuietAsync(quietMs As Long, limitMs As Long) As System.Threading.Tasks.Task
        Dim began As Long = SourceWatch.Clock(), before As Integer = Look(), since As Long = At()
        Do While SourceWatch.Clock() - since < quietMs AndAlso SourceWatch.Clock() - began < limitMs
            Await System.Threading.Tasks.Task.Delay(20)
            Dim found As Integer = Look()
            If found <> before Then since = SourceWatch.Clock()
            before = found
        Loop
    End Function
End Module

Friend Module SourceWatch
    Friend Const TimeStep As Long = 30           ' ms; Windows notes the time of an input in steps of up to 16 ms
    Private Delegate Sub FrontChanged(hook As System.IntPtr, kind As UInteger, window As System.IntPtr, item As Integer, child As Integer, thread As UInteger, time As UInteger)
    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function SetWinEventHook(first As UInteger, last As UInteger, moduleHandle As System.IntPtr, callback As FrontChanged, process As UInteger, thread As UInteger, flags As UInteger) As System.IntPtr
    End Function

    Private ReadOnly callback As FrontChanged = Sub(hook, kind, window, item, child, thread, time) CameToFront(window)      ' kept: Windows calls it
    Private hooked As System.IntPtr
    Private current As SelectionResult
    Private question As System.IntPtr            ' the question window, once it is open
    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function IsWindowVisible(window As System.IntPtr) As Boolean
    End Function

    ' Replaced in the self-test.
    Friend FrontWindow As System.Func(Of System.IntPtr) = AddressOf Native.GetForegroundWindow
    Friend ProgramOf As System.Func(Of System.IntPtr, UInteger) = AddressOf ProcessOf
    Friend OwnProgram As System.Func(Of UInteger) = Function() CUInt(System.Environment.ProcessId)
    Friend IsOpen As System.Func(Of System.IntPtr, Boolean) = AddressOf IsWindowVisible
    Friend Clock As System.Func(Of Long) = Function() System.Environment.TickCount64
    Friend Pause As System.Action = Sub() System.Threading.Thread.Sleep(50)

    Private Function ProcessOf(window As System.IntPtr) As UInteger
        If window = System.IntPtr.Zero Then Return 0UI
        Dim id As UInteger
        Native.GetWindowThreadProcessId(window, id)
        Return id
    End Function

    ' Right before the marked text and its place are read.
    Friend Sub Begin(source As SelectionResult)
        source.Watch = Nothing
        Dim program As UInteger = ProgramOf(source.SourceWindow)
        If program = 0UI Then
            System.Threading.Volatile.Write(current, Nothing)
            Return
        End If
        Dim chain As New FrontChain(program, OwnProgram(), LastInput.Look(), Clock())
        source.Watch = chain
        System.Threading.Volatile.Write(question, System.IntPtr.Zero)
        System.Threading.Volatile.Write(current, source)
        Dim looker As New System.Threading.Thread(Sub() KeepLooking(source, chain)) With {.IsBackground = True, .Name = "SourceWatch", .Priority = System.Threading.ThreadPriority.AboveNormal}
        looker.Start()
    End Sub

    ' The text is read and the question window was brought to the front. Only a text with nothing beside it needs the proof (ReplaceRule.vb).
    Friend Sub Opened(source As SelectionResult, ours As System.IntPtr)
        If source Is Nothing OrElse Not source.Alone OrElse source.InCell Then
            If source IsNot Nothing Then source.Watch = Nothing
            System.Threading.Volatile.Write(current, Nothing)
            Return
        End If
        System.Threading.Volatile.Write(question, ours)
        ' EVENT_SYSTEM_FOREGROUND; WINEVENT_OUTOFCONTEXT or WINEVENT_SKIPOWNPROCESS: through the message loop of this thread
        If hooked = System.IntPtr.Zero Then hooked = SetWinEventHook(3UI, 3UI, System.IntPtr.Zero, callback, 0UI, 0UI, 2UI)
        If FrontWindow() <> ours Then ClientLog.Write("selection.source.not-left")
    End Sub

    Private Sub Look(chain As FrontChain)
        SyncLock chain
            Dim before As Long = Clock()
            Dim program As UInteger = ProgramOf(FrontWindow())
            chain.See(program, If(chain.NeedsInput, LastInput.Look(), 0), before, Clock(), LastInput.At)
        End SyncLock
    End Sub

    ' Ends when nothing can be proven any more, when a new reading starts or when the question window is closed.
    Private Sub KeepLooking(source As SelectionResult, chain As FrontChain)
        Try
            Do While System.Threading.Volatile.Read(current) Is source AndAlso Not chain.Lost
                Dim ours As System.IntPtr = System.Threading.Volatile.Read(question)
                If ours <> System.IntPtr.Zero AndAlso Not IsOpen(ours) Then Exit Do
                Look(chain)
                Pause()
            Loop
            If chain.Lost Then ClientLog.Write("selection.source.watch-ended why=" & chain.Doubt(Clock()) & " " & chain.Told(Clock()))
        Catch ex As System.Exception
            ClientLog.Write("selection.source.watch-ended", ex)      ' no more looks = a gap
        End Try
    End Sub

    Friend Sub CameToFront(window As System.IntPtr)
        Dim source As SelectionResult = System.Threading.Volatile.Read(current)
        If source Is Nothing OrElse source.Watch Is Nothing Then Return
        Dim program As UInteger = ProgramOf(window)
        If window = source.SourceWindow OrElse (program <> 0UI AndAlso program = ProgramOf(source.SourceWindow)) Then source.Watch.CameToFront()
    End Sub

    ' Asked at the click, before our own step brings the source to the front. Proven: the looks go on until Finish.
    Friend Function WasThere(source As SelectionResult) As Boolean
        If Not Proven(source, "click") Then Return True
        source.Watch.Write(LastInput.Look(), Clock())
        Return False
    End Function

    ' Asked once more right before the paste command.
    Friend Function Proven(source As SelectionResult, moment As String) As Boolean
        If source.Watch Is Nothing Then Return False
        Look(source.Watch)
        Dim doubt As String = source.Watch.Doubt(Clock())
        ClientLog.Write("selection.source.watch " & If(doubt.Length = 0, "proven", "not-proven why=" & doubt) & " " & source.Watch.Told(Clock()) & " at=" & moment)
        Return doubt.Length = 0
    End Function

    Friend Sub Finish(source As SelectionResult, written As Boolean)
        If source IsNot Nothing AndAlso source.Watch IsNot Nothing Then source.Watch.Finish(written, Clock())
    End Sub
End Module
