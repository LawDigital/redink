' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: WordAutoSession.vb
' Purpose:
'   Schedule foreground-safe incremental reading and two independent reviews.
' Architecture:
'   One bounded Word slice per idle tick. Cancel work on visibility or lifetime changes.
' =============================================================================

Option Strict On
Option Explicit On
Option Infer On

Partial Friend NotInheritable Class WordAutoPane
    <System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)>
    Private Structure LastInput
        Public Size As System.UInt32
        Public Stamp As System.UInt32
    End Structure

    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Shared Function GetLastInputInfo(ByRef info As LastInput) As System.Boolean
    End Function

    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Shared Function GetQueueStatus(mask As System.UInt32) As System.UInt32
    End Function

    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Shared Function GetForegroundWindow() As System.IntPtr
    End Function

    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Shared Function GetAncestor(handle As System.IntPtr, flag As System.UInt32) As System.IntPtr
    End Function

    <System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)>
    Private Structure AutoClientRect
        Public Left As System.Int32
        Public Top As System.Int32
        Public Right As System.Int32
        Public Bottom As System.Int32
    End Structure

    <System.Runtime.InteropServices.DllImport("user32.dll", ExactSpelling:=True, SetLastError:=True)>
    Private Shared Function GetClientRect(windowHandle As System.IntPtr, ByRef bounds As AutoClientRect) As System.Boolean
    End Function

    Private Shared Function WaitingInput() As System.Boolean
        ' The last-input clock already covers real mouse movement. A hosted
        ' browser can keep synthetic move messages queued while Word is idle.
        Return (GetQueueStatus(&H5UI) And &HFFFF0000UI) <> 0UI
    End Function

    Private Shared Function IdleMilliseconds(ByRef stamp As System.UInt32) As System.Int64
        Dim input As New LastInput With {.Size = 8UI}
        If Not GetLastInputInfo(input) OrElse WaitingInput() Then Return -1
        stamp = input.Stamp
        Return (CLng(System.Environment.TickCount) - CLng(input.Stamp)) And &HFFFFFFFFL
    End Function

    Private Shared Function InputChanged(stamp As System.UInt32) As System.Boolean
        Dim latest As New LastInput With {.Size = 8UI}
        Return WaitingInput() OrElse Not GetLastInputInfo(latest) OrElse latest.Stamp <> stamp
    End Function

    Private NotInheritable Class Passage
        Friend Sample As AutoSource
        Friend ProofDone As System.Boolean
        Friend ContentDone As System.Boolean
        Friend ProofSkipped As System.Boolean
        Friend ContentSkipped As System.Boolean
        Friend IgnoredProof As System.Boolean
        Friend IgnoredContent As System.Boolean
        Friend Priority As System.Boolean
        Friend Revision As System.Int64
        Friend LayoutVersion As System.Int64
        Friend Age As System.Int64
        Friend LastAudit As System.DateTime
        Friend AuditedInput As System.UInt32
    End Class

    Private NotInheritable Class Lane
        Friend ReadOnly Deep As System.Boolean
        Friend Model As Global.SharedLibrary.SharedLibrary.SharedMethods.IsolatedSpecialTaskModel
        Friend Pending As System.Threading.Tasks.Task(Of AutoResult)
        Friend Stopper As System.Threading.CancellationTokenSource
        Friend Samples As AutoSource()
        Friend FocusCount As System.Int32
        Friend Supplement As ReviewSupplement
        Friend SentRevision As System.Int64
        Friend SentVisit As System.Int64
        Friend LastStart As System.DateTime
        Friend NextRun As System.DateTime
        Friend Validation As System.Collections.Generic.Queue(Of AutoSource)
        Friend ReadOnly Verified As New System.Collections.Generic.HashSet(Of AutoSource)()
        Friend Failures As System.Int32
        Friend Notice As System.String = ""
        Friend InvalidSample As AutoSource
        Friend Unavailable As System.Boolean

        Friend Sub New(content As System.Boolean)
            Deep = content
        End Sub

        Friend Sub ClearRequest()
            Dim previous = Stopper
            Dim work = Pending
            Stopper = Nothing
            Pending = Nothing
            Supplement = Nothing
            Samples = Nothing
            Validation = Nothing
            Verified.Clear()
            If previous Is Nothing Then Return
            If work Is Nothing OrElse work.IsCompleted Then
                previous.Dispose()
                Return
            End If
            previous.Cancel()
            work.ContinueWith(Sub(finished)
                                  If finished.IsFaulted Then System.Diagnostics.Trace.WriteLine("WordAuto.CancelledFault")
                                  previous.Dispose()
                              End Sub, System.Threading.Tasks.TaskScheduler.Default)
        End Sub
    End Class

    Private ReadOnly _proof As New Lane(False)
    Private ReadOnly _deep As New Lane(True)
    Private ReadOnly _blocks As New System.Collections.Generic.Dictionary(Of System.Int32, Passage)()
    Private ReadOnly _hints As New System.Collections.Generic.List(Of AutoSuggestion)()
    Private ReadOnly _ignored As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.Ordinal)
    Private ReadOnly _suppressed As New System.Collections.Generic.List(Of AutoSuggestion)()
    Private ReadOnly _uncertain As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.Ordinal)
    Private _savedChecks As System.String
    Private _savedGuide As System.String
    Private _criteriaPending As System.Boolean
    Private _localStart As System.Int32 = -1
    Private _localEnd As System.Int32
    Private _viewPosition As System.Int32 = -1
    Private _viewEnd As System.Int32 = -1
    Private _viewAfter As System.DateTime
    Private _viewFill As System.Boolean
    Private _lastCaret As System.Drawing.Point
    Private _viewApproximate As System.Boolean
    Private _viewSurface As System.IntPtr
    Private _surfaceRetry As System.DateTime
    Private _lastViewTrace As System.DateTime
    Private _viewInput As System.UInt32
    Private _viewRefresh As System.DateTime
    Private _followView As System.Boolean
    Private _viewHint As AutoSuggestion
    Private _viewportProbe As System.Int32 = -1
    Private _modelStamp As System.String
    Private _inputStamp As System.UInt32
    Private _probeAfter As System.DateTime
    Private _sweepAfter As System.DateTime
    Private _lastSweepInput As System.UInt32
    Private _auditAfter As System.DateTime
    Private _restAt As System.Int32
    Private _nearby As System.Int32 = -1
    Private _pendingReviewPosition As System.Int32 = -1
    Private _cursor As System.Int32 = -1
    Private _length As System.Int32
    Private _changeRevision As System.Int64
    Private _layoutVersion As System.Int64
    Private _localVisit As System.Int64
    Private _baselineReady As System.Boolean
    Private _sequence As System.Int64
    Private _inTick As System.Boolean
    Private _acting As System.Boolean
    Private _retryAt As System.DateTime
    Private _failures As System.Int32
    Private _limited As System.Boolean
    Private _freeze As System.DateTime

    Private Shared Function ModelStamp() As System.String
        Dim context = ThisAddIn._context
        Return System.String.Join(Microsoft.VisualBasic.vbNullChar, New System.String() {
            context.INI_Model, context.INI_Endpoint, context.INI_APICall, context.INI_AlternateModelPath,
            context.INI_UsageRestrictions, context.INI_PreCorrection,
            context.INI_DoubleS.ToString(), context.INI_NoDash.ToString()})
    End Function

    Private _restoringReview As System.Boolean

    Private Async Sub ToggleReview(sender As System.Object, e As System.EventArgs)
        If _closing Then Return
        Dim userStart As System.Boolean = Not _restoringReview
        If Not _on.Checked Then
            _settings.Enabled = True
            _accepted = False
            StopReading()
            ResetReview()
            _guidance.Clear()
            _proof.Model = Nothing
            _deep.Model = Nothing
            _pauseUntil = System.DateTime.MinValue
            _pause.Text = "Pause"
            _pause.Enabled = False
            _status.Text = ""
            Render()
            Return
        End If
        _on.Enabled = False
        _settings.Enabled = False
        _status.Text = "…"
        Dim failure As System.String = ""
        Try
            Dim stamp As System.String = ModelStamp()
            Dim context = ThisAddIn._context
            Dim preparation = System.Threading.Tasks.Task.Run(
                Function()
                    Using scope = Global.SharedLibrary.SharedLibrary.SharedMethods.BeginHeadlessExecution()
                        Dim snapshot = Global.SharedLibrary.SharedLibrary.SharedMethods.CreateIsolatedModelCallContext(context)
                        Dim prepared As Global.SharedLibrary.SharedLibrary.SharedMethods.IsolatedSpecialTaskModel() = {
                            Global.SharedLibrary.SharedLibrary.SharedMethods.ResolveIsolatedSpecialTaskModel(snapshot, "InkyAutoLight"),
                            Global.SharedLibrary.SharedLibrary.SharedMethods.ResolveIsolatedSpecialTaskModel(snapshot, "InkyAuto")}
                        scope.ThrowIfInteractionRequested()
                        Return prepared
                    End Using
                End Function)
            Await System.Threading.Tasks.Task.WhenAny(preparation)
            Await ThisAddIn.AutoUiThread()
            If _closing OrElse IsDisposed OrElse Not Me.Visible Then Return
            Dim models = preparation.GetAwaiter().GetResult()
            If Not _on.Checked OrElse Not IsTarget() OrElse ModelStamp() <> stamp Then
                failure = "Document or model changed. Turn on again."
                Return
            End If
            _modelStamp = stamp
            _proof.Model = models(0)
            _deep.Model = models(1)
            Try
                ' Capture only the active passage and the story length on entry.
                ' Later cursor motion or an unchanged scan does not spend tokens.
                If PrepareReviewSlice() Then Probe(_inputStamp, System.DateTime.UtcNow)
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine("InkyAuto.Baseline: " & ex.GetType().Name)
            End Try
            _accepted = True
            If userStart Then RememberReviewStart()
            _pause.Enabled = True
            _settings.Enabled = True
            _status.Text = "Waiting for pause…"
            UpdateHintCount()
            ViewChanged(Me, System.EventArgs.Empty)
        Catch ex As System.Exception
            failure = "Off. Check the assigned text models and fixed parameters."
            System.Diagnostics.Trace.WriteLine("WordAuto.Setup: " & ex.GetType().Name)
        Finally
            If Not _closing AndAlso Not IsDisposed Then
                _on.Enabled = True
                If _proof.Model Is Nothing OrElse failure <> "" Then _on.Checked = False
                If failure <> "" Then _status.Text = failure
            End If
        End Try
    End Sub

    Private Sub StopReading()
        _viewClock.Stop()
        _clock.Stop()
        _proof.ClearRequest()
        _deep.ClearRequest()
        TrimAnchors()
        _probeAfter = System.DateTime.MinValue
    End Sub

    Private Sub ResetReview()
        If _resetSupplement IsNot Nothing Then _resetSupplement.Invoke()
        _anchors.Clear()
        _blocks.Clear()
        _suppressed.Clear()
        _hints.Clear()
        _pendingReviewPosition = -1
        _cursor = -1
        _localStart = -1
        _localEnd = 0
        _viewPosition = -1
        _viewEnd = -1
        _viewAfter = System.DateTime.MinValue
        _viewRefresh = System.DateTime.MinValue
        _viewFill = False
        _viewApproximate = False
        _viewHint = Nothing
        _viewportProbe = -1
        _followView = False
        _nearby = -1
        _restAt = 0
        _length = 0
        _sequence = 0
        _changeRevision = 0
        _contentNext = False
        _criteriaPending = False
        _layoutVersion = 0
        _localVisit = 0
        _baselineReady = False
        _countdownDue = System.DateTime.MinValue
        _limited = False
        _auditAfter = System.DateTime.MinValue
        _sweepAfter = System.DateTime.MinValue
        _notice = ""
        For Each runner As Lane In {_proof, _deep}
            runner.Unavailable = False
            runner.SentRevision = 0
            runner.SentVisit = 0
            runner.NextRun = System.DateTime.MinValue
            runner.Failures = 0
            runner.Notice = ""
            runner.InvalidSample = Nothing
        Next
    End Sub

    Private Function Live(sample As AutoSource) As System.Boolean
        Dim block As Passage = Nothing
        Return sample IsNot Nothing AndAlso _blocks.TryGetValue(sample.First, block) AndAlso block.Sample Is sample
    End Function

    Private Sub Forget(sample As AutoSource)
        If Not Live(sample) Then Return
        _anchors.Remove(sample)
        _suppressed.RemoveAll(Function(h) h.Source Is sample OrElse h.Other Is sample)
        _blocks.Remove(sample.First)
        For Each runner As Lane In {_proof, _deep}
            If runner.InvalidSample Is sample Then runner.InvalidSample = Nothing
        Next
        If _hints.RemoveAll(Function(h) h.Source Is sample OrElse h.Other Is sample) > 0 Then
            _renderNeeded = True
            TrimAnchors()
        End If
    End Sub

    ' Local and model findings have the same lifecycle, including ignore,
    ' reset, duplicate suppression and exact-range checks at apply time.
    Private Sub OfferHint(h As AutoSuggestion)
        If Not Live(h.Source) OrElse (h.Other IsNot Nothing AndAlso Not Live(h.Other)) Then Return
        If _uncertain.Count > 0 AndAlso _uncertain.Contains(h.Identity()) Then Return
        If _ignored.Count > 0 AndAlso _ignored.Contains(h.IgnoreKey()) Then
            MarkIgnored(h)
            Return
        End If
        If _hints.Exists(Function(existing) existing.Kind = h.Kind AndAlso
            (existing.Source Is h.Source OrElse existing.Source Is h.Other) AndAlso
            (h.Other IsNot Nothing OrElse existing.Offset = h.Offset) AndAlso existing.Identity() = h.Identity()) Then Return
        If IsWordCorrection(h) AndAlso _hints.Exists(Function(existing) existing.Kind = h.Kind AndAlso
            existing.Quote = h.Quote AndAlso existing.Source.First + existing.Offset = h.Source.First + h.Offset) Then Return
        If h.Replacement.Length > 0 Then
            If _hints.Any(Function(item) (item.Kind = "punctuation" OrElse h.Kind = "punctuation") AndAlso
                WordAutoReview.SameCorrection(item, h)) Then Return
            If _suppressed.Any(Function(item) (item.Kind = "punctuation" OrElse h.Kind = "punctuation") AndAlso
                WordAutoReview.SameCorrection(item, h)) Then Return
        End If
        _hints.Add(h)
        _renderNeeded = True
    End Sub

    Private Sub CheckLocalMarks(sample As AutoSource, area As Microsoft.Office.Interop.Word.Range)
        Dim findings = WordAutoReview.LocalPunctuation(sample)
        If findings.Count = 0 Then Return
        ' The range was just read on this thread. Reuse it, without another
        ' Word call. Keep the overlap for recognition, not duplicate cards.
        For Each h As AutoSuggestion In findings
            If h.Offset >= 3000 Then Continue For
            _anchors(sample) = area
            OfferHint(h)
        Next
    End Sub

    Private Sub MarkIgnored(h As AutoSuggestion)
        If Not Live(h.Source) Then Return
        If Not _suppressed.Exists(Function(old) old.Source Is h.Source AndAlso old.Identity() = h.Identity()) Then _suppressed.Add(h)
        Dim block = _blocks(h.Source.First)
        If h.Deep Then
            block.IgnoredContent = True
        Else
            block.IgnoredProof = True
        End If
    End Sub

    Private Sub ResetIgnored(sender As System.Object, e As System.EventArgs)
        If _closing OrElse Not _configuring Then Return
        _ignored.Clear()
        For Each h As AutoSuggestion In _suppressed
            If Live(h.Source) AndAlso (h.Other Is Nothing OrElse Live(h.Other)) AndAlso Not _hints.Contains(h) Then _hints.Add(h)
        Next
        _suppressed.Clear()
        _renderNeeded = True
        For Each block As Passage In _blocks.Values
            If block.IgnoredProof Then
                block.ProofDone = False
                block.IgnoredProof = False
            End If
            If block.IgnoredContent Then
                block.ContentDone = False
                block.IgnoredContent = False
            End If
        Next
        UpdateIgnoredButton()
    End Sub

    Private Sub ScopeChanged(sender As System.Object, e As System.EventArgs)
        If _closing OrElse Not _accepted Then Return
        ' Only change the scheduling scope. Keep published findings, their
        ' native anchors, ignore keys and the user's current card position.
        StopReading()
        _renderNeeded = True
        _localStart = -1
        _localEnd = 0
        _restAt = 0
        _nearby = -1
        _viewportProbe = If(_rest.Checked AndAlso Not _viewApproximate, _viewPosition, -1)
        _sweepAfter = System.DateTime.MinValue
        _retryAt = System.DateTime.MinValue
        _notice = ""
        For Each runner As Lane In {_proof, _deep}
            runner.InvalidSample = Nothing
            runner.Notice = ""
        Next
        _status.Text = If(_pauseUntil > System.DateTime.UtcNow, "Paused", "Waiting for pause…")
        ViewChanged(Me, System.EventArgs.Empty)
    End Sub

    <System.Runtime.InteropServices.DllImport("user32.dll", ExactSpelling:=True)>
    Private Shared Function ClientToScreen(handle As System.IntPtr, ByRef origin As System.Drawing.Point) As System.Boolean
    End Function

    Private Function ViewDistance(position As System.Int32) As System.Int64
        If _viewPosition < 0 Then Return System.Math.Abs(CLng(position) - _cursor)
        ' Rank visible evidence first, in reading order. Prefer the closest
        ' boundary for off-screen items, including above the viewport.
        If position < _viewPosition Then Return CLng(_viewEnd) - position
        Return CLng(position) - _viewPosition
    End Function

    Private Function HintPosition(h As AutoSuggestion) As System.Int32
        Dim primary As System.Int32 = h.Source.First + h.Offset
        If h.Other Is Nothing Then Return primary
        Dim secondary As System.Int32 = h.Other.First + h.Other.Text.IndexOf(h.Evidence, System.StringComparison.Ordinal)
        Return If(ViewDistance(secondary) < ViewDistance(primary), secondary, primary)
    End Function

    Private Function OrderedHints() As System.Collections.Generic.List(Of AutoSuggestion)
        Return _hints.OrderBy(Function(h) ViewDistance(HintPosition(h))).ThenByDescending(Function(h) h.Kind = "contradiction").ToList()
    End Function

    Private Delegate Function VisitChild(handle As System.IntPtr, data As System.IntPtr) As System.Boolean

    <System.Runtime.InteropServices.DllImport("user32.dll", ExactSpelling:=True)>
    Private Shared Function EnumChildWindows(parent As System.IntPtr, callback As VisitChild, data As System.IntPtr) As System.Boolean
    End Function

    <System.Runtime.InteropServices.DllImport("user32.dll", ExactSpelling:=True, CharSet:=System.Runtime.InteropServices.CharSet.Unicode)>
    Private Shared Function GetClassNameW(handle As System.IntPtr, buffer As System.Text.StringBuilder, size As System.Int32) As System.Int32
    End Function

    <System.Runtime.InteropServices.DllImport("user32.dll", ExactSpelling:=True)>
    Private Shared Function IsWindowVisible(handle As System.IntPtr) As System.Boolean
    End Function

    <System.Runtime.InteropServices.DllImport("user32.dll", ExactSpelling:=True)>
    Private Shared Function GetFocus() As System.IntPtr
    End Function

    Private _editorFocus As System.IntPtr

    <System.Runtime.InteropServices.DllImport("user32.dll", ExactSpelling:=True)>
    Private Shared Function SetFocus(handle As System.IntPtr) As System.IntPtr
    End Function

    <System.Runtime.InteropServices.DllImport("user32.dll", ExactSpelling:=True)>
    Private Shared Function GetCaretPos(ByRef location As System.Drawing.Point) As System.Boolean
    End Function

    Private Shared Function KeyPending() As System.Boolean
        Return (GetQueueStatus(1UI) And &HFFFF0000UI) <> 0UI
    End Function

    Private Shared Function IsWordSurface(handle As System.IntPtr) As System.Boolean
        If handle = System.IntPtr.Zero OrElse Not IsWindowVisible(handle) Then Return False
        Dim name As New System.Text.StringBuilder(64)
        Return GetClassNameW(handle, name, name.Capacity) > 0 AndAlso name.ToString() = "_WwG"
    End Function

    Private Function FindWordSurface(handle As System.IntPtr, data As System.IntPtr) As System.Boolean
        If Not IsWordSurface(handle) Then Return True
        _viewSurface = handle
        Return False
    End Function

    ' Measure Word's native editing surface. Ribbon, navigation, Chat and
    ' floating task panes are not part of the document's screen coordinates.
    Private Function DocumentScreen(root As System.IntPtr, now As System.DateTime) As System.Drawing.Rectangle
        Dim focus As System.IntPtr = GetFocus()
        If focus <> _viewSurface AndAlso IsWordSurface(focus) AndAlso GetAncestor(focus, 2UI) = root Then _viewSurface = focus
        If _viewSurface <> System.IntPtr.Zero AndAlso
            (Not IsWordSurface(_viewSurface) OrElse GetAncestor(_viewSurface, 2UI) <> root) Then _viewSurface = System.IntPtr.Zero
        If _viewSurface = System.IntPtr.Zero AndAlso now >= _surfaceRetry Then
            _surfaceRetry = now.AddSeconds(5)
            EnumChildWindows(root, AddressOf FindWordSurface, System.IntPtr.Zero)
        End If
        Dim target = If(_viewSurface = System.IntPtr.Zero, root, _viewSurface)
        Dim bounds As New AutoClientRect()
        Dim origin As New System.Drawing.Point()
        If Not GetClientRect(target, bounds) OrElse Not ClientToScreen(target, origin) Then Return System.Drawing.Rectangle.Empty
        Dim area As New System.Drawing.Rectangle(origin.X, origin.Y, bounds.Right, bounds.Bottom)
        If target = root AndAlso _pane.DockPosition = Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionRight Then
            Dim edge As System.Drawing.Point = Me.PointToScreen(System.Drawing.Point.Empty)
            If edge.X > area.Left AndAlso edge.X < area.Right AndAlso edge.Y >= area.Top AndAlso edge.Y < area.Bottom Then
                area = System.Drawing.Rectangle.FromLTRB(area.Left, edge.Y, edge.X, area.Bottom)
            End If
        End If
        Return area
    End Function

    ' UI-thread only. Never read document text, collect responses or start a
    ' request here. Word scrolling must not wait for a review pause or retry.
    Private Sub ViewTick(sender As System.Object, e As System.EventArgs)
        If _inTick OrElse _acting OrElse _configuring OrElse _closing OrElse Not _accepted OrElse
            Not Me.Visible OrElse _window Is Nothing OrElse _pane Is Nothing OrElse (Not _rest.Checked AndAlso _hints.Count = 0) Then Return
        Dim now = System.DateTime.UtcNow
        If now < _viewAfter OrElse now < _pauseUntil OrElse KeyPending() OrElse CardInteraction() Then Return
        Dim root As System.IntPtr = GetAncestor(_hwnd, 2UI)
        If root = System.IntPtr.Zero OrElse GetForegroundWindow() <> root Then Return
        Dim input As New LastInput With {.Size = 8UI}
        If Not GetLastInputInfo(input) Then Return
        Dim idle As System.Int64 = (CLng(System.Environment.TickCount) - CLng(input.Stamp)) And &HFFFFFFFFL
        If _hints.Count = 0 AndAlso idle < 650 Then Return
        Dim sampleDue As System.Boolean = input.Stamp <> _viewInput OrElse now >= _viewRefresh
        Dim fillDue As System.Boolean = _viewFill AndAlso idle >= 220 AndAlso now >= _freeze
        If Not sampleDue AndAlso Not fillDue AndAlso Not (_followView AndAlso now >= _freeze) Then Return
        ' Skip COM sampling while the caret advances across a line. The
        ' vertical movement of a wheel scroll need not wait for text idle.
        Dim caret As New System.Drawing.Point()
        If GetCaretPos(caret) Then
            Dim writing As System.Boolean = caret.X <> _lastCaret.X AndAlso idle < 250
            _lastCaret = caret
            If writing Then Return
        End If
        If Globals.ThisAddIn.AutoDocumentBusy() Then Return
        _inTick = True
        Try
            If KeyPending() OrElse Not IsTarget() OrElse Not _pane.Visible Then Return
            If sampleDue Then
                _viewInput = input.Stamp
                _viewRefresh = now.AddMilliseconds(250)
                FollowDocument(now, root)
                If idle < 200 Then _viewRefresh = now.AddMilliseconds(200)
            End If
            If KeyPending() OrElse _closing OrElse _configuring OrElse GetForegroundWindow() <> root Then Return
            If _followView AndAlso now >= _freeze Then
                If Not AlignCachedHint() AndAlso Not WaitingInput() Then Render()
            ElseIf fillDue AndAlso Not WaitingInput() Then
                Render()
            End If
        Catch ex As System.Exception
            _viewAfter = now.AddMilliseconds(600)
            TraceView(now, "unavailable " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
        Finally
            _inTick = False
        End Try
    End Sub

    Private Sub TraceView(now As System.DateTime, detail As System.String)
        If now < _lastViewTrace.AddSeconds(2) Then Return
        _lastViewTrace = now
        System.Diagnostics.Trace.WriteLine("WordAuto.Viewport: " & detail)
    End Sub

    Private Sub FollowDocument(now As System.DateTime, root As System.IntPtr)
        Dim area = DocumentScreen(root, now)
        If area.Width <= 0 OrElse area.Height <= 0 Then Return
        Dim startAt As System.Int32 = -1
        Dim endAt As System.Int32 = -1
        Dim watch = System.Diagnostics.Stopwatch.StartNew()
        For Each band As System.Int32 In {2, 97, 12, 86, 30, 70}
            Dim upper As System.Boolean = band < 50
            If (upper AndAlso startAt >= 0) OrElse (Not upper AndAlso endAt >= 0) Then Continue For
            If KeyPending() Then Return
            If watch.ElapsedMilliseconds >= 12 Then Exit For
            Dim column As System.Int32 = If(band = 2 OrElse band = 86, 34, 50)
            Dim x As System.Int32 = area.Left + area.Width * column \ 100
            Dim y As System.Int32 = area.Top + area.Height * band \ 100
            Try
                Dim hit = TryCast(_window.RangeFromPoint(x, y), Microsoft.Office.Interop.Word.Range)
                If hit Is Nothing OrElse hit.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory OrElse
                    hit.Document IsNot Document Then Continue For
                If upper Then
                    startAt = hit.Start
                Else
                    endAt = hit.End
                End If
                If startAt >= 0 AndAlso endAt >= 0 Then Exit For
            Catch ex As System.Runtime.InteropServices.COMException
                Continue For
            End Try
        Next
        If KeyPending() OrElse _closing OrElse _configuring OrElse GetForegroundWindow() <> root Then Return
        Dim approximate As System.Boolean = startAt < 0 AndAlso endAt < 0
        If approximate Then
            _viewRefresh = now.AddMilliseconds(400)
            Dim percent As System.Int32 = _window.VerticalPercentScrolled
            TraceView(now, "no range, scroll=" & percent.ToString() & " native=" & (_viewSurface <> System.IntPtr.Zero).ToString())
            If percent < 0 OrElse percent > 100 OrElse _length <= 0 Then Return
            ' Only rank existing cards on a miss. Never aim a Word read or
            ' edit at an estimated position, and retry the screen sample soon.
            startAt = CInt(CLng(_length - 1) * percent \ 100L)
            endAt = startAt
        Else
            If startAt < 0 Then startAt = endAt
            If endAt < 0 Then endAt = startAt
            _viewRefresh = now.AddSeconds(3)
        End If
        Dim first As System.Int32 = System.Math.Min(startAt, endAt)
        Dim last As System.Int32 = System.Math.Max(startAt, endAt)
        If first = _viewPosition AndAlso last = _viewEnd AndAlso approximate = _viewApproximate Then Return
        If _viewPosition >= 0 Then _freeze = System.DateTime.MinValue
        _viewPosition = first
        _viewEnd = last
        _viewApproximate = approximate
        _viewportProbe = If(approximate OrElse Not _rest.Checked, -1, first)
        If _hints.Count > 0 Then
            _viewFill = True
            _followView = True
            _renderNeeded = True
        End If
    End Sub

    Private Function InReviewScope(sample As AutoSource) As System.Boolean
        Return _rest.Checked OrElse (_localStart >= 0 AndAlso sample.First >= _localStart AndAlso
            sample.First < _localEnd AndAlso sample.Finish <= _localEnd)
    End Function

    ' At most one bounded slice per tick. Word positions are physical. Do not
    ' infer them from the length of text projected through fields or revisions.
    Private Function CapturePassage(position As System.Int32, priority As System.Boolean, Optional recent As System.Boolean = False) As System.Int32
        If position < 0 OrElse position >= _length OrElse WaitingInput() Then Return position
        Dim paragraph As Microsoft.Office.Interop.Word.Range = Document.Range((position), (position)).Paragraphs.First.Range
        Dim first As System.Int32 = paragraph.Start
        Dim finish As System.Int32 = System.Math.Min(_length, paragraph.End)
        If finish <= position OrElse first > position Then Return position + 1
        If Not _rest.Checked Then
            If Not priority AndAlso first <> _localStart Then Return finish
            If priority AndAlso first <> _localStart Then
                _proof.ClearRequest()
                _deep.ClearRequest()
                _renderNeeded = True
                _localVisit += 1
                _localStart = first
                _localEnd = finish
                _nearby = -1
                _sweepAfter = System.DateTime.MinValue
                _notice = ""
                ' The idle probe reached a different paragraph. Give even an
                ' unchanged snapshot one pass per visit, never per timer tick.
                For Each current As Passage In _blocks.Values
                    If Not InReviewScope(current.Sample) Then Continue For
                    current.ProofDone = False
                    current.ContentDone = False
                Next
                _restAt = first
            ElseIf priority AndAlso _localEnd <> finish Then
                _restAt = first
                _sweepAfter = System.DateTime.MinValue
            End If
            _localEnd = finish
        End If
        Const stepSize As System.Int32 = 3000
        first += ((position - first) \ stepSize) * stepSize
        Dim nextPosition As System.Int32 = System.Math.Min(finish, first + stepSize)
        finish = System.Math.Min(finish, first + stepSize + WordAutoReview.SentenceLimit)
        If WaitingInput() Then Return position
        Dim slice = Document.Range((first), (finish))
        Dim text As System.String = ReviewText(slice)
        If priority Then
            If _cursor <> first Then
                If _rest.Checked AndAlso _cursor >= 0 AndAlso _cursor < _length Then _nearby = _cursor
                _cursor = first
                If _hints.Count > 1 Then _renderNeeded = True
            End If
            If _rest.Checked AndAlso System.String.IsNullOrWhiteSpace(text.TrimEnd(Microsoft.VisualBasic.ChrW(7))) AndAlso first > 0 Then _nearby = first - 1
        End If
        Dim previousRevision As System.Int64 = _changeRevision
        Dim old As Passage = Nothing
        If _blocks.TryGetValue(first, old) Then
            If old.Sample.Finish = finish AndAlso old.Sample.Text = text Then
                old.LayoutVersion = _layoutVersion
                If priority Then old.Priority = True
                Return nextPosition
            End If
            ' One insertion can shift all following offsets. Replacing cached
            ' slices at those offsets is part of the already observed edit.
            If _baselineReady AndAlso old.LayoutVersion = _layoutVersion AndAlso old.Sample.Text <> text Then _changeRevision += 1
            Forget(old.Sample)
        End If
        If System.String.IsNullOrWhiteSpace(text.TrimEnd(Microsoft.VisualBasic.ChrW(7))) Then Return nextPosition
        If _blocks.Count >= 400 Then
            ' A background sweep must never evict a live result, an in-flight
            ' citation or the paragraph the user just edited. Unreviewed distant
            ' cache entries are cheaper to re-read than losing verified hints.
            Dim reserved As New System.Collections.Generic.HashSet(Of AutoSource)()
            For Each job As Lane In {_proof, _deep}
                If job.Samples IsNot Nothing Then reserved.UnionWith(job.Samples)
            Next
            Dim available = _blocks.Values.Where(Function(p) p.Sample.First <> _cursor AndAlso Not reserved.Contains(p.Sample))
            Dim oldest = available.Where(Function(p) Not _anchors.ContainsKey(p.Sample) AndAlso
                (priority OrElse recent OrElse (p.Revision <= _proof.SentRevision AndAlso
                    (Not _content.Checked OrElse p.Revision <= _deep.SentRevision)))).
                OrderBy(Function(p) p.LayoutVersion).ThenBy(Function(p) p.Priority).
                ThenByDescending(Function(p) ViewDistance(p.Sample.First)).FirstOrDefault()
            If oldest Is Nothing AndAlso (priority OrElse recent) Then
                oldest = available.OrderByDescending(Function(p) ViewDistance(p.Sample.First)).FirstOrDefault()
            End If
            _limited = True
            If oldest Is Nothing Then Return nextPosition
            Forget(oldest.Sample)
        End If
        _sequence += 1
        ' A new revision must not bypass dispatch spacing or server backoff.
        If priority Then _notice = ""
        _blocks(first) = New Passage With {.Sample = New AutoSource(first, finish, text), .Priority = priority OrElse recent, .Age = _sequence,
            .LayoutVersion = _layoutVersion, .Revision = If(_changeRevision <> previousRevision OrElse priority OrElse recent, _changeRevision, 0L)}
        CheckLocalMarks(_blocks(first).Sample, slice)
        Return nextPosition
    End Function

    ' Inspect at most one live passage, including second citations, per idle
    ' slice. A single read covers all its cards. No model call for housekeeping.
    Private Function AuditHint(now As System.DateTime, stamp As System.UInt32) As System.Boolean
        If now < _auditAfter OrElse _hints.Count = 0 OrElse InputChanged(stamp) Then Return False
        _auditAfter = now.AddSeconds(1.5)
        Dim recent As System.DateTime = now.AddSeconds(-12)
        Dim expired As System.DateTime = now.AddMinutes(-2)
        Dim block = _blocks.Values.Where(Function(p) InReviewScope(p.Sample) AndAlso _anchors.ContainsKey(p.Sample) AndAlso
            p.LastAudit <= recent AndAlso (p.AuditedInput <> stamp OrElse p.LastAudit <= expired)).
            OrderByDescending(Function(p) _rest.Checked AndAlso p.Sample.First <= _viewEnd AndAlso p.Sample.Finish > _viewPosition).
            ThenBy(Function(p) p.LastAudit).ThenBy(Function(p) ViewDistance(p.Sample.First)).FirstOrDefault()
        If block Is Nothing OrElse InputChanged(stamp) Then Return False
        Dim sample As AutoSource = block.Sample
        Dim area = SourceBounds(sample)
        If area Is Nothing OrElse area.Document IsNot Document OrElse area.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory Then
            Forget(sample)
            Return True
        End If
        Dim position As System.Int32 = area.Start
        If InputChanged(stamp) Then Return True
        Dim current As System.String = ReviewText(area)
        If InputChanged(stamp) OrElse Not Live(sample) Then Return True
        block.LastAudit = now
        block.AuditedInput = stamp
        If current <> sample.Text Then
            If block.LayoutVersion = _layoutVersion Then _changeRevision += 1
            Forget(sample)
            If position < _length Then _nearby = position
            System.Diagnostics.Trace.WriteLine("WordAuto.Audit: removed stale evidence")
        End If
        Return True
    End Function

    Private Sub Probe(stamp As System.UInt32, now As System.DateTime)
        Dim newLength As System.Int32 = ReviewEnd()
        If _baselineReady AndAlso _length <> newLength Then
            _layoutVersion += 1
            _changeRevision += 1
            For Each obsolete As Passage In _blocks.Values.Where(Function(item) item.Sample.First >= newLength AndAlso Not _anchors.ContainsKey(item.Sample)).ToArray()
                Forget(obsolete.Sample)
            Next
            _sweepAfter = System.DateTime.MinValue
        End If
        _length = newLength
        _baselineReady = True
        Dim selection As Microsoft.Office.Interop.Word.Selection = ReviewSelection()
        If _pendingReviewPosition >= _length Then _pendingReviewPosition = -1
        If _rest.Checked AndAlso _pendingReviewPosition >= 0 AndAlso _pendingReviewPosition < _length Then
            If CapturePassage(_pendingReviewPosition, True) <= _pendingReviewPosition Then Return
            _pendingReviewPosition = -1
        ElseIf selection IsNot Nothing AndAlso selection.StoryType = Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory AndAlso
            selection.Document Is Document AndAlso selection.Start < _length Then
            Dim position As System.Int32 = System.Math.Min(selection.Start, _length - 1)
            If CapturePassage(position, True) <= position Then Return
        ElseIf Not _rest.Checked Then
            If _localStart >= 0 Then
                _proof.ClearRequest()
                _deep.ClearRequest()
            End If
            _localStart = -1
            _localEnd = 0
            _nearby = -1
        End If
        _inputStamp = stamp
        _probeAfter = now.AddSeconds(10)
        If _restAt >= _length AndAlso _sweepAfter = System.DateTime.MinValue Then _sweepAfter = now.AddMinutes(1)
    End Sub

    Private Function HasReviewTrigger(runner As Lane) As System.Boolean
        If runner.Unavailable Then Return False
        If runner.Deep AndAlso _criteriaPending Then Return True
        If runner.SentRevision <> _changeRevision Then Return True
        Return Not _rest.Checked AndAlso _localStart >= 0 AndAlso runner.SentVisit <> _localVisit
    End Function

    Private _supplementLane As System.Func(Of Lane)
    Private _prepareSupplement As System.Func(Of ReviewSupplement)
    Private _publishSupplement As System.Action(Of ReviewSupplement, AutoResult)
    Private _resetSupplement As System.Action

    Private _contentNext As System.Boolean

    Private Sub StartReview(runner As Lane, now As System.DateTime, stamp As System.UInt32)
        ' Serialise requests per editor only. A waiting lane never advances
        ' its revision or interval. Other documents have their own workers.
        If _proof.Pending IsNot Nothing OrElse _deep.Pending IsNot Nothing Then Return
        If _rest.Checked AndAlso (_nearby >= 0 OrElse _pendingReviewPosition >= 0 OrElse _inputStamp <> stamp) Then Return
        If now < runner.NextRun OrElse InputChanged(stamp) Then Return
        If Not HasReviewTrigger(runner) Then Return
        If now < runner.LastStart.AddSeconds(If(runner.Deep, _contentSeconds, _proofSeconds)) Then Return
        If runner.InvalidSample IsNot Nothing AndAlso (runner.SentRevision <> _changeRevision OrElse Not Live(runner.InvalidSample) OrElse Not InReviewScope(runner.InvalidSample)) Then runner.InvalidSample = Nothing
        Dim checks As System.String = If(runner.Deep, ContentChecks(), "spelling,grammar,punctuation,style")
        If checks = "" Then Return
        Dim size As System.Int32 = If(runner.Deep, 8000, 4000)
        Dim batch As New System.Collections.Generic.List(Of AutoSource)()
        Dim eligible = _blocks.Values.Where(Function(p) InReviewScope(p.Sample))
        Dim candidates = eligible.Where(Function(p) p.LayoutVersion = _layoutVersion AndAlso
            Not If(runner.Deep, p.ContentDone OrElse p.ContentSkipped, p.ProofDone OrElse p.ProofSkipped)).
            OrderByDescending(Function(p) p.Sample Is runner.InvalidSample).
            ThenByDescending(Function(p) _rest.Checked AndAlso p.Revision > runner.SentRevision).
            ThenByDescending(Function(p) p.Revision).
            ThenByDescending(Function(p) p.Sample.First = _cursor).
            ThenByDescending(Function(p) _rest.Checked AndAlso p.Sample.First <= _viewEnd AndAlso _viewPosition < p.Sample.Finish).
            ThenByDescending(Function(p) p.Priority).
            ThenBy(Function(p) If(_rest.Checked, p.Age, CLng(System.Math.Abs(p.Sample.First - _cursor)))).ToArray()
        For Each p As Passage In candidates
            If runner.InvalidSample IsNot Nothing AndAlso runner.InvalidSample IsNot p.Sample Then Continue For
            If p.Sample.Text.Length > size OrElse batch.Count >= 20 Then Continue For
            If runner.Deep AndAlso batch.Count > 0 AndAlso size - p.Sample.Text.Length < 3200 Then Exit For
            batch.Add(p.Sample)
            If runner.InvalidSample Is p.Sample Then
                size -= p.Sample.Text.Length
                Exit For
            End If
            size -= p.Sample.Text.Length
        Next
        Dim extra As ReviewSupplement = Nothing
        If _rest.Checked AndAlso _prepareSupplement IsNot Nothing AndAlso _supplementLane IsNot Nothing AndAlso
            runner Is _supplementLane.Invoke() AndAlso _proof.Supplement Is Nothing AndAlso _deep.Supplement Is Nothing Then
            extra = _prepareSupplement.Invoke()
            If extra IsNot Nothing AndAlso batch.Count = 0 Then
                ' Deleting an answer can leave only previously reviewed passages.
                Dim remaining = eligible.FirstOrDefault(Function(p) p.LayoutVersion = _layoutVersion)
                If remaining IsNot Nothing Then batch.Add(remaining.Sample)
            End If
        End If
        If batch.Count = 0 Then Return
        runner.Supplement = extra
        Dim count As System.Int32 = batch.Count
        If runner.Deep AndAlso runner.InvalidSample IsNot batch(0) Then
            Dim center As System.Int32 = batch(0).First
            Dim nearby = eligible.OrderBy(Function(p) System.Math.Abs(p.Sample.First - center)).ToArray()
            ' Include all available passages when they fit, otherwise combine
            ' adjacent and distant evidence without starving either end.
            Dim ordered = eligible.OrderBy(Function(p) p.Sample.First).ToArray()
            For Each p As Passage In nearby.Take(2).Concat(ordered.Take(1)).Concat(ordered.Skip(ordered.Length - 1)).Concat(nearby)
                If batch.Contains(p.Sample) OrElse p.Sample.Text.Length > size Then Continue For
                batch.Add(p.Sample)
                size -= p.Sample.Text.Length
                If batch.Count >= 40 Then Exit For
            Next
        End If
        Dim chosen = runner.Model
        Dim deep As System.Boolean = runner.Deep
        Dim guide As System.String = If(deep, _guidance.Text.Trim(), "")
        Dim goal As System.String = If(deep, _goal.Text.Trim(), "")
        Dim samples As AutoSource() = batch.ToArray()
        runner.Samples = samples
        runner.FocusCount = count
        runner.Stopper = New System.Threading.CancellationTokenSource()
        Dim token As System.Threading.CancellationToken = runner.Stopper.Token
        If _configuring OrElse _closing OrElse Not _accepted OrElse InputChanged(stamp) Then
            runner.ClearRequest()
            Return
        End If
        _contentNext = Not runner.Deep
        If runner.Deep Then _criteriaPending = False
        runner.LastStart = now
        runner.SentRevision = _changeRevision
        If Not _rest.Checked Then runner.SentVisit = _localVisit
        runner.Notice = ""
        _status.Text = "Checking… · " & If(deep, "Content", "Spelling")
        System.Diagnostics.Trace.WriteLine("WordAuto.Start deep=" & deep.ToString() & " focus=" & count.ToString() &
            " revision=" & _changeRevision.ToString() & " cursorFirst=" & (samples(0).First = _cursor).ToString() &
            " idleSeconds=" & _idleSeconds.ToString() & " intervalSeconds=" & If(deep, _contentSeconds, _proofSeconds).ToString())
        runner.Pending = System.Threading.Tasks.Task.Run(Of AutoResult)(
            Function() WordAutoReview.RunAsync(chosen, samples, count, deep, checks, guide, goal, extra, token), token)
    End Sub

    ' The timer only observes completed workers. It never waits for the model.
    ' Validate a single cited passage per idle slice before publishing the cards.
    Private Function Collect(runner As Lane, now As System.DateTime) As System.Boolean
        Dim work = runner.Pending
        If work Is Nothing OrElse Not work.IsCompleted Then Return False
        If work.IsCanceled OrElse work.IsFaulted Then
            runner.ClearRequest()
            runner.NextRun = now.AddMinutes(1)
            runner.Notice = "Review interrupted. Waiting for changes."
            Return True
        End If
        Dim reply As AutoResult = work.GetAwaiter().GetResult()
        If runner.Supplement IsNot Nothing AndAlso _publishSupplement IsNot Nothing Then
            Dim extra = runner.Supplement
            runner.Supplement = Nothing
            If runner.SentRevision = _changeRevision Then _publishSupplement.Invoke(extra, reply)
        End If
        If runner.Validation Is Nothing Then
            System.Diagnostics.Trace.WriteLine("WordAuto.Response deep=" & runner.Deep.ToString() &
                " focus=" & runner.FocusCount.ToString() & " valid=" & reply.Items.Count.ToString() &
                " rejected=" & reply.Rejected.ToString() & " invalid=" & reply.InvalidResponse.ToString())
        End If
        If Not runner.Samples.Take(runner.FocusCount).Any(Function(sample) Live(sample)) Then
            runner.ClearRequest()
            Return True
        End If
        If reply.InvalidResponse Then
            Dim failed = runner.Samples(0)
            runner.Notice = reply.Notice
            If runner.InvalidSample IsNot failed Then
                runner.InvalidSample = failed
                runner.Notice &= " Next check after edits."
                If runner.NextRun < now.AddSeconds(4) Then runner.NextRun = now.AddSeconds(4)
                runner.ClearRequest()
                Return True
            End If
            ' Quarantine only the failed revision. New text receives a new snapshot.
            runner.Notice &= " Skipped after retry."
            If Live(failed) Then
                If runner.Deep Then
                    _blocks(failed.First).ContentSkipped = True
                Else
                    _blocks(failed.First).ProofSkipped = True
                End If
            End If
            runner.InvalidSample = Nothing
            runner.ClearRequest()
            Return True
        End If
        If reply.Disable Then
            runner.Unavailable = True
            runner.Notice = If(runner.Deep, "Content", "Spelling") & " unavailable. " & reply.Notice
            runner.ClearRequest()
            System.Diagnostics.Trace.WriteLine("WordAuto.Disabled deep=" & runner.Deep.ToString())
            Return True
        End If
        If reply.RetrySeconds > 0 Then
            runner.Notice = reply.Notice.Replace("Retrying…", "Waiting for changes.")
            runner.Failures += 1
            Dim retry = now.AddSeconds(System.Math.Min(1800, reply.RetrySeconds * System.Math.Pow(2, System.Math.Min(5, runner.Failures - 1))))
            If runner.NextRun < retry Then runner.NextRun = retry
            runner.ClearRequest()
            Return True
        End If
        runner.InvalidSample = Nothing
        If runner.Validation Is Nothing Then
            Dim cited As New System.Collections.Generic.HashSet(Of AutoSource)()
            For Each h As AutoSuggestion In reply.Items
                cited.Add(h.Source)
                If h.Other IsNot Nothing Then cited.Add(h.Other)
            Next
            runner.Verified.Clear()
            runner.Validation = New System.Collections.Generic.Queue(Of AutoSource)(
                cited.OrderByDescending(Function(item) item.First = _cursor).ThenBy(Function(item) ViewDistance(item.First)))
        End If
        If runner.Validation.Count > 0 Then
            Dim sample As AutoSource = runner.Validation.Dequeue()
            If Live(sample) Then
                Try
                    If Not SameSource(sample) Then
                        If _blocks(sample.First).LayoutVersion = _layoutVersion Then _changeRevision += 1
                        Forget(sample)
                        _nearby = sample.First
                    ElseIf Live(sample) Then
                        _blocks(sample.First).LastAudit = now
                        _blocks(sample.First).AuditedInput = _inputStamp
                        runner.Verified.Add(sample)
                    End If
                Catch ex As System.Runtime.InteropServices.COMException
                    ' A transient Word read error does not invalidate another
                    ' lane's already verified cards or the entire review.
                    reply.Rejected += 1
                    System.Diagnostics.Trace.WriteLine("WordAuto.Citation: " & ex.HResult.ToString("X8"))
                End Try
                If runner.Verified.Contains(sample) Then
                    For Each h As AutoSuggestion In reply.Items
                        If h.Source IsNot sample AndAlso h.Other IsNot sample Then Continue For
                        If Not runner.Verified.Contains(h.Source) OrElse
                            (h.Other IsNot Nothing AndAlso Not runner.Verified.Contains(h.Other)) Then Continue For
                        OfferHint(h)
                    Next
                End If
            End If
            If runner.Validation.Count > 0 Then Return True
        End If
        For i As System.Int32 = 0 To runner.FocusCount - 1
            Dim sample = runner.Samples(i)
            If Not Live(sample) Then Continue For
            If runner.Deep Then
                _blocks(sample.First).ContentDone = True
            Else
                _blocks(sample.First).ProofDone = True
            End If
        Next
        System.Diagnostics.Trace.WriteLine("WordAuto.Published deep=" & runner.Deep.ToString() &
            " verifiedSources=" & runner.Verified.Count.ToString() & " hints=" & _hints.Count.ToString())
        runner.Failures = 0
        runner.ClearRequest()
        TrimAnchors()
        UpdateHintCount()
        runner.Notice = If(reply.Rejected > 0 AndAlso reply.Notice = "", reply.Rejected.ToString() & " unverified suggestions skipped.", reply.Notice)
        Return True
    End Function

    Private _hostIdleStatus As System.Func(Of System.String)
    Private _hostReadFailure As System.Action(Of System.Exception)

    Private _countdownDue As System.DateTime
    Private _countdownText As System.String
    Private _countdownKind As System.String = ""

    Private Sub AdvanceCountdown(now As System.DateTime)
        If _countdownDue = System.DateTime.MinValue OrElse _status.Text <> _countdownText Then Return
        Dim remaining As System.Int32 = CInt(System.Math.Max(0.0R, System.Math.Ceiling((_countdownDue - now).TotalSeconds)))
        Dim current As System.String = If(remaining = 0, "Check due · waiting for active editor and pause", "Next check in " & remaining.ToString() & " s")
        If remaining > 0 Then current &= _countdownKind
        If _limited Then current &= " · Partial coverage"
        If current = _countdownText Then Return
        _countdownText = current
        _status.Text = current
    End Sub

    Private Sub ReviewStatus(now As System.DateTime)
        _countdownDue = System.DateTime.MinValue
        Dim state As System.String = ""
        Dim eligible = _blocks.Values.Where(Function(p) InReviewScope(p.Sample) AndAlso p.LayoutVersion = _layoutVersion)
        If (_proof.Pending IsNot Nothing AndAlso Not _proof.Pending.IsCompleted) OrElse
            (_deep.Pending IsNot Nothing AndAlso Not _deep.Pending.IsCompleted) Then
            state = "Checking… · " & If(_proof.Pending IsNot Nothing, "Spelling", "Content")
        ElseIf _proof.Pending IsNot Nothing OrElse _deep.Pending IsNot Nothing Then
            state = "Verifying hints…"
        ElseIf _renderNeeded Then
            state = "Updating hints…"
        ElseIf _notice <> "" Then
            state = _notice
        ElseIf _proof.Notice <> "" AndAlso Not HasReviewTrigger(_proof) Then
            state = _proof.Notice
        ElseIf _deep.Notice <> "" AndAlso Not HasReviewTrigger(_deep) Then
            state = _deep.Notice
        ElseIf (HasReviewTrigger(_proof) AndAlso
                eligible.Any(Function(p) Not p.ProofDone AndAlso Not p.ProofSkipped)) OrElse
                (HasReviewTrigger(_deep) AndAlso ContentChecks() <> "" AndAlso eligible.Any(Function(p) Not p.ContentDone AndAlso Not p.ContentSkipped)) Then
            Dim due As System.DateTime = System.DateTime.MaxValue
            For Each runner As Lane In {_proof, _deep}
                If Not HasReviewTrigger(runner) OrElse (runner.Deep AndAlso ContentChecks() = "") Then Continue For
                If Not eligible.Any(Function(block) Not If(runner.Deep, block.ContentDone OrElse block.ContentSkipped, block.ProofDone OrElse block.ProofSkipped)) Then Continue For
                Dim target As System.DateTime = runner.LastStart.AddSeconds(If(runner.Deep, _contentSeconds, _proofSeconds))
                If runner.NextRun > target Then target = runner.NextRun
                If due > target Then
                    due = target
                    _countdownKind = If(runner.Deep, " · Content", " · Spelling")
                End If
            Next
            If due > now AndAlso due <> System.DateTime.MaxValue Then _countdownDue = due
            state = If(due > now AndAlso due <> System.DateTime.MaxValue, "Next check in " & System.Math.Ceiling((due - now).TotalSeconds).ToString() & " s" & _countdownKind, "Queued…")
        ElseIf eligible.Any(Function(p) p.ProofSkipped OrElse p.ContentSkipped) Then
            state = "Some passages skipped"
        ElseIf _hostIdleStatus IsNot Nothing Then
            state = _hostIdleStatus.Invoke()
        ElseIf _rest.Checked Then
            state = "Waiting for changes"
        ElseIf _blocks.Count > 0 Then
            state = "Checked"
        End If
        If _limited Then state &= " · Partial coverage"
        _countdownText = state
        If _status.Text <> state Then _status.Text = state
    End Sub

    Private Sub Tick(sender As System.Object, e As System.EventArgs)
        If _inTick OrElse _acting OrElse _configuring OrElse _closing OrElse Not _accepted OrElse CardInteraction() Then Return
        Dim now As System.DateTime = System.DateTime.UtcNow
        If now < _pauseUntil Then Return
        If Me.Visible Then AdvanceCountdown(now)
        If now < _retryAt Then Return
        Dim stamp As System.UInt32
        Dim idle As System.Int64 = IdleMilliseconds(stamp)
        If Not Me.Visible OrElse idle < CLng(_idleSeconds) * 1000L Then Return
        Dim foreground As System.IntPtr = GetForegroundWindow()
        If foreground = System.IntPtr.Zero OrElse WaitingInput() Then Return
        If foreground <> _hwnd AndAlso GetAncestor(_hwnd, 2UI) <> foreground AndAlso
            (Not Me.IsHandleCreated OrElse GetAncestor(Me.Handle, 2UI) <> foreground) Then Return
        If Globals.ThisAddIn.AutoDocumentBusy() Then
            _status.Text = If(_proof.Pending IsNot Nothing OrElse _deep.Pending IsNot Nothing, "Checking…", "Waiting for Word edits…")
            Return
        End If
        _inTick = True
        Dim watch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
        Try
            If Not IsTarget() OrElse _pane Is Nothing OrElse Not _pane.Visible OrElse WaitingInput() Then Return
            If InputChanged(stamp) OrElse Not PrepareReviewSlice() Then Return
            Dim focused As System.IntPtr = GetFocus()
            If IsWordSurface(focused) AndAlso GetAncestor(focused, 2UI) = foreground Then _editorFocus = focused
            If ModelStamp() <> _modelStamp Then
                _on.Checked = False
                _status.Text = "Model changed. Turn on again."
                Return
            End If
            _pause.Text = "Pause"
            Dim mayReadNext As System.Boolean = False
            If stamp <> _inputStamp OrElse now >= _probeAfter Then
                Probe(stamp, now)
            ElseIf _nearby >= 0 AndAlso (_rest.Checked OrElse (_nearby >= _localStart AndAlso _nearby < _localEnd)) Then
                Dim pos As System.Int32 = _nearby
                If pos >= _length OrElse CapturePassage(pos, False, True) > pos Then _nearby = -1
            ElseIf Collect(_proof, now) OrElse Collect(_deep, now) Then
                If Not _accepted Then Return
            ElseIf _renderNeeded AndAlso now >= _freeze Then
                ' Render below, once per slice, even while validating other citations.
            ElseIf AuditHint(now, stamp) Then
                ' A stale source may have removed multiple cards.
            ElseIf _rest.Checked AndAlso _viewportProbe >= 0 AndAlso _viewportProbe < _length Then
                Dim visiblePosition As System.Int32 = _viewportProbe
                Dim following As System.Int32 = CapturePassage(visiblePosition, False)
                _viewportProbe = If(following > visiblePosition AndAlso following <= _viewEnd, following, -1)
            Else
                mayReadNext = True
            End If
            ' A costly Word read must not starve the worker queue. Dispatch
            ' captured text before spending the remaining slice on the sweep.
            If _configuring OrElse _closing OrElse Not _accepted OrElse InputChanged(stamp) Then Return
            If GetForegroundWindow() <> foreground Then Return
            If _renderNeeded AndAlso now >= _freeze AndAlso Not WaitingInput() Then Render()
            If _configuring OrElse _closing OrElse Not _accepted OrElse InputChanged(stamp) Then Return
            If Not _contentNext Then
                StartReview(_proof, now, stamp)
                StartReview(_deep, now, stamp)
            Else
                StartReview(_deep, now, stamp)
                StartReview(_proof, now, stamp)
            End If
            ReviewStatus(now)
            Dim limit As System.Int32 = If(_rest.Checked, _length, _localEnd)
            If mayReadNext AndAlso Not InputChanged(stamp) AndAlso limit > 0 AndAlso now >= _sweepAfter AndAlso
                Not (_limited AndAlso _restAt >= limit) AndAlso
                (_restAt < limit OrElse _sweepAfter = System.DateTime.MinValue OrElse _lastSweepInput <> stamp) Then
                If _restAt >= limit Then _restAt = If(_rest.Checked, 0, _localStart)
                _restAt = CapturePassage(_restAt, False)
                If _restAt >= limit Then
                    _lastSweepInput = stamp
                    _sweepAfter = now.AddMinutes(1)
                End If
            End If
            _failures = 0
        Catch ex As System.Exception
            _failures = System.Math.Min(5, _failures + 1)
            _retryAt = now.AddSeconds(System.Math.Min(30, 1 << (_failures - 1)))
            If _failures >= 3 AndAlso _hostReadFailure IsNot Nothing Then
                _hostReadFailure.Invoke(ex)
            Else
                _status.Text = "Editor unavailable. Waiting for a pause."
            End If
            System.Diagnostics.Trace.WriteLine("WordAuto.Tick: " & ex.GetType().Name)
        Finally
            If _failures = 0 AndAlso watch.ElapsedMilliseconds > 150 Then _retryAt = System.DateTime.UtcNow.AddMilliseconds(System.Math.Min(1500L, 2L * watch.ElapsedMilliseconds))
            _inTick = False
        End Try
    End Sub
End Class
