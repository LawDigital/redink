' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: WordAutoSession.vb
' Purpose:
'   Schedule foreground-safe incremental reading and two independent reviews.
' Architecture:
'   Bound foreground reads by time and count. Cancel work on visibility or lifetime changes.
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

    ' Use the same passive input clock as the editor. Review all may run
    ' immediately for its own click. Subsequent input restores the pause,
    ' even while the manual scan is still pending.
    Private _manualInputStamp As System.Nullable(Of System.UInt32)

    Private Sub RememberManualInput()
        _manualInputStamp = Nothing
        If Not _reviewExistingText Then Return
        Dim input As New LastInput With {.Size = 8UI}
        If GetLastInputInfo(input) Then _manualInputStamp = input.Stamp
    End Sub

    Private Function WordTypingPauseActive() As System.Boolean
        If Not _reviewExistingText OrElse _idleSeconds <= 0 Then Return False
        Dim elapsed As System.Int64
        Dim stamp As System.UInt32
        Return WordTypingPauseActive(elapsed, stamp)
    End Function

    ' Reuse the measurement that actually admitted each capture and request.
    Private Function WordTypingPauseActive(ByRef elapsed As System.Int64, ByRef stamp As System.UInt32) As System.Boolean
        If Not _reviewExistingText Then Return False
        elapsed = IdleMilliseconds(stamp)
        If _idleSeconds <= 0 Then Return False
        If elapsed < 0 Then Return True
        If _manualScan AndAlso _manualInputStamp.HasValue Then
            If stamp = _manualInputStamp.Value Then Return False
            _manualInputStamp = Nothing
        End If
        Return elapsed < CLng(_idleSeconds) * 1000L
    End Function

    Private Function WordPauseTrace(elapsed As System.Int64) As System.String
        If Not _reviewExistingText Then Return ""
        Return " idleMs=" & elapsed.ToString(System.Globalization.CultureInfo.InvariantCulture) &
            " manual=" & _manualScan.ToString()
    End Function

    Private Function InitialReviewStatus() As System.String
        If Not _rest.Checked OrElse WordTypingPauseActive() Then Return "Waiting for pause…"
        Return If(_reviewExistingText, "Reading document…", "Reading mail…")
    End Function

    Private Function InputChanged(stamp As System.UInt32) As System.Boolean
        ' A COM call can pump messages and transfer focus without another key.
        If _inTick AndAlso Not _detachedDispatch AndAlso YieldLiveReview() Then Return True
        Dim latest As New LastInput With {.Size = 8UI}
        Return _reviewInterrupted OrElse WaitingInput() OrElse Not GetLastInputInfo(latest) OrElse latest.Stamp <> stamp
    End Function

    Private NotInheritable Class Passage
        Friend Sample As AutoSource
        Friend ProofDone As System.Boolean
        Friend ProofBatchLimit As System.Int32 = System.Int32.MaxValue
        ' Offsets here are projected text indices, never Word coordinates.
        Friend ReadOnly ProofParts As New System.Collections.Generic.Queue(Of System.Tuple(Of System.Int32, System.Int32))()

        Friend Function SplitProof() As System.Boolean
            Dim first As System.Int32 = 0
            Dim count As System.Int32 = Sample.Text.Length
            If ProofParts.Count > 0 Then
                Dim part = ProofParts.Dequeue()
                first = part.Item1
                count = part.Item2
            End If
            ' Strictly reduce the unresolved span at a word boundary. If even
            ' this is impossible, report partial coverage and stop retrying.
            Dim middle As System.Int32 = first + count \ 2
            Dim cut As System.Int32 = -1
            For distance As System.Int32 = 0 To count \ 4
                For Each pos As System.Int32 In {middle + distance, middle - distance}
                    If pos - first < 16 OrElse first + count - pos < 16 Then Continue For
                    If System.Char.IsWhiteSpace(Sample.Text(pos)) Then
                        cut = pos + 1
                        Exit For
                    End If
                Next
                If cut >= 0 Then Exit For
            Next
            If cut < 0 Then Return False
            ProofParts.Enqueue(System.Tuple.Create(first, cut - first))
            ProofParts.Enqueue(System.Tuple.Create(cut, first + count - cut))
            ProofBatchLimit = 1
            Return True
        End Function

        Friend Section As System.Int64
        Friend Claim As System.String
        Friend BeforeEdit As System.String
        Friend MeaningRetained As System.Boolean
        Friend Landmark As System.Boolean
        Friend ContentRepair As System.Boolean
        Friend ProofRepair As System.Boolean
        Friend ContentDone As System.Boolean
        Friend ComparedSource As AutoSource
        Friend ContentBatchLimit As System.Int32 = System.Int32.MaxValue
        Private _indexedSample As AutoSource
        Private _terms As System.String()

        Friend Function Terms() As System.String()
            If _indexedSample Is Nothing OrElse _indexedSample.Text <> Sample.Text Then
                Dim unique As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
                For Each token As System.Text.RegularExpressions.Match In System.Text.RegularExpressions.Regex.Matches(
                        Sample.Text, "[\p{L}\p{M}\p{Nd}]+")
                    If token.Length >= 3 OrElse System.Char.IsDigit(token.Value(0)) Then unique.Add(token.Value)
                Next
                _terms = unique.ToArray()
                _indexedSample = Sample
            End If
            Return _terms
        End Function
        Friend ProofProblem As AutoReviewIssue
        Friend ContentProblem As AutoReviewIssue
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

        Friend Function NeedsReview(deep As System.Boolean) As System.Boolean
            If deep Then Return Not ContentDone AndAlso Not ContentSkipped
            Return Not ProofDone AndAlso Not ProofSkipped
        End Function
    End Class

    Private NotInheritable Class Lane
        Friend ReadOnly Deep As System.Boolean
        Private _model As Global.SharedLibrary.SharedLibrary.SharedMethods.IsolatedSpecialTaskModel
        Friend WindowTokens As System.Int32
        Friend Budget As System.Int32 = Global.SharedLibrary.SharedLibrary.SharedMethods.DEFAULT_TEXT_ANALYZE_MAX_SOURCE_CHARS
        Friend CaptureBudget As System.Int32 = Global.SharedLibrary.SharedLibrary.SharedMethods.DEFAULT_TEXT_ANALYZE_MAX_SOURCE_CHARS
        Friend InitialBudget As System.Int32 = Global.SharedLibrary.SharedLibrary.SharedMethods.DEFAULT_TEXT_ANALYZE_MAX_SOURCE_CHARS
        Friend Repairing As System.Boolean
        Friend LimitedOutput As System.Boolean
        Friend Unassigned As System.Boolean
        Friend Excerpts As System.Boolean
        Friend SentChars As System.Int32
        Friend Property Model As Global.SharedLibrary.SharedLibrary.SharedMethods.IsolatedSpecialTaskModel
            Get
                Return _model
            End Get
            Set(value As Global.SharedLibrary.SharedLibrary.SharedMethods.IsolatedSpecialTaskModel)
                _model = value
                If value Is Nothing Then Return
                WindowTokens = Global.SharedLibrary.SharedLibrary.SharedMethods.ReviewWindowTokens(value)
                Budget = WordAutoReview.SourceLimit(value)
                If WindowTokens > 0 Then
                    Dim reserve = WordAutoReview.ResponseReserve(WindowTokens, value.MaximumOutputTokens)
                    Budget = System.Math.Min(Budget, System.Math.Max(1, WindowTokens - reserve - 2048))
                End If
                ' Transport retries can shrink an individual request. Keep the
                ' physical Word slices stable across those retries. An unusably
                ' small context must not turn a document into single characters.
                InitialBudget = Budget
                CaptureBudget = System.Math.Max(128, Budget)
            End Set
        End Property
        Friend Pending As System.Threading.Tasks.Task(Of AutoResult)
        Friend Stopper As System.Threading.CancellationTokenSource
        Friend Original As AutoSource()
        Friend Publishing As AutoResult
        Friend ReviewMode As System.String = ""
        Friend CommentVersion As System.Int64
        Friend Samples As AutoSource()
        Friend FocusCount As System.Int32
        Friend Comparison As ComparisonPlan
        Friend Window As ComparisonWindow
        Friend Supplement As ReviewSupplement
        Friend SentRevision As System.Int64
        Friend SentVisit As System.Int64
        Friend LastStart As System.DateTime
        Friend NextRun As System.DateTime
        Friend Validation As System.Collections.Generic.Queue(Of AutoSource)
        Friend ReadOnly DeferredReads As New System.Collections.Generic.HashSet(Of AutoSource)()
        Friend ReadAfter As System.DateTime
        Friend ReadOnly Verified As New System.Collections.Generic.HashSet(Of AutoSource)()
        Friend Failures As System.Int32
        Friend Notice As System.String = ""
        Friend InvalidSample As AutoSource
        Friend Unavailable As System.Boolean

        Friend ReadOnly Caption As System.String

        Friend Sub New(content As System.Boolean)
            Deep = content
            Caption = If(content, "Content", "Spelling")
        End Sub

        Friend Sub ClearRequest()
            Dim previous = Stopper
            Dim work = Pending
            Stopper = Nothing
            Pending = Nothing
            Supplement = Nothing
            Repairing = False
            LimitedOutput = False
            Excerpts = False
            Original = Nothing
            Publishing = Nothing
            ReviewMode = ""
            Samples = Nothing
            Comparison = Nothing
            Window = Nothing
            DeferredReads.Clear()
            ReadAfter = System.DateTime.MinValue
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
    ' Optional disjoint intervals in absolute editor coordinates. The default
    ' remains one continuous range from zero to the host's normal boundary.
    Private _reviewWindows As (First As System.Int32, Finish As System.Int32)()

    Private Function PassageEnd() As System.Int32
        If _reviewWindows Is Nothing Then Return ReviewEnd()
        Return _reviewWindows(_reviewWindows.Length - 1).Finish
    End Function

    ' On a gap, advance directly to the next approved interval. Do not
    ' inspect a paragraph or derive a model passage from the intervening text.
    Private Function ReviewWindow(position As System.Int32, ByRef first As System.Int32, ByRef finish As System.Int32) As System.Boolean
        If _reviewWindows Is Nothing Then Return True
        For Each part In _reviewWindows
            If position >= part.Finish Then Continue For
            first = part.First
            finish = System.Math.Min(finish, part.Finish)
            Return position >= first AndAlso position < finish
        Next
        first = finish
        Return False
    End Function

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
    Private _reviewExistingText As System.Boolean
    Private _afterShow As System.DateTime
    Private _showInput As System.UInt32
    Private _showActive As System.Boolean
    Private _behindChat As System.Boolean
    Private _nextWordWork As System.DateTime
    Private _contextInProgress As System.Boolean
    Private _reviewInterrupted As System.Boolean
    Private _documentScrolled As System.Boolean
    Private _lastScrollPercent As System.Int32 = -1
    Private _sampleInput As System.UInt32
    Private _sampled As System.Boolean
    Private _sampleArea As System.Drawing.Rectangle
    Private _freeze As System.DateTime

    Private _editorFirst As System.Int32 = -1
    Private _editorEnd As System.Int32
    Private _wholeNeeded As System.Boolean
    Private _lastExtracts As System.Boolean
    Private _editOrigin As System.String
    Private _originFirst As System.Int32 = -1
    Private _manualScan As System.Boolean
    Private _wholeRevision As System.Int64 = -1
    Private _lastWhole As System.DateTime

    ' Read the active delay at dispatch time so a setting changed in any
    ' document also affects an already pending overall review.
    Private Function NextWholeAt() As System.DateTime
        If _lastWhole = System.DateTime.MinValue Then Return System.DateTime.MinValue
        Return _lastWhole.AddSeconds(_contentSeconds)
    End Function

    ' Counts describe verified passages. The additional comparison can have
    ' its own output limit or individual suggestions without usable evidence.
    Private _overviewDetail As System.String = ""

    Private _overviewWarning As System.Boolean

    Private Shared Function OverviewDetail(reply As AutoResult, ByRef warning As System.Boolean) As System.String
        warning = True
        If reply.ContentAtLimit Then Return "The comparison across passages reached the response limit. Some findings may be missing."
        If reply.InvalidResponse AndAlso (reply.Extra Is Nothing OrElse reply.Rejected = 0 OrElse
            reply.RejectionReasons.Values.Contains(AutoReviewIssue.ResponseFormat)) Then
            Return "Inky could not read the result of the comparison across passages after retrying. Choose Review all to try again."
        End If
        warning = False
        If reply.Rejected > 0 OrElse reply.UnassignedRejection Then
            Return "Passages compared. Inky left out suggestions it could not verify."
        End If
        Return ""
    End Function

    Private _interactiveComparison As System.Boolean
    Private _settleUntil As System.DateTime
    Private _burstEnd As System.DateTime
    Private _commentVersion As System.Int64
    Private _commentsPending As System.Boolean
    Private _commentWaitUntil As System.DateTime
    Private _deferredComments As System.Boolean
    Private _commentContextLimited As System.Boolean
    Private _commentsIncomplete As System.Boolean

    ' The original comes from the last verified visible passage, never Word's
    ' revision history. Preserve the baseline across consecutive keystrokes.
    Private Function PriorForAssessment(block As Passage) As System.String
        If Not FullDocumentReview() OrElse block Is Nothing OrElse _wholeRevision < 0 OrElse
            block.LayoutVersion <> _layoutVersion OrElse ContentChecks() = "" OrElse
            block.ContentSkipped OrElse block.Landmark OrElse block.Claim IsNot Nothing OrElse block.Sample.Links.Key <> "" OrElse
            _hints.Concat(_suppressed).Any(Function(h) h.Deep AndAlso (h.Source Is block.Sample OrElse h.Other Is block.Sample)) Then Return Nothing
        If block.ContentDone Then Return block.Sample.Text
        Return block.BeforeEdit
    End Function

    Private Shared Function MinorCandidate(before As System.String, current As System.String) As System.Boolean
        If System.String.IsNullOrEmpty(before) OrElse System.String.IsNullOrEmpty(current) Then Return False
        ' Only spacing within prose or a single internal letter edit may be
        ' cleared by the light model. Names, digits, punctuation, added and
        ' removed words, short words and structural edits always go to content.
        Dim a = System.Text.RegularExpressions.Regex.Replace(before, " {2,}", " ")
        Dim b = System.Text.RegularExpressions.Regex.Replace(current, " {2,}", " ")
        If a = b Then Return True
        If System.Math.Abs(a.Length - b.Length) > 1 Then Return False
        Dim left As System.Int32 = 0
        While left < System.Math.Min(a.Length, b.Length) AndAlso a(left) = b(left)
            left += 1
        End While
        Dim right As System.Int32 = 0
        While right < System.Math.Min(a.Length, b.Length) - left AndAlso a(a.Length - right - 1) = b(b.Length - right - 1)
            right += 1
        End While
        If left = 0 OrElse right = 0 OrElse System.Math.Max(a.Length, b.Length) - left - right > 2 Then Return False
        If System.Math.Max(a.Length, b.Length) - left - right = 2 AndAlso
            (a.Length <> b.Length OrElse a(left) <> b(left + 1) OrElse a(left + 1) <> b(left)) Then Return False
        For Each value As System.String In {a, b}
            Dim first = left
            Dim last = value.Length - right
            If Not System.Char.IsLower(value(first - 1)) OrElse Not System.Char.IsLower(value(last)) Then Return False
            For i As System.Int32 = first To last - 1
                If Not System.Char.IsLower(value(i)) Then Return False
            Next
            While first > 0 AndAlso System.Char.IsLetterOrDigit(value(first - 1))
                first -= 1
            End While
            While last < value.Length AndAlso System.Char.IsLetterOrDigit(value(last))
                last += 1
            End While
            If last - first < 5 OrElse Not value.Substring(first, last - first).All(Function(c) System.Char.IsLower(c)) Then Return False
        Next
        Return True
    End Function

    Private Function AwaitingAssessment(p As Passage) As System.Boolean
        Return p.BeforeEdit IsNot Nothing AndAlso p.NeedsReview(False) AndAlso Not _proof.Unavailable AndAlso
            _proof.Failures = 0 AndAlso p.ProofParts.Count = 0 AndAlso _proof.InvalidSample Is Nothing
    End Function

    Private Sub RequestWholeReview()
        _wholeNeeded = True
        _interactiveComparison = True
        _comparisons = Nothing
    End Sub

    ' Clear only findings for the active text. Do not restart cancelled work
    ' on the same revision and do not claim unfinished passages were checked.
    Private _clearRetry As System.Boolean
    Private _clearedRevision As System.Int64 = -1

    Private Function FindingsCleared() As System.Boolean
        Return _clearedRevision >= 0 AndAlso _clearedRevision = _changeRevision
    End Function

    Partial Private Sub ClearHostEntries(syncWindows As System.Boolean)
    End Sub

    Friend Sub ClearReviewEntries(Optional syncWindows As System.Boolean = True)
        If _closing Then Return
        _clearRetry = False
        ResetOpenChecks()
        _clearedRevision = _changeRevision
        _manualScan = False
        _countdownDue = System.DateTime.MinValue
        _comparisons = Nothing
        _notice = ""
        For Each runner As Lane In {_proof, _deep}
            runner.ClearRequest()
            runner.InvalidSample = Nothing
            runner.Notice = ""
            runner.Unassigned = False
            runner.Failures = 0
            runner.NextRun = System.DateTime.MinValue
        Next
        For Each block As Passage In _blocks.Values.Concat(_unplaced.Values.SelectMany(Function(q) q))
            block.ProofRepair = False
            block.ContentRepair = False
        Next
        _displaced.Clear()
        _hints.Clear()
        _viewHint = Nothing
        _followView = False
        RequestCardRefresh()
        ClearHostEntries(syncWindows)
        TrimAnchors()
        If _accepted Then _status.Text = If(_notice <> "", _notice, "Hints cleared · waiting for changes")
        ReviewTrace("Cleared current findings")
    End Sub

    ' One-shot refresh uses the same capture and validation path. Keeping the
    ' selected scope, ignore keys and track-changes preference is intentional.
    Private Sub StartManualReview()
        RememberManualInput()
        StopReading()
        ResetReview()
        ' Adaptive reductions belong to the previous model response only.
        For Each runner In {_proof, _deep}
            runner.Budget = runner.InitialBudget
            runner.LastStart = System.DateTime.MinValue
        Next
        _manualScan = True
        _retryAt = System.DateTime.MinValue
        _probeAfter = System.DateTime.MinValue
        _status.Text = If(_reviewExistingText, "Reading document…", "Reading mail…")
        ReviewTrace("Manual full review")
    End Sub

    Private Function ContinuousReview() As System.Boolean
        Return FullDocumentReview()
    End Function

    Partial Private Sub ShiftCommentAnchors(first As System.Int32, finish As System.Int32, delta As System.Int32)
    End Sub
    Partial Private Sub AddCommentContext(samples As AutoSource(), ByRef data As Newtonsoft.Json.Linq.JArray)
    End Sub
    Partial Private Sub ReadWordContext(now As System.DateTime)
    End Sub
    Partial Private Sub StoreWordHints(flush As System.Boolean)
    End Sub
    Partial Private Sub ResetWordContext()
    End Sub

    Private Function FullDocumentReview() As System.Boolean
        ' Word starts on existing text. Outlook's draft adapter first establishes
        ' the editable boundary and signals a nonempty draft or a change.
        Return _rest.Checked AndAlso (_reviewExistingText OrElse _changeRevision > 0)
    End Function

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
            ReleaseChatTab()
            _settings.Enabled = True
            _accepted = False
            StopReading()
            ResetReview()
            _guidance.Clear()
            _contentBackground = Nothing
            _proof.Model = Nothing
            _deep.Model = Nothing
            _pauseUntil = System.DateTime.MinValue
            _pause.Text = "Pause"
            _pause.Enabled = False
            _status.Text = ""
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
            If _closing OrElse IsDisposed OrElse (Not _behindChat AndAlso Not Me.Visible) Then Return
            Dim models = preparation.GetAwaiter().GetResult()
            ' Model preparation can finish while text is selected. Both hosts
            ' bind the models here and leave all live target checks, including
            ' the first draft probe, to the input-protected review timer.
            If Not _on.Checked OrElse ModelStamp() <> stamp Then
                failure = "Document or model changed. Turn on again."
                Return
            End If
            _modelStamp = stamp
            _proof.Model = models(0)
            _deep.Model = models(1)
            _accepted = True
            If userStart Then RememberReviewStart()
            _pause.Enabled = True
            _settings.Enabled = True
            _status.Text = InitialReviewStatus()
            RequestCardRefresh()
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
        CancelWordSnapshot()
        StoreWordHints(True)
        _viewClock.Stop()
        _clock.Stop()
        _proof.ClearRequest()
        _deep.ClearRequest()
        TrimAnchors()
        _probeAfter = System.DateTime.MinValue
    End Sub

    Private Sub ResetReview()
        CancelWordSnapshot()
        _backgroundDetail = ""
        _clearedRevision = -1
        ResetOpenChecks()
        ResetWordContext()
        _commentWaitUntil = System.DateTime.MinValue
        _deferredComments = False
        _wholeNeeded = False
        _lastExtracts = False
        _editOrigin = Nothing
        _originFirst = -1
        _manualScan = False
        _editorFirst = -1
        _wholeRevision = -1
        _lastWhole = System.DateTime.MinValue
        _settleUntil = System.DateTime.MinValue
        _overviewDetail = ""
        _interactiveComparison = False
        If _resetSupplement IsNot Nothing Then _resetSupplement.Invoke()
        _anchors.Clear()
        _unplaced.Clear()
        _displaced.Clear()
        _blocks.Clear()
        _comparisons = Nothing
        _suppressed.Clear()
        _hints.Clear()
        _cardLimit = CardBatch
        RequestCardRefresh()
        _pendingReviewPosition = -1
        _cursor = -1
        _localStart = -1
        _localEnd = 0
        _nextWordWork = System.DateTime.MinValue
        _contextInProgress = False
        _showActive = False
        _anchorRange = Nothing
        _afterShow = System.DateTime.MinValue
        _documentScrolled = False
        _sampled = False
        _lastScrollPercent = -1
        _viewPosition = -1
        _viewEnd = -1
        _viewAfter = System.DateTime.MinValue
        _viewRefresh = System.DateTime.MinValue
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
            runner.Unassigned = False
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
        ' If one side of a verified finding disappeared, the other side
        ' needs fresh context even when its spelling has not changed.
        If FullDocumentReview() Then
            For Each h As AutoSuggestion In _hints.Concat(_suppressed)
                If Not h.Deep OrElse h.Other IsNot sample OrElse h.Source Is sample OrElse Not Live(h.Source) Then Continue For
                Dim source As Passage = _blocks(h.Source.First)
                If h.Kind = "contradiction" Then source.ComparedSource = Nothing
                If h.Kind <> "contradiction" OrElse Not WantsComparison() Then source.ContentDone = False
            Next
        End If
        _anchors.Remove(sample)
        _suppressed.RemoveAll(Function(h) h.Source Is sample OrElse h.Other Is sample)
        _blocks.Remove(sample.First)
        For Each runner As Lane In {_proof, _deep}
            If runner.InvalidSample Is sample Then runner.InvalidSample = Nothing
        Next
        If _hints.RemoveAll(Function(h) h.Source Is sample OrElse h.Other Is sample) > 0 Then
            RequestCardRefresh()
            TrimAnchors()
        End If
    End Sub

    ' Use the actual validated finding, never transfer an edit permission from
    ' one lane to another. Prefer proof so changing content settings cannot
    ' remove the only remaining card. Preserve spelling groups and Apply all.
    Private Shared Function PreferCorrection(candidate As AutoSuggestion, current As AutoSuggestion) As System.Boolean
        If candidate.Deep <> current.Deep Then Return Not candidate.Deep
        If candidate.Direct <> current.Direct Then Return candidate.Direct
        If IsWordCorrection(candidate) <> IsWordCorrection(current) Then Return IsWordCorrection(candidate)
        If candidate.Quote.Length <> current.Quote.Length Then Return candidate.Quote.Length < current.Quote.Length
        Return System.String.CompareOrdinal(candidate.Kind, current.Kind) < 0
    End Function

    Private Shared Function MergeCorrection(current As AutoSuggestion, candidate As AutoSuggestion) As AutoSuggestion
        Dim replace As System.Boolean = PreferCorrection(candidate, current)
        Dim primary As AutoSuggestion = If(replace, candidate, current)
        Dim alternate As AutoSuggestion = If(replace, current, candidate)
        ' Prefer the passage-specific explanation for the same verified punctuation
        ' change. Keep the local edit, its anchor and all permissions untouched.
        If primary.LocalMark AndAlso Not alternate.LocalMark AndAlso alternate.Kind = "punctuation" AndAlso
           (alternate.Message.Length > 0 OrElse alternate.Reason.Length > 0) Then
            Dim explained = primary.AtOffset(primary.Offset)
            explained.Message = alternate.Message
            explained.Reason = alternate.Reason
            explained.LocalMark = False
            Return explained
        End If
        Dim context As AutoSuggestion = If(alternate.Direct, alternate.PreviewContext, alternate)
        If Not primary.Direct OrElse context Is Nothing OrElse primary.PreviewContext IsNot Nothing Then Return primary
        ' Give the combined card a fresh identity so an already visible native
        ' spelling card is rebuilt with the sentence preview, in either arrival order.
        Dim combined As AutoSuggestion = primary.AtOffset(primary.Offset)
        combined.PreviewContext = context
        Return combined
    End Function

    ' A paragraph can be sampled at a new position after an earlier edit, and
    ' long paragraphs deliberately overlap. Compare live ranges only on the UI
    ' thread. A projected offset is not a Word position (revisions, notes, fields).
    Private Function SameLiveCorrection(a As AutoSuggestion, b As AutoSuggestion) As System.Boolean
        If a.Source Is b.Source Then Return WordAutoReview.SameCorrection(a, b)
        If a.Other IsNot Nothing OrElse b.Other IsNot Nothing OrElse
            System.String.IsNullOrEmpty(a.Replacement) OrElse System.String.IsNullOrEmpty(b.Replacement) OrElse
            a.Replacement.Length - a.Quote.Length <> b.Replacement.Length - b.Quote.Length Then Return False
        Dim leftPin As Microsoft.Office.Interop.Word.Range = Nothing
        Dim rightPin As Microsoft.Office.Interop.Word.Range = Nothing
        If Not _anchors.TryGetValue(a.Source, leftPin) OrElse Not _anchors.TryGetValue(b.Source, rightPin) Then Return False
        ' Skip disjoint passages from the same layout before making COM calls.
        If (a.Source.Finish <= b.Source.First OrElse b.Source.Finish <= a.Source.First) AndAlso
            _blocks(a.Source.First).LayoutVersion = _layoutVersion AndAlso
            _blocks(b.Source.First).LayoutVersion = _layoutVersion Then Return False
        Try
            If leftPin.End <= rightPin.Start OrElse rightPin.End <= leftPin.Start Then Return False
            If leftPin.Start = rightPin.Start AndAlso leftPin.End = rightPin.End AndAlso
                System.String.Equals(a.Source.Text, b.Source.Text, System.StringComparison.Ordinal) Then
                ' Same projection and live boundaries. Compare offsets on a copy,
                ' leaving the original suggestion and worker snapshot intact.
                Dim aligned As AutoSuggestion = b.AtOffset(b.Offset)
                aligned.Source = a.Source
                Return WordAutoReview.SameCorrection(a, aligned)
            End If
            Dim leftHit = ExactRange(a.Source, a.Quote, a.Offset)
            If leftHit Is Nothing Then Return False
            Dim rightHit = ExactRange(b.Source, b.Quote, b.Offset)
            If rightHit Is Nothing Then Return False
            Dim aStart As System.Int32 = leftHit.Start
            Dim aEnd As System.Int32 = leftHit.End
            Dim bStart As System.Int32 = rightHit.Start
            Dim bEnd As System.Int32 = rightHit.End
            If aEnd <= bStart OrElse bEnd <= aStart Then Return False
            Dim afterA As System.String = a.Replacement
            Dim afterB As System.String = b.Replacement
            If aStart < bStart Then
                afterB = ReviewText(Document.Range((aStart), (bStart))) & afterB
            ElseIf bStart < aStart Then
                afterA = ReviewText(Document.Range((bStart), (aStart))) & afterA
            End If
            If aEnd < bEnd Then
                afterA &= ReviewText(Document.Range((aEnd), (bEnd)))
            ElseIf bEnd < aEnd Then
                afterB &= ReviewText(Document.Range((bEnd), (aEnd)))
            End If
            Return System.String.Equals(afterA, afterB, System.StringComparison.Ordinal)
        Catch ex As System.Exception
            ' Unverified evidence must never hide a potentially distinct finding.
            System.Diagnostics.Trace.WriteLine("InkyAuto.CompareRanges: " & ex.ToString())
            Return False
        End Try
    End Function

    ' Local and model findings have the same lifecycle, including ignore,
    ' reset, duplicate suppression and exact-range checks at apply time.
    Private Shared Function SameClaim(a As AutoSource, left As System.String, b As AutoSource, right As System.String) As System.Boolean
        If a Is Nothing OrElse b Is Nothing OrElse a.First <> b.First OrElse a.Finish <> b.Finish OrElse
            Not System.String.Equals(a.Text, b.Text, System.StringComparison.Ordinal) OrElse
            System.String.IsNullOrWhiteSpace(left) OrElse System.String.IsNullOrWhiteSpace(right) Then Return False
        If System.String.Equals(left, right, System.StringComparison.Ordinal) Then Return True
        Dim small = If(left.Length < right.Length, left, right)
        Dim large = If(left.Length < right.Length, right, left)
        Return large.Contains(small) AndAlso a.Text.IndexOf(small, System.StringComparison.Ordinal) =
            a.Text.LastIndexOf(small, System.StringComparison.Ordinal)
    End Function

    Private Shared Function SameConflict(a As AutoSuggestion, b As AutoSuggestion) As System.Boolean
        If a.Kind <> "contradiction" OrElse b.Kind <> "contradiction" Then Return False
        Return (SameClaim(a.Source, a.Quote, b.Source, b.Quote) AndAlso SameClaim(a.Other, a.Evidence, b.Other, b.Evidence)) OrElse
               (SameClaim(a.Source, a.Quote, b.Other, b.Evidence) AndAlso SameClaim(a.Other, a.Evidence, b.Source, b.Quote))
    End Function

    Private Shared Function RestatesConflict(singleHint As AutoSuggestion, pair As AutoSuggestion) As System.Boolean
        If singleHint.Kind <> "logic" OrElse pair.Kind <> "contradiction" OrElse singleHint.Direct OrElse
            Not System.String.IsNullOrEmpty(singleHint.Replacement) Then Return False
        Dim primary = SameClaim(singleHint.Source, singleHint.Quote, pair.Source, pair.Quote)
        Dim secondary = SameClaim(singleHint.Source, singleHint.Quote, pair.Other, pair.Evidence)
        If Not primary AndAlso Not secondary Then Return False
        Dim other = If(primary, pair.Other, pair.Source)
        Dim evidence = If(primary, pair.Evidence, pair.Quote)
        If other Is Nothing Then Return False
        If singleHint.Other IsNot Nothing Then Return SameClaim(singleHint.Other, singleHint.Evidence, other, evidence)
        Dim explanation = singleHint.Message & " " & singleHint.Reason
        If Not System.String.IsNullOrEmpty(evidence) AndAlso explanation.Contains(evidence) Then Return True
        Dim section = other.EvidenceNumber()
        Return section.Length > 0 AndAlso System.Text.RegularExpressions.Regex.IsMatch(explanation,
            "(?<![\d.])" & System.Text.RegularExpressions.Regex.Escape(section) & "(?!\d|\.\d)")
    End Function

    Private Sub OfferHint(h As AutoSuggestion)
        If Not Live(h.Source) OrElse (h.Other IsNot Nothing AndAlso Not Live(h.Other)) Then Return
        If FindingsCleared() Then Return
        If _uncertain.Count > 0 AndAlso _uncertain.Contains(h.Identity()) Then Return
        If h.Kind = "contradiction" Then
            If _suppressed.Exists(Function(old) SameConflict(old, h)) OrElse _hints.Exists(Function(old) SameConflict(old, h)) Then Return
            If _hints.RemoveAll(Function(old) RestatesConflict(old, h)) > 0 Then RequestCardRefresh()
        ElseIf h.Kind = "logic" AndAlso _hints.Exists(Function(old) RestatesConflict(h, old)) Then
            Return
        End If
        Dim equivalent As AutoSuggestion = Nothing
        If h.Replacement.Length > 0 Then
            equivalent = _hints.Find(Function(item) SameLiveCorrection(item, h))
            Dim hidden As AutoSuggestion = _suppressed.Find(Function(item) SameLiveCorrection(item, h))
            If hidden IsNot Nothing Then
                Dim restored = MergeCorrection(hidden, h)
                If restored IsNot hidden Then
                    _suppressed.Remove(hidden)
                    MarkIgnored(restored)
                End If
                Return
            End If
        End If
        If _ignored.Count > 0 AndAlso _ignored.Contains(h.IgnoreKey()) Then
            If equivalent IsNot Nothing Then
                _hints.Remove(equivalent)
                RequestCardRefresh()
            End If
            MarkIgnored(h)
            Return
        End If
        If equivalent IsNot Nothing Then
            Dim merged = MergeCorrection(equivalent, h)
            If merged IsNot equivalent Then
                _hints(_hints.IndexOf(equivalent)) = merged
                RequestCardRefresh()
            End If
            Return
        End If
        If _hints.Exists(Function(existing) existing.Kind = h.Kind AndAlso
            (existing.Source Is h.Source OrElse existing.Source Is h.Other) AndAlso
            (h.Other IsNot Nothing OrElse existing.Offset = h.Offset) AndAlso existing.Identity() = h.Identity()) Then Return
        If IsWordCorrection(h) AndAlso _hints.Exists(Function(existing) existing.Kind = h.Kind AndAlso
            existing.Quote = h.Quote AndAlso existing.Source Is h.Source AndAlso existing.Offset = h.Offset) Then Return
        _hints.Add(h)
        RequestCardRefresh()
    End Sub

    ' Run after either lane publishes and after Reset ignored. Keep the smaller
    ' original findings, their exact anchors, Apply same and Apply all. Ignored
    ' edits must not return as part of a sentence-level rewrite.
    Private Sub ConsolidateEdits(sample As AutoSource)
        Dim parts = _hints.Concat(_suppressed).Where(Function(h) h.Source Is sample AndAlso
            h.Other Is Nothing AndAlso Not System.String.IsNullOrEmpty(h.Replacement)).ToArray()
        If parts.Length < 3 Then Return
        For Each whole As AutoSuggestion In parts
            If Not whole.Direct AndAlso WordAutoReview.CoveredByEdits(whole, parts) AndAlso _hints.Remove(whole) Then
                RequestCardRefresh()
                System.Diagnostics.Trace.WriteLine("InkyAuto.Consolidate: sentence already covered by individual edits.")
            End If
        Next
    End Sub

    ' Only read the existing proofing tag, once on the Office thread for a
    ' newly captured passage. Never run Word's language detection or reformat it.
    Private Shared Function ReadProofingLanguage(area As Microsoft.Office.Interop.Word.Range) As System.String
        Try
            Dim code As System.Int32 = CInt(area.LanguageID)
            If code <= 0 OrElse code >= 65536 OrElse code = 1024 Then Return System.String.Empty
            Dim language = System.Globalization.CultureInfo.GetCultureInfo(code).TwoLetterISOLanguageName
            If language <> "iv" Then Return language
        Catch ex As System.Runtime.InteropServices.COMException
            System.Diagnostics.Trace.WriteLine("InkyAuto.Language: unavailable proofing tag " & ex.HResult.ToString("X8"))
        Catch ex As System.Globalization.CultureNotFoundException
            System.Diagnostics.Trace.WriteLine("InkyAuto.Language: unknown proofing tag.")
        End Try
        Return System.String.Empty
    End Function

    Private Sub CheckLocalMarks(sample As AutoSource, area As Microsoft.Office.Interop.Word.Range)
        If FindingsCleared() Then Return
        Dim findings = WordAutoReview.LocalPunctuation(sample, ThisAddIn._context.INI_DoubleS)
        If findings.Count = 0 Then Return
        ' A detached passage needs a live anchor only when there is a finding.
        ' Keep the overlap for recognition, not duplicate cards.
        For Each h As AutoSuggestion In findings
            If h.Offset >= 3000 Then Continue For
            If area Is Nothing Then area = Document.Range((sample.First), (sample.Finish))
            _anchors(sample) = area
            OfferHint(h)
        Next
        ConsolidateEdits(sample)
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
        _clearedRevision = -1
        _ignored.Clear()
        Dim restore As AutoSuggestion() = _suppressed.ToArray()
        _suppressed.Clear()
        For Each h As AutoSuggestion In restore
            OfferHint(h)
        Next
        For Each sample As AutoSource In restore.Select(Function(h) h.Source).Distinct()
            ConsolidateEdits(sample)
        Next
        RequestCardRefresh()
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
        ResetOpenChecks()
        ' Only change the scheduling scope. Keep published findings, their
        ' native anchors, ignore keys and the user's current card position.
        _clearedRevision = -1
        _manualScan = False
        StopReading()
        RequestCardRefresh()
        _localStart = -1
        _localEnd = 0
        _restAt = 0
        _unplaced.Clear()
        _displaced.Clear()
        For Each block As Passage In _blocks.Values
            block.ProofParts.Clear()
        Next
        If FullDocumentReview() Then
            ' A paragraph-only content decision lacked the wider context.
            For Each block As Passage In _blocks.Values
                block.ContentDone = False
                block.ContentSkipped = False
                block.ContentBatchLimit = System.Int32.MaxValue
            Next
            ResetComparisons()
            _limited = False
            _proof.Failures = 0
            _deep.Failures = 0
        End If
        _nearby = -1
        _viewportProbe = If(Not _reviewExistingText AndAlso _rest.Checked AndAlso Not _viewApproximate, _viewPosition, -1)
        _sweepAfter = System.DateTime.MinValue
        _retryAt = System.DateTime.MinValue
        _notice = ""
        For Each runner As Lane In {_proof, _deep}
            runner.InvalidSample = Nothing
            runner.Notice = ""
        Next
        _status.Text = If(_pauseUntil > System.DateTime.UtcNow, "Paused", InitialReviewStatus())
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
        If target = root AndAlso _reviewWindow Is Nothing AndAlso _pane.DockPosition = Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionRight Then
            Dim edge As System.Drawing.Point = Me.PointToScreen(System.Drawing.Point.Empty)
            If edge.X > area.Left AndAlso edge.X < area.Right AndAlso edge.Y >= area.Top AndAlso edge.Y < area.Bottom Then
                area = System.Drawing.Rectangle.FromLTRB(area.Left, edge.Y, edge.X, area.Bottom)
            End If
        End If
        Return area
    End Function

    ' Implemented only by the Word host. The call is omitted in Outlook.
    Partial Private Sub ClassifyPointer(stamp As System.UInt32, ByRef moving As System.Boolean)
    End Sub
    Partial Private Sub CancelWordSnapshot()
    End Sub
    Partial Private Sub PollWordSnapshot(now As System.DateTime, deferLive As System.Boolean, ByRef handled As System.Boolean)
    End Sub
    ' Both hosts protect live selections and input outside their own editor and panes.
    Partial Private Sub CheckReviewSelection(stamp As System.UInt32, ByRef defer As System.Boolean)
    End Sub
    Partial Private Sub CheckReviewInput(editorOnly As System.Boolean, ByRef defer As System.Boolean)
    End Sub

    ' UI thread only. Do not stop the clocks, clear a pending worker or move
    ' keyboard focus. Recheck the live document before using any waiting result.
    Private Function YieldLiveReview(Optional editorOnly As System.Boolean = False) As System.Boolean
        Dim defer As System.Boolean = False
        CheckReviewInput(editorOnly, defer)
        If defer Then
            If _reviewExistingText OrElse Not editorOnly Then _probeAfter = System.DateTime.MinValue
            _viewRefresh = System.DateTime.MinValue
        End If
        Return defer
    End Function

    ' Show owns one native selection. A background timer must neither restore
    ' it after a user gesture nor poll RangeFromPoint on a stationary screen.
    Private Sub RememberShownPassage()
        Dim input As New LastInput With {.Size = 8UI}
        _showActive = GetLastInputInfo(input)
        ' Swallow any viewport fill queued by the scroll that preceded Select.
        _documentScrolled = False
        _viewInput = input.Stamp
        _showInput = input.Stamp
        _afterShow = System.DateTime.UtcNow.AddMilliseconds(300)
        _viewAfter = _afterShow
        _viewRefresh = _afterShow
        _freeze = _afterShow
        _followView = False
        _viewportProbe = -1
    End Sub

    Private Function SelectionProtected(stamp As System.UInt32) As System.Boolean
        If Not _reviewExistingText AndAlso _showActive AndAlso _showInput = stamp Then Return True
        ' Reading Selection can itself pump timer and selection messages.
        _inTick = True
        _reviewInterrupted = False
        Try
            Dim defer As System.Boolean = False
            CheckReviewSelection(stamp, defer)
            If defer OrElse _reviewInterrupted Then Return True
            _showActive = False
            Return False
        Finally
            _inTick = False
        End Try
    End Function

    ' UI-thread only. Never read document text, collect responses or start a
    ' request here. Word scrolling must not wait for a review pause or retry.
    Private Sub ViewTick(sender As System.Object, e As System.EventArgs)
        If _inTick OrElse _acting OrElse _configuring OrElse _closing OrElse Not _accepted OrElse
            Not Me.Visible OrElse _window Is Nothing OrElse _pane Is Nothing OrElse (Not _rest.Checked AndAlso _hints.Count = 0) Then Return
        Dim now = System.DateTime.UtcNow
        If now < _viewAfter OrElse KeyPending() OrElse YieldLiveReview(editorOnly:=True) OrElse CardInteraction() Then Return
        Dim root As System.IntPtr = GetAncestor(_hwnd, 2UI)
        If root = System.IntPtr.Zero OrElse GetForegroundWindow() <> root Then Return
        Dim input As New LastInput With {.Size = 8UI}
        If Not GetLastInputInfo(input) Then Return
        ' A protected selection takes priority over pending fills and scrolls.
        ' Do not poll VSTO visibility, Word ranges or the active editor at rest.
        If _reviewExistingText AndAlso _rest.Checked AndAlso (Not _baselineReady OrElse _restAt < _length) Then Return
        If SelectionProtected(input.Stamp) Then Return
        Dim idle As System.Int64 = (CLng(System.Environment.TickCount) - CLng(input.Stamp)) And &HFFFFFFFFL
        If _hints.Count = 0 AndAlso idle < 650 Then Return
        Dim moving As System.Boolean = False
        ClassifyPointer(input.Stamp, moving)
        ' Sample once at rest if a scroll was mixed with pointer motion.
        Dim sampleDue As System.Boolean = (Not moving OrElse idle >= 240) AndAlso
            (input.Stamp <> _viewInput OrElse now >= _viewRefresh)
        ' During capture, only follow an actual scroll gesture. Do not poll
        ' the screen on a timer while the text and pointer are stationary.
        If _reviewExistingText AndAlso _sampled AndAlso input.Stamp = _viewInput AndAlso
            _sampleInput = _viewInput AndAlso _restAt < _length Then sampleDue = False
        If Not sampleDue Then Return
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
            If KeyPending() OrElse YieldLiveReview(editorOnly:=True) OrElse Not ReviewHostVisible() OrElse
                InputChanged(input.Stamp) OrElse Not IsTarget() OrElse
                _reviewInterrupted OrElse YieldLiveReview(editorOnly:=True) Then Return
            Dim settling As System.Boolean = _viewInput = input.Stamp AndAlso _sampled
            _viewInput = input.Stamp
            _viewRefresh = now.AddMilliseconds(250)
            FollowDocument(now, root)
            ' Allow one settling sample after a gesture. An exact, still
            ' viewport needs no more Word calls until the next input.
            If settling AndAlso _sampled AndAlso Not _viewApproximate AndAlso Not KeyPending() Then
                _viewRefresh = System.DateTime.MaxValue
            ElseIf _viewApproximate AndAlso settling Then
                _viewRefresh = _approximateRetry
            ElseIf idle < 200 AndAlso _viewRefresh < now.AddMilliseconds(200) Then
                _viewRefresh = now.AddMilliseconds(200)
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

    ' A visible anchor detects scrolling within a single percentage point.
    ' GetPoint is read-only. RangeFromPoint is reserved for changed viewports.
    Private _anchorRange As Microsoft.Office.Interop.Word.Range
    Private _approximateRetry As System.DateTime
    Private _anchorY As System.Int32

    Private Function SameAnchor(remember As System.Boolean) As System.Boolean
        If _anchorRange Is Nothing Then Return False
        Try
            Dim x, y, width, height As System.Int32
            Dim target As System.Object = _anchorRange
            _window.GetPoint(x, y, width, height, target)
            If remember Then _anchorY = y
            Return y = _anchorY
        Catch ex As System.Runtime.InteropServices.COMException
            _anchorRange = Nothing
            Return False
        End Try
    End Function

    Private Sub FollowDocument(now As System.DateTime, root As System.IntPtr)
        Dim area = DocumentScreen(root, now)
        If area.Width <= 0 OrElse area.Height <= 0 Then Return
        Dim percent As System.Int32 = -1
        Try
            percent = _window.VerticalPercentScrolled
        Catch ex As System.Runtime.InteropServices.COMException
            TraceView(now, "scroll percentage unavailable")
        End Try
        ' A wheel gesture, keyboard scroll or scrollbar drag may all leave the
        ' insertion point untouched. A stationary mouse need not cause repeated
        ' hit tests. Preserve exact scrolling within a single percentage point.
        If _sampled AndAlso area = _sampleArea AndAlso percent = _lastScrollPercent AndAlso
            (Not _viewApproximate OrElse now < _approximateRetry) AndAlso
            (_sampleInput = _viewInput OrElse SameAnchor(False)) Then
            _sampleInput = _viewInput
            _viewRefresh = now.AddMilliseconds(450)
            Return
        End If
        _anchorRange = Nothing
        Dim startAt As System.Int32 = -1
        Dim endAt As System.Int32 = -1
        Dim watch = System.Diagnostics.Stopwatch.StartNew()
        For Each band As System.Int32 In {5, 93, 16, 82, 33, 66}
            Dim upper As System.Boolean = band < 50
            If (upper AndAlso startAt >= 0) OrElse (Not upper AndAlso endAt >= 0) Then Continue For
            If _reviewInterrupted OrElse KeyPending() OrElse YieldLiveReview(editorOnly:=True) Then Return
            If watch.ElapsedMilliseconds >= 12 Then Exit For
            Dim column As System.Int32 = If(band = 5 OrElse band = 82, 34, 50)
            Dim x As System.Int32 = area.Left + area.Width * column \ 100
            Dim y As System.Int32 = area.Top + area.Height * band \ 100
            Try
                Dim hit = TryCast(_window.RangeFromPoint(x, y), Microsoft.Office.Interop.Word.Range)
                If hit Is Nothing OrElse hit.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory OrElse
                    hit.Document IsNot Document Then Continue For
                If upper Then
                    startAt = hit.Start
                    _anchorRange = hit
                    SameAnchor(True)
                Else
                    endAt = hit.End
                End If
                If startAt >= 0 AndAlso endAt >= 0 Then Exit For
            Catch ex As System.Runtime.InteropServices.COMException
                Continue For
            End Try
        Next
        If KeyPending() OrElse _closing OrElse _configuring OrElse GetForegroundWindow() <> root OrElse YieldLiveReview(editorOnly:=True) Then Return
        Dim approximate As System.Boolean = startAt < 0 AndAlso endAt < 0
        If approximate Then
            _viewRefresh = now.AddMilliseconds(400)
            TraceView(now, "no range, scroll=" & percent.ToString() & " native=" & (_viewSurface <> System.IntPtr.Zero).ToString())
            If percent < 0 OrElse percent > 100 OrElse _length <= 0 Then Return
            ' Only rank existing cards on a miss. Never aim a Word read or
            ' edit at an estimated position, and retry the screen sample soon.
            startAt = CInt(CLng(_length - 1) * percent \ 100L)
            endAt = startAt
        Else
            If startAt < 0 Then
                ' A footer hit alone identifies the lower edge, not the first
                ' visible passage. Use the previous span for ranking only.
                startAt = System.Math.Max(0, endAt - System.Math.Max(0, _viewEnd - _viewPosition))
                approximate = True
            End If
            If endAt < 0 Then endAt = startAt
            _viewRefresh = now.AddMilliseconds(If(approximate, 400, 450))
        End If
        If approximate Then _approximateRetry = now.AddSeconds(4)
        _sampled = True
        _sampleInput = _viewInput
        _lastScrollPercent = percent
        _sampleArea = area
        TrackViewport(startAt, endAt, approximate)
    End Sub

    Private Sub TrackViewport(startAt As System.Int32, endAt As System.Int32, approximate As System.Boolean)
        Dim first As System.Int32 = System.Math.Min(startAt, endAt)
        Dim last As System.Int32 = System.Math.Max(startAt, endAt)
        If first = _viewPosition AndAlso last = _viewEnd AndAlso approximate = _viewApproximate Then Return
        If _viewPosition >= 0 Then
            _freeze = System.DateTime.MinValue
            _documentScrolled = _hints.Count > 0
        End If
        _viewPosition = first
        _viewEnd = last
        _viewApproximate = approximate
        ' Rank Word cards on scroll without starting a second live scan of
        ' the visible paragraphs in parallel with ReadSweep.
        _viewportProbe = If(_reviewExistingText OrElse approximate OrElse Not _rest.Checked, -1, first)
        If _hints.Count > 0 Then
            _followView = True
            ScheduleCards()
        End If
    End Sub

    Private Function InReviewScope(sample As AutoSource) As System.Boolean
        Return _rest.Checked OrElse (_localStart >= 0 AndAlso sample.First >= _localStart AndAlso
            sample.First < _localEnd AndAlso sample.Finish <= _localEnd)
    End Function

    ' A physical offset is not a stable paragraph identity. Keep a one-use
    ' multiset of completed, unanchored results during a structural rescan.
    ' No global text cache, no hash-only matches and no reuse across documents.
    Private ReadOnly _unplaced As New System.Collections.Generic.Dictionary(Of System.String,
        System.Collections.Generic.Queue(Of Passage))(System.StringComparer.Ordinal)

    ' Read only the native anchors within this host's approved range. No
    ' selection, activation, field update, link navigation or UI hook.
    Private Shared Function NativeReviewLinks(area As Microsoft.Office.Interop.Word.Range) As AutoLinkMap
        Try
            Dim links = area.Hyperlinks
            Dim count = links.Count
            If count = 0 Then Return AutoLinkMap.Empty
            Dim first = area.Start
            Dim limit = area.End
            Dim story = area.StoryType
            Dim known As System.Boolean = True
            Dim spans As New System.Collections.Generic.List(Of (System.Int32, System.Int32))()
            For index As System.Int32 = 1 To count
                Try
                    Dim anchor As Microsoft.Office.Interop.Word.Range = links.Item(index).Range
                    If anchor Is Nothing OrElse anchor.StoryType <> story Then
                        known = False
                        Continue For
                    End If
                    Dim a = System.Math.Max(first, anchor.Start)
                    Dim b = System.Math.Min(limit, anchor.End)
                    If b > a Then spans.Add((a, b))
                Catch ex As System.Runtime.InteropServices.COMException
                    known = False
                    System.Diagnostics.Trace.WriteLine("InkyAuto.Link anchor " & ex.HResult.ToString("X8"))
                End Try
            Next
            If links.Count <> count OrElse area.Start <> first OrElse area.End <> limit Then Return AutoLinkMap.Unknown
            Return New AutoLinkMap(spans, known)
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("InkyAuto.Links " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
            Return AutoLinkMap.Unknown
        End Try
    End Function

    Private Shared Function PassageKey(sample As AutoSource) As System.String
        Dim key = sample.ProofingLanguage & Microsoft.VisualBasic.vbNullChar & sample.Text
        If sample.Links.Key = "" Then Return key
        Return key & Microsoft.VisualBasic.vbNullChar & "links=" & sample.Links.Key
    End Function

    Private Sub BeginLayoutChange()
        CancelWordSnapshot()
        _editOrigin = Nothing
        If FullDocumentReview() Then RequestWholeReview()
        _layoutVersion += 1
        _changeRevision += 1
        _sweepAfter = System.DateTime.MinValue
        If Not FullDocumentReview() Then Return
        _restAt = 0
        _comparisons = Nothing
        ' Keep still-unmatched entries on a second edit during this sweep.
        ' Pinned evidence needs a native check. Workers keep immutable snapshots,
        ' so a relocated block no longer accepts results from its old position.
        For Each p As Passage In _blocks.Values.ToArray()
            Dim sample As AutoSource = p.Sample
            If _anchors.ContainsKey(sample) Then Continue For
            _blocks.Remove(sample.First)
            If Not p.ProofDone AndAlso Not p.ContentDone AndAlso Not p.ProofSkipped AndAlso Not p.ContentSkipped AndAlso
                p.ComparedSource IsNot sample Then Continue For
            Dim key As System.String = PassageKey(sample)
            Dim matches As System.Collections.Generic.Queue(Of Passage) = Nothing
            If Not _unplaced.TryGetValue(key, matches) Then
                matches = New System.Collections.Generic.Queue(Of Passage)()
                _unplaced.Add(key, matches)
            End If
            matches.Enqueue(p)
        Next
    End Sub

    Private Function RestorePassage(sample As AutoSource, priority As System.Boolean) As System.Boolean
        If _unplaced.Count = 0 Then Return False
        Dim key As System.String = PassageKey(sample)
        Dim matches As System.Collections.Generic.Queue(Of Passage) = Nothing
        If Not _unplaced.TryGetValue(key, matches) Then Return False
        Dim block As Passage = matches.Dequeue()
        If matches.Count = 0 Then _unplaced.Remove(key)
        If block.ComparedSource Is block.Sample Then block.ComparedSource = sample
        block.Sample = sample
        block.LayoutVersion = _layoutVersion
        block.Priority = priority
        _blocks.Add(sample.First, block)
        Return True
    End Function

    ' A new paragraph may occupy the old coordinate of a pinned spelling
    ' card before the scan reaches the card's new position. Retain that
    ' evidence only until the original native range is found and checked.
    Private NotInheritable Class DisplacedProof
        Friend Pin As Microsoft.Office.Interop.Word.Range
        Friend Source As AutoSource
        Friend Findings As AutoSuggestion()
    End Class
    Private ReadOnly _displaced As New System.Collections.Generic.Dictionary(Of System.Int32, DisplacedProof)()

    Private Sub RetainProof(block As Passage, pin As Microsoft.Office.Interop.Word.Range)
        If Not block.ProofDone OrElse pin Is Nothing OrElse pin.Start = block.Sample.First OrElse pin.Start >= pin.End Then Return
        Dim local = _hints.Concat(_suppressed).Where(Function(h) Not h.Deep AndAlso h.Source Is block.Sample).ToArray()
        If local.Any(Function(h) h.Other IsNot Nothing) Then Return
        _displaced(pin.Start) = New DisplacedProof With {.Pin = pin, .Source = block.Sample, .Findings = local}
    End Sub

    Private Sub RecoverProof(block As Passage, area As Microsoft.Office.Interop.Word.Range)
        Dim sample As AutoSource = block.Sample
        Dim saved As DisplacedProof = Nothing
        If Not _displaced.TryGetValue(sample.First, saved) Then Return
        _displaced.Remove(sample.First)
        If saved.Pin.Start <> sample.First OrElse saved.Pin.End <> sample.Finish OrElse saved.Pin.Document IsNot Document OrElse
            saved.Pin.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory OrElse
            Not System.String.Equals(sample.Text, saved.Source.Text, System.StringComparison.Ordinal) OrElse
            sample.ProofingLanguage <> saved.Source.ProofingLanguage OrElse sample.Links.Key <> saved.Source.Links.Key Then Return
        block.ProofDone = True
        For Each h As AutoSuggestion In saved.Findings
            Dim restored = h.AtOffset(h.Offset)
            restored.Source = sample
            restored.PreviewContext = Nothing
            _anchors(sample) = If(area, saved.Pin)
            OfferHint(restored)
        Next
    End Sub

    Private Sub FinishSweep()
        _unplaced.Clear()
        _displaced.Clear()
        For Each obsolete As Passage In _blocks.Values.Where(Function(p) p.LayoutVersion <> _layoutVersion AndAlso
                Not _anchors.ContainsKey(p.Sample) AndAlso
                (_proof.Samples Is Nothing OrElse Not _proof.Samples.Contains(p.Sample)) AndAlso
                (_deep.Samples Is Nothing OrElse Not _deep.Samples.Contains(p.Sample))).ToArray()
            Forget(obsolete.Sample)
        Next
    End Sub

    ' Word moves the live anchor when an earlier paragraph changes length.
    ' Reuse that passage instead of keeping two cache entries for one range.
    ' Match the complete projected text AND the current physical boundaries.
    Private Function ReuseMovedPassage(first As System.Int32, finish As System.Int32, text As System.String,
                                       area As Microsoft.Office.Interop.Word.Range, priority As System.Boolean,
                                       language As System.String, links As AutoLinkMap) As System.Boolean
        Dim prior As AutoSource = Nothing
        For Each pair In _anchors
            Dim sample As AutoSource = pair.Key
            If sample.First = first OrElse sample.Links.Key <> links.Key OrElse
                Not System.String.Equals(sample.Text, text, System.StringComparison.Ordinal) OrElse Not Live(sample) Then Continue For
            Dim pin As Microsoft.Office.Interop.Word.Range = pair.Value
            Try
                If pin.Start <> first OrElse pin.End <> finish OrElse pin.Document IsNot Document OrElse
                    pin.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory Then Continue For
            Catch ex As System.Runtime.InteropServices.COMException
                System.Diagnostics.Trace.WriteLine("InkyAuto.Reindex: " & ex.ToString())
                Continue For
            End Try
            prior = sample
            Exit For
        Next
        If prior Is Nothing Then Return False
        Dim block As Passage = _blocks(prior.First)
        ' An in-flight worker owns its immutable snapshot until validation.
        ' Do not enqueue a second copy while the original is being processed.
        If Not FullDocumentReview() Then
            For Each runner As Lane In {_proof, _deep}
                If runner.Samples IsNot Nothing AndAlso runner.Samples.Contains(prior) Then Return True
            Next
        End If
        If FullDocumentReview() AndAlso prior.ProofingLanguage <> language Then Return False
        Dim updated As New AutoSource(first, finish, text, prior.ProofingLanguage, links)
        If block.ComparedSource Is prior Then block.ComparedSource = updated
        _blocks.Remove(prior.First)
        block.Sample = updated
        block.LayoutVersion = _layoutVersion
        If priority Then block.Priority = True
        _blocks.Add(first, block)
        If area Is Nothing Then area = _anchors(prior)
        _anchors.Remove(prior)
        _anchors.Add(updated, area)
        For Each item As AutoSuggestion In _hints.Concat(_suppressed)
            If item.Source Is prior Then item.Source = updated
            If item.Other Is prior Then item.Other = updated
            If item.PreviewContext IsNot Nothing AndAlso item.PreviewContext.Source Is prior Then item.PreviewContext.Source = updated
        Next
        RequestCardRefresh()
        System.Diagnostics.Trace.WriteLine("InkyAuto.Reindex: retained verified passage at its current Word position.")
        Return True
    End Function

    ' Live reads are for the current edit, paragraph mode and the Outlook
    ' draft adapter. The whole Word story enters via the detached snapshot.
    Private Function CapturePassage(position As System.Int32, priority As System.Boolean, Optional recent As System.Boolean = False) As System.Int32
        If position < 0 OrElse position >= _length OrElse _reviewInterrupted OrElse WaitingInput() Then Return position
        Dim first As System.Int32 = 0
        Dim finish As System.Int32 = _length
        If Not ReviewWindow(position, first, finish) Then
            If priority AndAlso Not _rest.Checked AndAlso _localStart >= 0 Then
                _proof.ClearRequest()
                _deep.ClearRequest()
                _localStart = -1
                _localEnd = 0
                _nearby = -1
            End If
            Return first
        End If
        Dim paragraph As Microsoft.Office.Interop.Word.Range = Document.Range((position), (position)).Paragraphs.First.Range
        first = System.Math.Max(first, paragraph.Start)
        finish = System.Math.Min(finish, paragraph.End)
        If priority AndAlso ContinuousReview() Then
            _editorFirst = first
            _editorEnd = finish
        End If
        If finish <= position OrElse first > position Then Return position + 1
        If Not _rest.Checked Then
            If Not priority AndAlso first <> _localStart Then Return finish
            If priority AndAlso first <> _localStart Then
                _proof.ClearRequest()
                _deep.ClearRequest()
                RequestCardRefresh()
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
        Dim perPassage = If(ContentChecks() = "", _proof.CaptureBudget, System.Math.Min(_proof.CaptureBudget, _deep.CaptureBudget))
        Dim stepSize As System.Int32 = System.Math.Min(3000, System.Math.Max(1, perPassage \ 2))
        first += ((position - first) \ stepSize) * stepSize
        Dim nextPosition As System.Int32 = System.Math.Min(finish, first + stepSize)
        finish = System.Math.Min(finish, first + System.Math.Min(perPassage, stepSize + System.Math.Min(stepSize \ 6, WordAutoReview.SentenceLimit)))
        If _reviewInterrupted OrElse WaitingInput() Then Return position
        Dim slice As Microsoft.Office.Interop.Word.Range = Document.Range((first), (finish))
        If _reviewInterrupted Then Return position
        Dim text As System.String = ReviewText(slice)
        Dim language As System.String = ReadProofingLanguage(slice)
        If _reviewInterrupted Then Return position
        Dim links = ReviewLinks(slice, text)
        If _reviewInterrupted Then Return position
        Return AcceptPassage(New AutoSource(first, finish, text, language, links), slice, priority, recent, nextPosition)
    End Function

    ' The UI thread owns the mutable cache. A worker may supply an already
    ' indexed passage with its local findings, never a live Word Range.
    Private Function AcceptPassage(captured As AutoSource, slice As Microsoft.Office.Interop.Word.Range, priority As System.Boolean,
                                   recent As System.Boolean, nextPosition As System.Int32, Optional prepared As Passage = Nothing,
                                   Optional marks As System.Collections.Generic.List(Of AutoSuggestion) = Nothing) As System.Int32
        Dim first = captured.First
        Dim finish = captured.Finish
        Dim text = captured.Text
        Dim language = captured.ProofingLanguage
        If priority Then
            If _cursor <> first Then
                If _rest.Checked AndAlso _cursor >= 0 AndAlso _cursor < _length Then _nearby = _cursor
                _cursor = first
                If _hints.Count > 1 Then RequestCardRefresh()
            End If
            If _rest.Checked AndAlso System.String.IsNullOrWhiteSpace(text.TrimEnd(Microsoft.VisualBasic.ChrW(7))) AndAlso first > 0 Then _nearby = first - 1
        End If
        Dim prior As System.String = Nothing
        If first = _originFirst Then
            prior = _editOrigin
            _originFirst = -1
            _editOrigin = Nothing
        End If
        Dim previousRevision As System.Int64 = _changeRevision
        Dim old As Passage = Nothing
        ' A split and a merge can cancel out in the document length.
        If FullDocumentReview() AndAlso _blocks.TryGetValue(first, old) AndAlso old.LayoutVersion = _layoutVersion AndAlso
            old.Sample.Finish <> finish Then BeginLayoutChange()
        If _blocks.TryGetValue(first, old) Then
            ' Identical text at a former position may be a different occurrence.
            Dim priorPin As Microsoft.Office.Interop.Word.Range = Nothing
            Dim samePosition As System.Boolean = Not _anchors.TryGetValue(old.Sample, priorPin) OrElse
                (priorPin.Start = first AndAlso priorPin.End = finish)
            Dim sameLinks As System.Boolean = old.Sample.Links.Key = captured.Links.Key
            If samePosition AndAlso sameLinks AndAlso old.Sample.Finish = finish AndAlso System.String.Equals(old.Sample.Text, text, System.StringComparison.Ordinal) AndAlso
                (Not FullDocumentReview() OrElse old.Sample.ProofingLanguage = language) Then
                old.LayoutVersion = _layoutVersion
                If priority Then old.Priority = True
                Return nextPosition
            End If
            If Not samePosition AndAlso _rest.Checked AndAlso priorPin.Start <> first AndAlso priorPin.Start < _length Then
                If FullDocumentReview() Then RetainProof(old, priorPin)
                _nearby = priorPin.Start
            End If
            ' One insertion can shift all following offsets. Replacing cached
            ' slices at those offsets is part of the already observed edit.
            If samePosition AndAlso sameLinks AndAlso old.Sample.ProofingLanguage = language Then prior = PriorForAssessment(old)
            If Not sameLinks Then prior = Nothing
            If _baselineReady AndAlso old.LayoutVersion = _layoutVersion AndAlso (old.Sample.Text <> text OrElse Not sameLinks) Then _changeRevision += 1
            Forget(old.Sample)
        End If
        If System.String.IsNullOrWhiteSpace(text.TrimEnd(Microsoft.VisualBasic.ChrW(7))) Then
            If old IsNot Nothing OrElse prior IsNot Nothing Then RequestWholeReview()
            Return nextPosition
        End If
        If ReuseMovedPassage(first, finish, text, slice, priority OrElse recent, language, captured.Links) Then Return nextPosition
        If FullDocumentReview() AndAlso Not _displaced.ContainsKey(first) AndAlso RestorePassage(captured, priority OrElse recent) Then Return nextPosition
        ' In a full review, keep the completion state for the current
        ' document. Evicting queued passages here used to lose unchecked text
        ' and evicting finished ones would resubmit it on the next idle scan.
        If _blocks.Count >= 400 AndAlso Not FullDocumentReview() Then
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
        Dim accepted As Passage = If(prepared, New Passage With {.Sample = captured})
        accepted.Priority = priority OrElse recent
        accepted.Age = _sequence
        accepted.LayoutVersion = _layoutVersion
        accepted.Revision = If(_changeRevision <> previousRevision OrElse priority OrElse recent, _changeRevision, 0L)
        _blocks(first) = accepted
        If prepared Is Nothing AndAlso FullDocumentReview() AndAlso _length > 12000 AndAlso ContentChecks() <> "" Then accepted.Terms()
        If captured.Links.Key = "" AndAlso MinorCandidate(prior, text) Then _blocks(first).BeforeEdit = prior
        If FullDocumentReview() Then RecoverProof(_blocks(first), slice)
        If prepared Is Nothing Then
            CheckLocalMarks(captured, slice)
        ElseIf marks IsNot Nothing AndAlso marks.Count > 0 AndAlso Not FindingsCleared() Then
            For Each finding As AutoSuggestion In marks
                If finding.Offset < 3000 Then OfferHint(finding)
            Next
            ConsolidateEdits(captured)
        End If
        Return nextPosition
    End Function

    ' Inspect at most one live passage, including second citations, per idle
    ' slice. A single read covers all its cards. No model call for housekeeping.
    Private Function AuditHint(now As System.DateTime, stamp As System.UInt32) As System.Boolean
        ' The current sweep already compares live sources. Do not run a
        ' competing single-passage audit during Word's capture phase.
        If _reviewExistingText AndAlso _rest.Checked AndAlso _restAt < _length Then Return False
        If now < _auditAfter OrElse _hints.Count = 0 OrElse InputChanged(stamp) Then Return False
        _auditAfter = now.AddSeconds(1.5)
        ' Findings produced from a detached copy have no live Range yet.
        ' Bind only actual findings here, never each passage during capture.
        If _reviewExistingText AndAlso _rest.Checked Then
            Dim pending = _hints.FirstOrDefault(Function(item) Live(item.Source) AndAlso Not _anchors.ContainsKey(item.Source))
            If pending IsNot Nothing Then
                Dim source = pending.Source
                If Not SameSource(source) AndAlso Live(source) Then
                    _changeRevision += 1
                    Forget(source)
                    _nearby = source.First
                End If
                Return True
            End If
        End If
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
        If current <> sample.Text OrElse ReviewLinks(area, current).Key <> sample.Links.Key Then
            If block.LayoutVersion = _layoutVersion Then _changeRevision += 1
            Forget(sample)
            If position < _length Then _nearby = position
            System.Diagnostics.Trace.WriteLine("WordAuto.Audit: removed stale evidence")
        End If
        Return True
    End Function

    ' An ordinary edit changes the length of one known paragraph. Keep the read
    ' frontier and clean passages. A structural change still uses the full indexer.
    Private Function ShiftEditedParagraph(selection As Microsoft.Office.Interop.Word.Selection,
                                          newLength As System.Int32) As System.Boolean
        If _reviewWindows IsNot Nothing OrElse Not ContinuousReview() OrElse _editorFirst < 0 Then Return False
        If selection Is Nothing Then
            If _reviewExistingText OrElse _pendingReviewPosition < 0 Then Return False
        ElseIf selection.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory OrElse selection.Document IsNot Document Then
            Return False
        End If
        If (_pendingReviewPosition >= 0 AndAlso (_pendingReviewPosition < _editorFirst OrElse _pendingReviewPosition >= _editorEnd + newLength - _length)) OrElse
            _unplaced.Count > 0 OrElse _displaced.Count > 0 Then Return False
        Dim delta As System.Int32 = newLength - _length
        Dim pos As System.Int32 = If(_pendingReviewPosition >= 0, _pendingReviewPosition, selection.Start)
        If pos < _editorFirst OrElse pos >= _editorEnd + delta OrElse pos >= newLength Then Return False
        Dim area = Document.Range((pos), (pos)).Paragraphs.First.Range
        If System.Math.Min(area.End, newLength) <> _editorEnd + delta OrElse
           _editorEnd - _editorFirst > 3000 OrElse area.End - area.Start > 3000 Then Return False
        ' Enter often splits the active paragraph. Verify both contiguous
        ' boundaries and explicitly queue the old half for a fresh capture.
        Dim split As System.Boolean = area.Start <> _editorFirst
        If split Then
            If area.Start < _editorFirst OrElse area.Start - _editorFirst > 3000 Then Return False
            Dim left = Document.Range((_editorFirst), (_editorFirst)).Paragraphs.First.Range
            If left.Start <> _editorFirst OrElse left.End <> area.Start Then Return False
        End If
        Dim edited As Passage = Nothing
        If _blocks.TryGetValue(_editorFirst, edited) AndAlso edited.Sample.Finish <> _editorEnd Then Return False
        If _blocks.Values.Any(Function(p) p.LayoutVersion <> _layoutVersion) Then Return False
        If split Then RequestWholeReview()
        If edited IsNot Nothing AndAlso (Not split OrElse area.Start <> _editorEnd) Then
            _originFirst = _editorFirst
            _editOrigin = If(split, Nothing, PriorForAssessment(edited))
            Forget(edited.Sample)
        End If
        Dim moved As New System.Collections.Generic.Dictionary(Of AutoSource, AutoSource)()
        Dim suffix = _blocks.Values.Where(Function(p) p.Sample.First >= _editorEnd).ToArray()
        For Each p As Passage In suffix
            _blocks.Remove(p.Sample.First)
        Next
        For Each p As Passage In suffix
            Dim old = p.Sample
            Dim current As New AutoSource(old.First + delta, old.Finish + delta, old.Text, old.ProofingLanguage, old.Links)
            moved.Add(old, current)
            p.Sample = current
            If p.ComparedSource Is old Then p.ComparedSource = current
            _blocks.Add(current.First, p)
            Dim pin As Microsoft.Office.Interop.Word.Range = Nothing
            If _anchors.TryGetValue(old, pin) Then
                _anchors.Remove(old)
                _anchors(current) = pin
            End If
        Next
        For Each item As AutoSuggestion In _hints.Concat(_suppressed)
            RebaseHint(item, moved)
            If item.PreviewContext IsNot Nothing Then RebaseHint(item.PreviewContext, moved)
        Next
        ' Keep worker inputs immutable. Rebase only the UI's copy, even when
        ' validating the same result across several ticks.
        For Each job As Lane In {_proof, _deep}
            If job.Samples Is Nothing Then Continue For
            For i As System.Int32 = 0 To job.Samples.Length - 1
                Dim old = job.Samples(i)
                If Not moved.ContainsKey(old) Then Continue For
                job.Samples(i) = moved(old)
                If job.Verified.Remove(old) Then job.Verified.Add(moved(old))
                If job.InvalidSample Is old Then job.InvalidSample = moved(old)
            Next
            If job.Validation IsNot Nothing Then
                If job.Publishing IsNot Nothing Then
                    For Each finding As AutoSuggestion In job.Publishing.Items
                        RebaseHint(finding, moved)
                    Next
                End If
                job.Validation = New System.Collections.Generic.Queue(Of AutoSource)(
                    job.Validation.Select(Function(source) If(moved.ContainsKey(source), moved(source), source)))
            End If
        Next
        If _nearby >= _editorEnd Then _nearby += delta
        If split Then _nearby = _editorFirst
        If _restAt >= _editorEnd Then _restAt += delta
        If _viewportProbe >= _editorEnd Then _viewportProbe += delta
        ShiftCommentAnchors(_editorFirst, _editorEnd, delta)
        _changeRevision += 1
        _comparisons = Nothing
        Return True
    End Function

    Private Shared Sub RebaseHint(h As AutoSuggestion, moved As System.Collections.Generic.Dictionary(Of AutoSource, AutoSource))
        If moved.ContainsKey(h.Source) Then h.Source = moved(h.Source)
        If h.Other IsNot Nothing AndAlso moved.ContainsKey(h.Other) Then h.Other = moved(h.Other)
    End Sub

    Private Function NextSweep(now As System.DateTime) As System.DateTime
        Return If(ContinuousReview(), now.AddSeconds(_proofSeconds), now.AddMinutes(1))
    End Function

    Private Sub Probe(stamp As System.UInt32, now As System.DateTime)
        If YieldLiveReview() Then Return
        ' Whole-mail review uses the draft boundary, changed ranges and sweep.
        ' Never ask Outlook for a live selection to check the whole message.
        ' In paragraph mode keep the last verified scope while using Inky.
        If Not _reviewExistingText AndAlso Not _rest.Checked AndAlso YieldLiveReview(editorOnly:=True) Then Return
        Dim newLength As System.Int32 = PassageEnd()
        If _reviewExistingText Then
            If InputChanged(stamp) Then Return
        ElseIf YieldLiveReview() Then
            Return
        End If
        Dim priorRevision As System.Int64 = _changeRevision
        Dim selection As Microsoft.Office.Interop.Word.Selection = Nothing
        If _reviewExistingText OrElse Not _rest.Checked Then
            selection = ReviewSelection()
            If _reviewExistingText Then
                If InputChanged(stamp) Then Return
            ElseIf selection Is Nothing OrElse YieldLiveReview(editorOnly:=True) Then
                Return
            End If
        End If
        If _baselineReady AndAlso _length <> newLength AndAlso Not ShiftEditedParagraph(selection, newLength) Then
            _editorFirst = -1
            BeginLayoutChange()
            For Each obsolete As Passage In _blocks.Values.Where(Function(item) item.Sample.First >= newLength AndAlso Not _anchors.ContainsKey(item.Sample)).ToArray()
                Forget(obsolete.Sample)
            Next
            _sweepAfter = System.DateTime.MinValue
        End If
        _length = newLength
        _baselineReady = True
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
        If ContinuousReview() AndAlso priorRevision <> _changeRevision Then
            ' A dedicated multi-window comparison needs a stable revision.
            ' While typing, use the same incremental planner as mixed checks.
            If ContentChecks() = "contradiction" Then _interactiveComparison = True
            If now >= _settleUntil Then _burstEnd = now.AddSeconds(8)
            _settleUntil = If(now.AddMilliseconds(1200) < _burstEnd, now.AddMilliseconds(1200), _burstEnd)
        End If
        _inputStamp = stamp
        _probeAfter = now.AddSeconds(10)
        If _restAt >= _length AndAlso _sweepAfter = System.DateTime.MinValue Then
            If FullDocumentReview() Then FinishSweep()
            _sweepAfter = NextSweep(now)
        End If
    End Sub

    ' A local content result says nothing about consistency with passages that
    ' Word had not read yet. Keep a separate finite queue for each full snapshot.
    Private NotInheritable Class ComparisonWindow
        Friend ReadOnly Focus As AutoSource()
        Friend ReadOnly Context As AutoSource()
        Friend Attempts As System.Int32

        Friend Sub New(targets As AutoSource(), Optional others As AutoSource() = Nothing)
            Focus = targets
            Context = If(others, New AutoSource() {})
        End Sub

        Friend Function AllSources() As AutoSource()
            Return Focus.Concat(Context).ToArray()
        End Function
    End Class

    Private NotInheritable Class ComparisonPlan
        Friend ReadOnly Revision As System.Int64
        Friend ReadOnly Sequence As System.Int64
        Friend ReadOnly Windows As New System.Collections.Generic.Queue(Of ComparisonWindow)()
        Friend ReadOnly Ordered As Passage()
        Friend ReadOnly Selective As System.Boolean
        Friend Completed As System.Int32
        Friend Incomplete As System.Boolean
        ' Start with the selected substantive checks, then alternate with
        ' dedicated consistency windows. Neither queue retires the other.
        Friend YieldToContent As System.Boolean = True

        Private ReadOnly _capacity As System.Int32

        Friend Sub New(current As Passage(), revisionNumber As System.Int64, sequenceNumber As System.Int64, capacity As System.Int32)
            _capacity = capacity
            Revision = revisionNumber
            Sequence = sequenceNumber
            Ordered = current.OrderBy(Function(p) p.Sample.First).ToArray()
            If Ordered.Length = 0 Then Return
            If Ordered.Sum(Function(p) CLng(p.Sample.Text.Length)) <= capacity Then
                Windows.Enqueue(New ComparisonWindow(Ordered.Select(Function(p) p.Sample).ToArray()))
                Return
            End If
            ' A pair of groups must fit this model's source and context limits.
            Dim half = capacity \ 2
            Dim groups As New System.Collections.Generic.List(Of AutoSource())()
            Dim group As New System.Collections.Generic.List(Of AutoSource)()
            Dim size As System.Int32 = 0
            For Each block As Passage In Ordered
                If block.Sample.Text.Length > half Then
                    Incomplete = True
                    Continue For
                End If
                If size + block.Sample.Text.Length > half Then
                    groups.Add(group.ToArray())
                    group.Clear()
                    size = 0
                End If
                group.Add(block.Sample)
                size += block.Sample.Text.Length
            Next
            If group.Count > 0 Then groups.Add(group.ToArray())
            Selective = groups.Count > 4
            If Not Selective AndAlso groups.Count > 1 Then
                For i As System.Int32 = 0 To groups.Count - 2
                    For j As System.Int32 = i + 1 To groups.Count - 1
                        Windows.Enqueue(New ComparisonWindow(groups(i).Concat(groups(j)).ToArray()))
                    Next
                Next
            Else
                ' Bound the number of requests for long documents. After an edit
                ' compare changed groups and finish any outstanding work.
                Dim pending As New System.Collections.Generic.HashSet(Of AutoSource)(
                    Ordered.Where(Function(p) p.ComparedSource IsNot p.Sample).Select(Function(p) p.Sample))
                For Each targets As AutoSource() In groups
                    If Not Selective OrElse targets.Any(Function(s) pending.Contains(s)) Then Windows.Enqueue(New ComparisonWindow(targets))
                Next
            End If
        End Sub

        Friend Function Current(revisionNumber As System.Int64, sequenceNumber As System.Int64) As System.Boolean
            Return Revision = revisionNumber AndAlso Sequence = sequenceNumber
        End Function

        Friend Function NextWindow() As ComparisonWindow
            Dim window As ComparisonWindow = Windows.Peek()
            If Not Selective OrElse window.Context.Length > 0 OrElse window.Attempts <> 0 Then Return window
            Dim targets = window.Focus.ToList()
            Dim size As System.Int32 = _capacity - targets.Sum(Function(s) s.Text.Length)
            Dim others As New System.Collections.Generic.List(Of AutoSource)()
            Dim center As System.Int32 = targets(0).First
            Dim nearby = Ordered.OrderBy(Function(p) System.Math.Abs(p.Sample.First - center))
            For Each p As Passage In RelatedContext(targets, Ordered).Concat(Ordered.Take(1)).
                    Concat(Ordered.Skip(Ordered.Length - 1)).Concat(nearby)
                If targets.Contains(p.Sample) OrElse others.Contains(p.Sample) OrElse p.Sample.Text.Length > size Then Continue For
                others.Add(p.Sample)
                size -= p.Sample.Text.Length
                If size <= 0 Then Exit For
            Next
            Return New ComparisonWindow(window.Focus, others.ToArray())
        End Function

        Friend Sub Finish(window As ComparisonWindow, invalid As System.Boolean, saturated As System.Boolean)
            Windows.Dequeue()
            If invalid AndAlso window.Attempts = 0 Then
                window.Attempts += 1
                Windows.Enqueue(window)
                Return
            End If
            If Not invalid AndAlso saturated AndAlso window.Focus.Length > 1 AndAlso
                (window.Focus.Length >= 16 OrElse window.Context.Length = 0) Then
                ' Split the focus but retain BOTH sides as evidence for each retry.
                Dim middle As System.Int32 = window.Focus.Length \ 2
                Dim left = window.Focus.Take(middle).ToArray()
                Dim right = window.Focus.Skip(middle).ToArray()
                Windows.Enqueue(New ComparisonWindow(left, right.Concat(window.Context).ToArray()))
                Windows.Enqueue(New ComparisonWindow(right, left.Concat(window.Context).ToArray()))
                Return
            End If
            If invalid OrElse saturated Then
                Incomplete = True
            ElseIf Selective Then
                For Each block As Passage In Ordered
                    If window.Focus.Contains(block.Sample) Then block.ComparedSource = block.Sample
                Next
            End If
            Completed += 1
            YieldToContent = True
        End Sub
    End Class

    Private _comparisons As ComparisonPlan

    Private Function WantsComparison() As System.Boolean
        If Not FullDocumentReview() OrElse _interactiveComparison OrElse ContentChecks() <> "contradiction" Then Return False
        ' Keep exact pairwise comparison for a small number of windows.
        ' Longer documents use the same cross-section pass as mixed reviews.
        Dim total = _blocks.Values.Sum(Function(p) CLng(p.Sample.Text.Length))
        Return total <= _deep.Budget OrElse (total <= 2L * _deep.Budget AndAlso
            _blocks.Values.All(Function(p) p.Sample.Text.Length <= _deep.Budget \ 2))
    End Function

    Private Function OtherChecks() As System.String
        Return System.String.Join(",", ContentChecks().Split(","c).Where(Function(kind) kind <> "contradiction"))
    End Function

    Private Function CurrentComparisons() As ComparisonPlan
        If Not WantsComparison() OrElse _comparisons Is Nothing OrElse Not _comparisons.Current(_changeRevision, _sequence) Then Return Nothing
        Return _comparisons
    End Function

    Private Sub PrepareComparisons()
        If FindingsCleared() Then Return
        If Not WantsComparison() OrElse _deep.Unavailable OrElse _restAt < _length OrElse
           Not _baselineReady OrElse CurrentComparisons() IsNot Nothing Then Return
        Dim current = _blocks.Values.Where(Function(p) p.LayoutVersion = _layoutVersion AndAlso InReviewScope(p.Sample)).ToArray()
        _comparisons = New ComparisonPlan(current, _changeRevision, _sequence, _deep.Budget)
        If _comparisons.Selective Then
            ' Uneven passage sizes can need five or more half-windows even
            ' when their combined length fits two requests. Include a synthesis.
            _comparisons = Nothing
            _interactiveComparison = True
            Return
        End If
        ReviewTrace("Plan revision=" & _changeRevision.ToString() & " passages=" & current.Length.ToString() &
            " windows=" & _comparisons.Windows.Count.ToString() & " selective=" & _comparisons.Selective.ToString())
    End Sub

    Private Sub ResetComparisons()
        _wholeRevision = -1
        _overviewDetail = ""
        _interactiveComparison = False
        _lastWhole = System.DateTime.MinValue
        _comparisons = Nothing
        _wholeNeeded = False
        _lastExtracts = False
        For Each block As Passage In _blocks.Values
            block.ContentRepair = False
            block.BeforeEdit = Nothing
            block.MeaningRetained = False
            block.Claim = Nothing
            block.Landmark = False
            block.ComparedSource = Nothing
        Next
    End Sub

    Private Function ReviewDue(runner As Lane) As System.DateTime
        If _reviewExistingText AndAlso Not _rest.Checked Then Return runner.NextRun
        If ContinuousReview() Then
            Dim due As System.DateTime = runner.NextRun
            If _settleUntil > due AndAlso _blocks.Values.Any(Function(p) p.Sample.First = _cursor AndAlso p.NeedsReview(runner.Deep)) AndAlso
                Not _blocks.Values.Any(Function(p) p.Sample.First <> _cursor AndAlso p.NeedsReview(runner.Deep)) Then due = _settleUntil
            If runner.Deep AndAlso OverviewPending() AndAlso NextWholeAt() > due AndAlso Not PendingSupplement(runner) AndAlso
                Not _blocks.Values.Any(Function(p) p.LayoutVersion = _layoutVersion AndAlso p.NeedsReview(True)) Then due = NextWholeAt()
            Return due
        End If
        Dim intervalEnd As System.DateTime = runner.LastStart.AddSeconds(If(runner.Deep, _contentSeconds, _proofSeconds))
        Return If(runner.NextRun > intervalEnd, runner.NextRun, intervalEnd)
    End Function

    Private Function PendingSupplement(runner As Lane) As System.Boolean
        Return _rest.Checked AndAlso _restAt >= _length AndAlso runner.SentRevision <> _changeRevision AndAlso
            _needsSupplement IsNot Nothing AndAlso _needsSupplement.Invoke() AndAlso
            _supplementLane IsNot Nothing AndAlso runner Is _supplementLane.Invoke()
    End Function

    Private Function HasReviewTrigger(runner As Lane) As System.Boolean
        If FindingsCleared() Then Return False
        If runner.Unavailable Then Return False
        If runner.Deep AndAlso _reviewExistingText AndAlso _commentsPending AndAlso Not _deferredComments Then Return False
        If FullDocumentReview() Then
            ' Revision zero is a real document. A dispatched batch covers only
            ' its focus passages, not all text captured in the same revision.
            ' Never close a substantive check on a partial view of the document.
            ' Give both requests the entire initial snapshot whenever it fits.
            If Not _baselineReady OrElse _restAt < _length OrElse (runner.Deep AndAlso ContentChecks() = "") Then Return False
            If runner.Failures >= 2 AndAlso runner.SentRevision = _changeRevision Then Return False
            If PendingSupplement(runner) Then Return True
            If runner.Deep AndAlso WantsComparison() Then
                Dim plan As ComparisonPlan = CurrentComparisons()
                If plan IsNot Nothing AndAlso plan.Windows.Count > 0 Then Return True
                If OtherChecks() = "" Then Return False
            End If
            If runner.Deep AndAlso OverviewPending() AndAlso Not _blocks.Values.Any(Function(p) p.LayoutVersion = _layoutVersion AndAlso p.NeedsReview(True)) Then Return True
            Return _blocks.Values.Any(Function(p) p.LayoutVersion = _layoutVersion AndAlso p.NeedsReview(runner.Deep) AndAlso
                (Not runner.Deep OrElse Not AwaitingAssessment(p)))
        End If
        ' Before the first draft edit there is nothing to send. Local mode is still visit-based.
        If runner.Deep AndAlso _criteriaPending Then Return True
        If runner.SentRevision <> _changeRevision Then Return True
        Return Not _rest.Checked AndAlso _localStart >= 0 AndAlso runner.SentVisit <> _localVisit
    End Function

    Private _contentBackground As ReviewBackground
    Private _backgroundDetail As System.String = ""
    Private _supplementLane As System.Func(Of Lane)
    Private _needsSupplement As System.Func(Of System.Boolean)
    Private _prepareSupplement As System.Func(Of ReviewSupplement)
    Private _publishSupplement As System.Action(Of ReviewSupplement, AutoResult)
    Private _resetSupplement As System.Action

    ' Persist only scheduling metadata when API diagnostics are already enabled.
    ' Never include prompts, model output, paths, document text or identities.
    Private ReadOnly _reviewId As System.String = System.Guid.NewGuid().ToString("N").Substring(0, 12)
    Private Shared ReadOnly ReviewLogGate As New System.Object()

    Private Sub ReviewTrace(detail As System.String)
        System.Diagnostics.Trace.WriteLine("WordAuto." & detail)
        Try
            If Not _reviewExistingText OrElse Not ThisAddIn._context.INI_APIDebug Then Return
            Dim folder As System.String = System.IO.Path.Combine(
                System.Environment.GetFolderPath(System.Environment.SpecialFolder.LocalApplicationData), "RedInk")
            Dim path As System.String = System.IO.Path.Combine(folder, "RI_InkyAuto.log")
            Dim entry As System.String = System.DateTimeOffset.Now.ToString("o", System.Globalization.CultureInfo.InvariantCulture) &
                " session=" & _reviewId & " " & detail & System.Environment.NewLine
            SyncLock ReviewLogGate
                System.IO.Directory.CreateDirectory(folder)
                If System.IO.File.Exists(path) AndAlso New System.IO.FileInfo(path).Length > 524288 Then
                    Dim prior As System.String = path & ".previous"
                    If System.IO.File.Exists(prior) Then System.IO.File.Delete(prior)
                    System.IO.File.Move(path, prior)
                End If
                System.IO.File.AppendAllText(path, entry, System.Text.Encoding.UTF8)
            End SyncLock
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("WordAuto.Log " & ex.GetType().Name)
        End Try
    End Sub

    Private _contentNext As System.Boolean

    ' Compare only snapshots from the permitted scope. Weight shared identifiers and
    ' terms by their rarity in this document. Never make a finding from a score.
    Private Shared Function RelatedContext(focus As System.Collections.Generic.List(Of AutoSource),
            candidates As Passage()) As Passage()
        Dim selected As New System.Collections.Generic.HashSet(Of AutoSource)(focus)
        Dim frequency As New System.Collections.Generic.Dictionary(Of System.String, System.Int32)(System.StringComparer.OrdinalIgnoreCase)
        For Each p As Passage In candidates
            If selected.Contains(p.Sample) Then
                For Each term As System.String In p.Terms()
                    frequency(term) = 0
                Next
            End If
        Next
        Dim sharedTerms As New System.Collections.Generic.Dictionary(Of Passage, System.String())()
        For Each p As Passage In candidates
            If selected.Contains(p.Sample) Then Continue For
            Dim overlap = p.Terms().Where(Function(key) frequency.ContainsKey(key)).ToArray()
            If overlap.Length = 0 Then Continue For
            sharedTerms.Add(p, overlap)
            For Each term As System.String In overlap
                frequency(term) += 1
            Next
        Next
        Return sharedTerms.Keys.OrderByDescending(Function(p) sharedTerms(p).Sum(
            Function(key) System.Math.Min(key.Length, 12) / CDbl(frequency(key))) / System.Math.Sqrt(8.0R + p.Terms().Length)).
            ThenBy(Function(p) p.Sample.First).Take(4).ToArray()
    End Function

    ' Content is change driven. A deadline is a minimum spacing between
    ' integrations, never a reason to call an unchanged document again.
    Private Function OverviewPending() As System.Boolean
        Return FullDocumentReview() AndAlso Not WantsComparison() AndAlso (_wholeRevision < 0 OrElse _wholeNeeded) AndAlso
            _blocks.Values.Any(Function(p) p.LayoutVersion = _layoutVersion AndAlso p.ContentDone)
    End Function

    Private Shared Function EvidenceText(p As Passage, allowance As System.Int32, atEnd As System.Boolean,
                                         ByRef start As System.Int32) As System.String
        start = 0
        If allowance <= 0 Then Return System.String.Empty
        Dim value = p.Sample.Text
        If value.Length <= allowance Then Return value
        start = If(atEnd, value.Length - allowance, 0)
        If p.Claim IsNot Nothing Then
            Dim at = value.IndexOf(p.Claim, System.StringComparison.Ordinal)
            If at >= 0 Then start = System.Math.Max(0, System.Math.Min(value.Length - allowance, at - (allowance - p.Claim.Length) \ 2))
        End If
        If System.Char.IsLowSurrogate(value(start)) Then start += 1
        Dim finish As System.Int32 = System.Math.Min(value.Length, start + allowance)
        If finish > start AndAlso System.Char.IsHighSurrogate(value(finish - 1)) Then finish -= 1
        Return value.Substring(start, finish - start)
    End Function

    ' Full sources whenever possible. Otherwise pool exact extracts across
    ' sections. Include both ends and give each section a turn before taking
    ' more claims from a section already represented.
    Private Sub CrossSectionEvidence(ordered As Passage(), budget As System.Int32,
                                    batch As System.Collections.Generic.List(Of AutoSource), ByRef excerpts As System.String(),
                                    ByRef starts As System.Int32())
        Dim chosen As New System.Collections.Generic.HashSet(Of Passage)()
        Dim ends As System.Int32 = ordered(0).Sample.Text.Length + ordered(ordered.Length - 1).Sample.Text.Length
        Dim keepEnds = ends <= budget \ 2 AndAlso ordered.Length > 1
        Dim target As System.Int32 = System.Math.Min(ordered.Length, System.Math.Max(2, (budget - If(keepEnds, ends, 0)) \ 180))
        chosen.Add(ordered(0))
        chosen.Add(ordered(ordered.Length - 1))
        Dim groups = ordered.GroupBy(Function(p) p.Section).Select(Function(group)
            Return New System.Collections.Generic.Queue(Of Passage)(group.OrderByDescending(Function(p) p.Claim IsNot Nothing).
                ThenByDescending(Function(p) p.Landmark).ThenBy(Function(p) p.Sample.First))
        End Function).ToArray()
        While chosen.Count < target AndAlso groups.Any(Function(q) q.Count > 0)
            For Each queue In groups
                While queue.Count > 0 AndAlso Not chosen.Add(queue.Dequeue())
                End While
                If chosen.Count >= target Then Exit For
            Next
        End While
        Dim remaining = chosen.Count
        Dim room = budget
        Dim offsets As New System.Collections.Generic.List(Of System.Int32)()
        Dim texts As New System.Collections.Generic.List(Of System.String)()
        For Each p In chosen.OrderByDescending(Function(block) block Is ordered(0) OrElse block Is ordered(ordered.Length - 1)).
            ThenBy(Function(block) block.Sample.Text.Length).ThenBy(Function(block) block.Sample.First)
            Dim keep As System.Boolean = keepEnds AndAlso (p Is ordered(0) OrElse p Is ordered(ordered.Length - 1))
            Dim offset As System.Int32
            Dim part As System.String = EvidenceText(p, If(keep, p.Sample.Text.Length, room \ remaining), p Is ordered(ordered.Length - 1), offset)
            remaining -= 1
            If part.Length = 0 Then Continue For
            room -= part.Length
            offsets.Add(offset)
            texts.Add(part)
            batch.Add(p.Sample)
        Next
        excerpts = texts.ToArray()
        starts = offsets.ToArray()
        ReviewTrace("Cross-section evidence sections=" & groups.Length.ToString() & " passages=" & batch.Count.ToString() &
            " represented=" & chosen.Select(Function(p) p.Section).Distinct().Count().ToString())
    End Sub

    Private Sub StartFullContent(runner As Lane, now As System.DateTime, stamp As System.UInt32, checks As System.String)
        Dim ordered = _blocks.Values.Where(Function(p) p.LayoutVersion = _layoutVersion AndAlso InReviewScope(p.Sample)).
            OrderBy(Function(p) p.Sample.First).ToArray()
        If ordered.Length = 0 Then Return
        Dim maxText As System.Int32 = runner.Budget
        Dim whole As System.Boolean = ordered.Sum(Function(p) CLng(p.Sample.Text.Length)) <= maxText
        Dim pending = ordered.Where(Function(p) p.NeedsReview(True)).ToArray()
        Dim dirty = pending.Where(Function(p) Not AwaitingAssessment(p)).ToArray()
        ' A bad suggestion and an exhausted response are distinct. Group only
        ' the failed citations for one short follow-up, preserving all other results.
        Dim repair = dirty.Any(Function(p) p.ContentRepair)
        If repair Then dirty = dirty.Where(Function(p) p.ContentRepair).ToArray()
        Dim batch As New System.Collections.Generic.List(Of AutoSource)()
        Dim extracts As System.String() = Nothing
        Dim starts As System.Int32() = Nothing
        Dim room As System.Int32 = maxText
        Dim extra As ReviewSupplement = Nothing
        If PendingSupplement(runner) AndAlso _prepareSupplement IsNot Nothing Then extra = _prepareSupplement.Invoke()
        If dirty.Length = 0 Then
            If pending.Length > 0 OrElse Not OverviewPending() OrElse now < NextWholeAt() Then
                If extra IsNot Nothing Then DispatchReview(runner, now, stamp, {ordered(0).Sample}, 0, checks, extra)
                Return
            End If
            runner.ReviewMode = "overview"
            If whole Then
                batch.AddRange(ordered.Select(Function(p) p.Sample))
            Else
                CrossSectionEvidence(ordered, maxText, batch, extracts, starts)
            End If
        Else
            Dim initial As System.Boolean = _wholeRevision < 0
            ' Once the overall pass is due it can answer both questions in one
            ' request. Do not repeat an incomplete or saturated full request.
            If whole AndAlso Not repair AndAlso Not initial AndAlso now >= NextWholeAt() AndAlso
                runner.InvalidSample Is Nothing AndAlso dirty.Length = pending.Length AndAlso
                ordered.All(Function(p) Not p.ContentSkipped AndAlso p.ContentBatchLimit >= ordered.Length) Then
                dirty = ordered
                initial = True
            End If
            Dim allFocus As System.Boolean = whole AndAlso initial AndAlso runner.InvalidSample Is Nothing AndAlso
                dirty.Length = ordered.Length AndAlso dirty.All(Function(p) p.ContentBatchLimit >= dirty.Length)
            Dim limit As System.Int32 = System.Int32.MaxValue
            Dim focusRoom As System.Int32 = If(whole, maxText, maxText - maxText \ 6)
            If runner.InvalidSample IsNot Nothing AndAlso Not dirty.Any(Function(p) p.Sample Is runner.InvalidSample) Then runner.InvalidSample = Nothing
            For Each p As Passage In dirty
                If runner.InvalidSample IsNot Nothing AndAlso p.Sample IsNot runner.InvalidSample Then Continue For
                If Not repair AndAlso Not allFocus AndAlso p.Sample.First = _cursor AndAlso now < _settleUntil AndAlso dirty.Length > 1 Then Continue For
                If p.Sample.Text.Length > room AndAlso batch.Count = 0 Then
                    p.ContentProblem = AutoReviewIssue.SourceLimit
                    p.ContentRepair = False
                    p.ContentSkipped = True
                    ReviewTrace("Content incomplete: passage larger than model budget")
                    Continue For
                End If
                If batch.Count > 0 AndAlso Not repair AndAlso p.ContentBatchLimit <> limit Then Exit For
                limit = If(repair, System.Int32.MaxValue, p.ContentBatchLimit)
                If batch.Count >= limit OrElse (batch.Count > 0 AndAlso focusRoom < p.Sample.Text.Length) Then Exit For
                batch.Add(p.Sample)
                focusRoom -= p.Sample.Text.Length
                room -= p.Sample.Text.Length
            Next
            runner.ReviewMode = If(repair, "repair", If(batch.Count = ordered.Length, "document", If(initial, "section", "update")))
            If Not initial AndAlso Not repair Then _wholeNeeded = True
        End If
        Dim count As System.Int32 = batch.Count
        If count = 0 Then
            If extra IsNot Nothing Then DispatchReview(runner, now, stamp, {ordered(0).Sample}, 0, checks, extra)
            Return
        End If
        Dim split As System.Boolean = Not repair AndAlso runner.ReviewMode = "section" AndAlso
            dirty.Length > 0 AndAlso dirty(0).ContentBatchLimit < System.Int32.MaxValue
        If repair OrElse runner.ReviewMode = "section" OrElse runner.ReviewMode = "update" Then
            ' Edits need applicable premises and distant anchors, not repeated
            ' copies of an entire large document. The global pass follows later.
            ' Repeating the whole text as context on every retry defeats batching.
            Dim neighbors As System.Int32 = System.Int32.MaxValue
            If repair Then
                room = System.Math.Min(room, 6000)
                neighbors = 6
            ElseIf split OrElse runner.ReviewMode = "update" Then
                room = System.Math.Min(room, 12000)
                neighbors = If(split, 12, 32)
            End If
            Dim present As New System.Collections.Generic.HashSet(Of AutoSource)(batch)
            Dim context As New System.Collections.Generic.List(Of Passage) From {ordered(0), ordered(ordered.Length - 1)}
            If (repair OrElse runner.ReviewMode = "update" OrElse count <= 8) AndAlso
                (ordered.Length > count + 32 OrElse Not whole) Then context.AddRange(RelatedContext(batch, ordered))
            context.AddRange(ordered.Where(Function(p) p.Claim IsNot Nothing OrElse p.Landmark))
            Dim first As System.Int32 = batch(0).First
            Dim last As System.Int32 = batch(count - 1).First
            context.AddRange(ordered.OrderBy(Function(p) System.Math.Min(System.Math.Abs(p.Sample.First - first), System.Math.Abs(p.Sample.First - last))))
            For Each p As Passage In context
                If batch.Count - count >= neighbors Then Exit For
                If room <= 0 Then Exit For
                If p.ContentSkipped OrElse p.Sample.Text.Length > room OrElse Not present.Add(p.Sample) Then Continue For
                batch.Add(p.Sample)
                room -= p.Sample.Text.Length
            Next
        End If
        DispatchReview(runner, now, stamp, batch.ToArray(), count, checks, extra, extracts, starts)
    End Sub

    Private Sub RecordWholeReview(runner As Lane, now As System.DateTime, reply As AutoResult)
        If runner.ReviewMode = "section" OrElse runner.ReviewMode = "update" Then
            For i As System.Int32 = 0 To runner.FocusCount - 1
                Dim sample = runner.Samples(i)
                If Not Live(sample) Then Continue For
                Dim block = _blocks(sample.First)
                block.Section = runner.LastStart.Ticks
                If reply.Claims.ContainsKey(i) Then block.Claim = reply.Claims(i)
            Next
            If reply.Extra Is Nothing Then Return
            Dim ids = TryCast(reply.Extra("landmarks"), Newtonsoft.Json.Linq.JArray)
            If ids Is Nothing Then Return
            For Each token As Newtonsoft.Json.Linq.JToken In ids.Take(16)
                Dim index As System.Int32
                If token.Type <> Newtonsoft.Json.Linq.JTokenType.Integer OrElse Not System.Int32.TryParse(token.ToString(), index) OrElse
                    index < 0 OrElse index >= runner.FocusCount Then Continue For
                Dim sample = runner.Samples(index)
                If Live(sample) Then _blocks(sample.First).Landmark = True
            Next
        ElseIf runner.ReviewMode = "document" OrElse runner.ReviewMode = "overview" Then
            If runner.ReviewMode = "document" AndAlso reply.ContentAtLimit Then
                _wholeNeeded = True
                Return
            End If
            _wholeRevision = runner.SentRevision
            _wholeNeeded = runner.SentRevision <> _changeRevision
            _lastWhole = now
            _overviewDetail = If(runner.ReviewMode = "overview" AndAlso Not _wholeNeeded, OverviewDetail(reply, _overviewWarning), "")
            _lastExtracts = runner.Excerpts
            ReviewTrace("Whole review mode=" & runner.ReviewMode & " outputLimit=" & reply.ContentAtLimit.ToString() &
                " invalid=" & reply.InvalidResponse.ToString() & " rejected=" & reply.Rejected.ToString())
        End If
    End Sub

    Private Sub StartReview(runner As Lane, now As System.DateTime, stamp As System.UInt32)
        ' One independent worker per configured model. No duplicate dispatch
        ' on a lane while its result is still being validated on the UI thread.
        If runner.Pending IsNot Nothing OrElse WordTypingPauseActive() Then Return
        If Not _detachedDispatch Then
            If Not _behindChat AndAlso Not ReviewHostVisible() Then Return
            If _rest.Checked AndAlso ((_nearby >= 0 AndAlso Not ContinuousReview()) OrElse _pendingReviewPosition >= 0 OrElse _inputStamp <> stamp) Then Return
            If InputChanged(stamp) Then Return
        End If
        If runner.Deep AndAlso _reviewExistingText AndAlso _commentsPending AndAlso Not _deferredComments AndAlso
            _baselineReady AndAlso _restAt >= _length AndAlso ContentChecks() <> "" Then
            ' A pending comment thread is not a reason to lose the whole text
            ' review. Never read Office from here or send partially read threads.
            If _commentWaitUntil = System.DateTime.MinValue Then
                _commentWaitUntil = now.AddSeconds(3)
                ReviewTrace("Content waiting for initial comment context")
            ElseIf now >= _commentWaitUntil Then
                _deferredComments = True
                _commentsIncomplete = True
                ReviewTrace("Comments deferred, reviewing complete body snapshot")
            End If
        End If
        If now < ReviewDue(runner) Then Return
        If Not HasReviewTrigger(runner) Then Return
        If runner.InvalidSample IsNot Nothing AndAlso (runner.SentRevision <> _changeRevision OrElse Not Live(runner.InvalidSample) OrElse Not InReviewScope(runner.InvalidSample)) Then runner.InvalidSample = Nothing
        Dim checks As System.String = If(runner.Deep, ContentChecks(), "spelling,grammar,punctuation,style")
        If checks = "" Then Return
        Dim complete As System.Boolean = FullDocumentReview()
        If ContinuousReview() AndAlso runner.Deep AndAlso Not WantsComparison() Then
            StartFullContent(runner, now, stamp, checks)
            Return
        End If
        If runner.Deep AndAlso WantsComparison() Then
            Dim plan As ComparisonPlan = CurrentComparisons()
            checks = OtherChecks()
            Dim localPending As System.Boolean = checks.Length > 0 AndAlso
                _blocks.Values.Any(Function(p) p.LayoutVersion = _layoutVersion AndAlso p.NeedsReview(True))
            If plan Is Nothing Then Return
            If plan.Windows.Count > 0 AndAlso (Not plan.YieldToContent OrElse Not localPending) Then
                runner.Comparison = plan
                runner.Window = plan.NextWindow()
                Dim points As ReviewSupplement = If(PendingSupplement(runner) AndAlso _prepareSupplement IsNot Nothing,
                    _prepareSupplement.Invoke(), Nothing)
                DispatchReview(runner, now, stamp, runner.Window.AllSources(), runner.Window.Focus.Length,
                               "contradiction", points)
                Return
            End If
            If Not localPending Then
                If Not PendingSupplement(runner) Then Return
                checks = ContentChecks()
            End If
        End If
        Dim capacity As System.Int32 = runner.Budget
        Dim size As System.Int32 = capacity
        Dim maxPassages As System.Int32 = System.Int32.MaxValue
        Dim batch As New System.Collections.Generic.List(Of AutoSource)()
        Dim eligible = _blocks.Values.Where(Function(p) InReviewScope(p.Sample) AndAlso (Not complete OrElse p.LayoutVersion = _layoutVersion))
        If complete AndAlso runner.InvalidSample IsNot Nothing Then
            Dim retryBlock As Passage = _blocks(runner.InvalidSample.First)
            If retryBlock.LayoutVersion <> _layoutVersion OrElse Not retryBlock.NeedsReview(runner.Deep) Then runner.InvalidSample = Nothing
        End If
        Dim candidates = eligible.Where(Function(p) p.LayoutVersion = _layoutVersion AndAlso p.NeedsReview(runner.Deep)).
            OrderByDescending(Function(p) p.Sample Is runner.InvalidSample).
            ThenByDescending(Function(p) _rest.Checked AndAlso p.Revision > runner.SentRevision).
            ThenByDescending(Function(p) p.Revision).
            ThenByDescending(Function(p) p.Sample.First = _cursor).
            ThenByDescending(Function(p) _rest.Checked AndAlso p.Sample.First <= _viewEnd AndAlso _viewPosition < p.Sample.Finish).
            ThenByDescending(Function(p) p.Priority).
            ThenBy(Function(p) If(_rest.Checked, p.Age, CLng(System.Math.Abs(p.Sample.First - _cursor)))).ToArray()
        Dim repairProof As System.Boolean = complete AndAlso Not runner.Deep AndAlso runner.InvalidSample Is Nothing AndAlso
            candidates.Any(Function(p) p.ProofRepair)
        For Each p As Passage In candidates
            If complete AndAlso Not runner.Deep AndAlso p.ProofRepair <> repairProof AndAlso runner.InvalidSample Is Nothing Then Continue For
            If Not repairProof AndAlso ContinuousReview() AndAlso Not runner.Deep AndAlso p.Sample.First = _cursor AndAlso now < _settleUntil AndAlso candidates.Length > 1 Then Continue For
            If runner.InvalidSample IsNot Nothing AndAlso runner.InvalidSample IsNot p.Sample Then Continue For
            Dim required As System.Int32 = p.Sample.Text.Length
            If complete AndAlso Not runner.Deep Then
                If p.ProofParts.Count > 0 Then required = p.ProofParts.Peek().Item2
                While required > capacity AndAlso p.SplitProof()
                    required = p.ProofParts.Peek().Item2
                End While
            End If
            If complete AndAlso required > capacity Then
                ' A projected passage can exceed the limit even for a bounded
                ' physical slice. Skip only this snapshot in this check.
                If runner.Deep Then
                    p.ContentSkipped = True
                    p.ContentProblem = AutoReviewIssue.SourceLimit
                    p.ContentRepair = False
                Else
                    p.ProofSkipped = True
                    p.ProofProblem = AutoReviewIssue.SourceLimit
                    p.ProofRepair = False
                End If
                System.Diagnostics.Trace.WriteLine("InkyAuto." & runner.Caption & ": projected passage exceeds the request limit.")
                Continue For
            End If
            If complete Then
                Dim batchLimit As System.Int32 = If(runner.Deep, p.ContentBatchLimit, p.ProofBatchLimit)
                If batch.Count >= batchLimit Then Continue For
                If required <= size Then maxPassages = System.Math.Min(maxPassages, batchLimit)
            End If
            If batch.Count >= maxPassages Then Exit For
            If required > size Then Continue For
            batch.Add(p.Sample)
            If runner.InvalidSample Is p.Sample Then
                size -= required
                Exit For
            End If
            size -= required
        Next
        Dim extra As ReviewSupplement = Nothing
        Dim pointsOnly As System.Boolean = False
        If _rest.Checked AndAlso _prepareSupplement IsNot Nothing AndAlso _supplementLane IsNot Nothing AndAlso
            runner Is _supplementLane.Invoke() AndAlso _proof.Supplement Is Nothing AndAlso _deep.Supplement Is Nothing Then
            extra = _prepareSupplement.Invoke()
            If extra IsNot Nothing AndAlso batch.Count = 0 Then
                ' Deleting an answer can leave only previously reviewed passages.
                Dim remaining = eligible.FirstOrDefault(Function(p) p.LayoutVersion = _layoutVersion)
                If remaining IsNot Nothing Then
                    batch.Add(remaining.Sample)
                    pointsOnly = True
                End If
            End If
        End If
        If batch.Count = 0 Then Return
        Dim count As System.Int32 = If(pointsOnly, 0, batch.Count)
        If complete Then batch = batch.OrderBy(Function(sample) sample.First).ToList()
        DispatchReview(runner, now, stamp, batch.ToArray(), count, checks, extra)
    End Sub

    Private Sub DispatchReview(runner As Lane, now As System.DateTime, stamp As System.UInt32,
            samples As AutoSource(), count As System.Int32, checks As System.String, extra As ReviewSupplement,
            Optional extracts As System.String() = Nothing, Optional starts As System.Int32() = Nothing)
        Dim complete As System.Boolean = FullDocumentReview()
        runner.Supplement = extra
        Dim chosen = runner.Model
        ' The model snapshot can outlive a settings change. Read the current Location
        ' before dispatch and respect an explicitly cleared setting.
        Dim reviewLocation As System.String = If(ThisAddIn.INI_Location, ThisAddIn.Location)
        Dim deep As System.Boolean = runner.Deep
        Dim guide As System.String = If(deep, _guidance.Text.Trim(), "")
        Dim goal As System.String = If(deep, _goal.Text.Trim(), "")
        runner.Original = samples
        runner.Samples = samples.ToArray()
        runner.CommentVersion = _commentVersion
        Dim notes As Newtonsoft.Json.Linq.JArray = Nothing
        If deep AndAlso _reviewExistingText Then AddCommentContext(samples, notes)
        runner.Excerpts = extracts IsNot Nothing
        Dim windowTokens As System.Int32 = runner.WindowTokens
        Dim previous As System.String() = Nothing
        If Not deep AndAlso complete AndAlso count > 0 AndAlso _wholeRevision >= 0 AndAlso ContentChecks() <> "" Then
            previous = samples.Take(count).Select(Function(sample) _blocks(sample.First).BeforeEdit).ToArray()
            If Not previous.Any(Function(text) text IsNot Nothing) Then previous = Nothing
        End If
        Dim mode As System.String = runner.ReviewMode
        If complete AndAlso count > 0 AndAlso runner.Comparison Is Nothing AndAlso mode <> "overview" Then
            Dim block = _blocks(samples(0).First)
            runner.Repairing = If(deep, mode = "repair", block.ProofRepair)
            runner.LimitedOutput = Not runner.Repairing AndAlso If(deep, block.ContentBatchLimit, block.ProofBatchLimit) < System.Int32.MaxValue
        End If
        runner.FocusCount = count
        runner.Stopper = New System.Threading.CancellationTokenSource()
        Dim token As System.Threading.CancellationToken = runner.Stopper.Token
        Dim idleAtDispatch As System.Int64 = -1L
        Dim latestInput As System.UInt32
        If _configuring OrElse _closing OrElse Not _accepted OrElse
            (Not _detachedDispatch AndAlso ((Not _behindChat AndAlso Not ReviewHostVisible()) OrElse InputChanged(stamp))) OrElse
            WordTypingPauseActive(idleAtDispatch, latestInput) Then
            runner.ClearRequest()
            Return
        End If
        _contentNext = Not runner.Deep
        If runner.Deep Then
            _criteriaPending = False
            If runner.Comparison Is Nothing AndAlso _comparisons IsNot Nothing Then _comparisons.YieldToContent = False
        End If
        runner.LastStart = now
        If complete AndAlso runner.SentRevision <> _changeRevision Then runner.Failures = 0
        runner.SentRevision = _changeRevision
        If Not _rest.Checked Then runner.SentVisit = _localVisit
        runner.Notice = ""
        ' ReviewStatus publishes both lanes together after dispatch.
        runner.SentChars = If(extracts Is Nothing, samples.Sum(Function(sample) sample.Text.Length), extracts.Sum(Function(value) value.Length))
        ReviewTrace("Start deep=" & deep.ToString() & " focus=" & count.ToString() &
            " recheck=" & runner.Repairing.ToString() & " split=" & runner.LimitedOutput.ToString() &
            " checks=" & checks & " mode=" & mode & " comparison=" & (runner.Comparison IsNot Nothing).ToString() & " supplied=" & samples.Length.ToString() &
            " full=" & complete.ToString() & " characters=" & runner.SentChars.ToString() & " sourceLimit=" & runner.Budget.ToString() &
            " windowTokens=" & runner.WindowTokens.ToString() &
            " revision=" & _changeRevision.ToString() & " cursorFirst=" & (samples(0).First = _cursor).ToString() &
            " idleSeconds=" & _idleSeconds.ToString() & " intervalSeconds=" & If(deep, _contentSeconds, _proofSeconds).ToString() &
            WordPauseTrace(idleAtDispatch))
        Dim part As System.Tuple(Of System.Int32, System.Int32) = Nothing
        If complete AndAlso Not deep AndAlso count = 1 AndAlso _blocks(samples(0).First).ProofParts.Count > 0 Then
            part = _blocks(samples(0).First).ProofParts.Peek()
        End If
        Dim documentCount As System.Int32 = If(complete AndAlso deep,
            _blocks.Values.Where(Function(p) p.LayoutVersion = _layoutVersion).Count(), 0)
        Dim background As ReviewBackground = If(deep, _contentBackground, Nothing)
        runner.Pending = System.Threading.Tasks.Task.Run(Of AutoResult)(
            Function() WordAutoReview.RunAsync(chosen, samples, count, deep, checks, guide, goal, reviewLocation, extra, token, documentCount, part, mode, notes, windowTokens, previous, extracts, starts, background), token)
    End Sub

    ' The timer only observes completed workers. It never waits for the model.
    ' Validate a single cited passage per idle slice before publishing the cards.
    Private Function Collect(runner As Lane, now As System.DateTime) As System.Boolean
        Dim work = runner.Pending
        If work Is Nothing OrElse Not work.IsCompleted Then Return False
        If runner.Deep AndAlso runner.CommentVersion <> _commentVersion Then
            ReviewTrace("Discard content after draft or document change")
            runner.ClearRequest()
            Return True
        End If
        If runner.Comparison IsNot Nothing AndAlso (runner.Comparison IsNot CurrentComparisons() OrElse
            Not runner.Samples.All(Function(sample) Live(sample) AndAlso InReviewScope(sample))) Then
            ReviewTrace("Discard comparison after document or scope change")
            runner.ClearRequest()
            _comparisons = Nothing
            Return True
        End If
        If work.IsCanceled OrElse work.IsFaulted Then
            ReviewTrace("Interrupted cancelled=" & work.IsCanceled.ToString())
            runner.ClearRequest()
            runner.NextRun = now.AddMinutes(1)
            runner.Notice = "Review interrupted. Waiting for changes."
            If FullDocumentReview() Then
                runner.Failures += 1
                runner.Notice = runner.Caption & " interrupted. Check the connection or model."
            End If
            Return True
        End If
        Dim reply As AutoResult = work.GetAwaiter().GetResult()
        If reply.TooLarge Then
            ' No passage is retired on a transport-budget rejection. Retry a
            ' smaller complete segment. Never spin on a single impossible unit.
            Dim failedCapacity As System.Int32 = runner.Budget
            Dim reduced = System.Math.Min(runner.Budget \ 2, runner.SentChars \ 2)
            If runner.Samples.Length > 1 AndAlso Not runner.Excerpts AndAlso runner.FocusCount > 0 Then
                ' First try the largest complete focus passage on its own.
                ' Halving across unequal lengths can otherwise skip it unseen.
                Dim largest = runner.Samples.Take(runner.FocusCount).Max(Function(p) p.Text.Length)
                If largest < runner.SentChars Then reduced = System.Math.Max(reduced, largest)
            End If
            If runner.Comparison IsNot Nothing Then _comparisons = Nothing
            If runner.Supplement IsNot Nothing AndAlso _publishSupplement IsNot Nothing Then
                If runner.SentRevision = _changeRevision Then _publishSupplement.Invoke(runner.Supplement, reply)
                ' The original message may be the entire cause. First retry the
                ' same draft without the optional supplement, at full capacity.
                ReviewTrace("Supplement exceeds context; rescheduling draft alone")
                runner.ClearRequest()
                Return True
            End If
            runner.Notice = reply.Notice
            If runner.Deep AndAlso ContinuousReview() AndAlso runner.Comparison Is Nothing AndAlso
                runner.ReviewMode <> "overview" AndAlso runner.FocusCount = 1 AndAlso runner.Samples.Length = 1 AndAlso
                _blocks.Count > 1 AndAlso Live(runner.Samples(0)) AndAlso reply.CanFitShorter Then
                ' A single snapshot may cost many more bytes than its character
                ' count suggests. Continue with the other passages without
                ' letting this one shrink their budget or the whole overview.
                Dim blocked As Passage = _blocks(runner.Samples(0).First)
                blocked.ContentProblem = AutoReviewIssue.SourceLimit
                blocked.ContentSkipped = True
                blocked.ContentRepair = False
                blocked.ContentDone = False
                runner.InvalidSample = Nothing
                runner.Notice = ""
                ReviewTrace("Content passage exceeds model window, continuing")
            ElseIf reduced < 1 OrElse (runner.FocusCount <= 1 AndAlso runner.Samples.Length <= 1 AndAlso
                (runner.Deep OrElse reduced < 32)) Then
                runner.Unavailable = True
                runner.Notice = runner.Caption & " incomplete · request does not fit the model window."
            Else
                runner.Budget = reduced
                runner.InvalidSample = Nothing
                If runner.Deep Then _interactiveComparison = True
            End If
            ReviewTrace("Context pressure limit=" & failedCapacity.ToString() & " next=" & reduced.ToString() & " blocked=" & runner.Unavailable.ToString())
            runner.ClearRequest()
            Return True
        End If
        If runner.Supplement IsNot Nothing AndAlso _publishSupplement IsNot Nothing Then
            Dim extra = runner.Supplement
            runner.Supplement = Nothing
            If runner.SentRevision = _changeRevision Then _publishSupplement.Invoke(extra, reply)
        End If
        If runner.Validation Is Nothing AndAlso runner.Deep AndAlso reply.BackgroundDetail IsNot Nothing Then
            _backgroundDetail = reply.BackgroundDetail
            ReviewTrace("Background " & _backgroundDetail)
        End If
        If runner.Validation Is Nothing Then
            If reply.OmittedComments > 0 Then
                _commentContextLimited = True
                ReviewTrace("Comment context omitted threads=" & reply.OmittedComments.ToString())
            ElseIf runner.ReviewMode = "document" AndAlso Not reply.InvalidResponse AndAlso reply.RetrySeconds = 0 AndAlso Not reply.Disable Then
                _commentContextLimited = False
            End If
            runner.Publishing = reply
            Dim moved As New System.Collections.Generic.Dictionary(Of AutoSource, AutoSource)()
            For i As System.Int32 = 0 To runner.Samples.Length - 1
                If runner.Original(i) IsNot runner.Samples(i) Then moved(runner.Original(i)) = runner.Samples(i)
            Next
            If moved.Count > 0 Then
                For Each h As AutoSuggestion In reply.Items
                    RebaseHint(h, moved)
                Next
            End If
            ReviewTrace("Response deep=" & runner.Deep.ToString() &
                " comparison=" & (runner.Comparison IsNot Nothing).ToString() &
                " contradictions=" & reply.Items.Where(Function(h) h.Kind = "contradiction").Count().ToString() &
                " capped=" & (reply.ContentAtLimit OrElse reply.ProofAtLimit).ToString() &
                " focus=" & runner.FocusCount.ToString() & " valid=" & reply.Items.Count.ToString() &
                " elapsedMs=" & CLng(System.Math.Max(0.0R, (now - runner.LastStart).TotalMilliseconds)).ToString() &
                " compact=" & reply.CompactPrompt.ToString() &
                " limit=" & reply.FindingLimit.ToString() & " rejectedFocus=" & reply.RejectedFocus.Count.ToString() &
                " unassigned=" & reply.UnassignedRejection.ToString() &
                " rejected=" & reply.Rejected.ToString() & " invalid=" & reply.InvalidResponse.ToString())
        End If
        If Not runner.Samples.Take(runner.FocusCount).Any(Function(sample) Live(sample)) Then
            runner.ClearRequest()
            Return True
        End If
        If reply.InvalidResponse Then
            If runner.Repairing Then
                MarkRecheckOpen(runner, reply)
                runner.Notice = ""
                runner.InvalidSample = Nothing
                runner.ClearRequest()
                Return True
            End If
            If runner.ReviewMode = "overview" AndAlso runner.InvalidSample IsNot Nothing Then
                RecordWholeReview(runner, now, reply)
                runner.InvalidSample = Nothing
                runner.Notice = ""
                runner.ClearRequest()
                Return True
            End If
            If runner.Comparison IsNot Nothing Then
                runner.Comparison.Finish(runner.Window, True, False)
                runner.Notice = reply.Notice
                If runner.NextRun < now.AddSeconds(4) Then runner.NextRun = now.AddSeconds(4)
                ReviewTrace("Invalid comparison attempt=" & runner.Window.Attempts.ToString())
                runner.ClearRequest()
                Return True
            End If
            ' A malformed batch is not evidence that its first passage caused
            ' the failure. Retry with a smaller focus set. Limit consecutive
            ' failures per revision instead of probing one passage at a time.
            If FullDocumentReview() AndAlso runner.ReviewMode <> "overview" AndAlso
                (runner.FocusCount > 1 OrElse runner.Failures > 0) Then
                runner.Failures += 1
                Dim limit = System.Math.Max(1, runner.FocusCount \ 2)
                For Each sample In runner.Samples.Take(runner.FocusCount)
                    If Not Live(sample) Then Continue For
                    If runner.Deep Then
                        _blocks(sample.First).ContentBatchLimit = limit
                    Else
                        _blocks(sample.First).ProofBatchLimit = limit
                    End If
                Next
                runner.Notice = runner.Caption & " incomplete · " & reply.Notice
                If runner.Failures >= 2 Then runner.Notice &= " Use Review all to retry."
                runner.NextRun = now.AddSeconds(4)
                ReviewTrace("Invalid batch attempts=" & runner.Failures.ToString() & " nextFocusLimit=" & limit.ToString())
                runner.ClearRequest()
                Return True
            End If
            Dim failed = runner.Samples(0)
            runner.Notice = reply.Notice
            If runner.InvalidSample IsNot failed Then
                runner.InvalidSample = failed
                If Not FullDocumentReview() Then runner.Notice &= " Next check after edits."
                If runner.NextRun < now.AddSeconds(4) Then runner.NextRun = now.AddSeconds(4)
                runner.ClearRequest()
                Return True
            End If
            ' Quarantine only the failed revision. New text receives a new snapshot.
            runner.Notice &= " Skipped after retry."
            If Live(failed) Then
                If runner.Deep Then
                    _blocks(failed.First).ContentSkipped = True
                    _blocks(failed.First).ContentProblem = reply.IssueFor(0)
                Else
                    _blocks(failed.First).ProofSkipped = True
                    _blocks(failed.First).ProofProblem = reply.IssueFor(0)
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
            ReviewTrace("Disabled deep=" & runner.Deep.ToString())
            Return True
        End If
        If reply.RetrySeconds > 0 Then
            ReviewTrace("Retry seconds=" & reply.RetrySeconds.ToString())
            runner.Notice = reply.Notice
            runner.Failures += 1
            If FullDocumentReview() AndAlso runner.Failures >= 2 Then
                runner.Notice = runner.Caption & " incomplete. Check the connection or model. Edit the text or select Review all to retry."
            End If
            If runner.Repairing AndAlso runner.Failures >= 2 Then
                MarkRecheckOpen(runner, reply)
                runner.Notice = ""
            End If
            Dim retry = now.AddSeconds(System.Math.Min(1800, reply.RetrySeconds * System.Math.Pow(2, System.Math.Min(5, runner.Failures - 1))))
            If FullDocumentReview() AndAlso runner.Failures >= 2 Then
                ' HasReviewTrigger stops unchanged retries after two failures.
                ' A new revision can resume without inheriting a long backoff.
                runner.NextRun = System.DateTime.MinValue
            ElseIf runner.NextRun < retry Then
                runner.NextRun = retry
            End If
            runner.ClearRequest()
            Return True
        End If
        If runner.Comparison Is Nothing Then runner.InvalidSample = Nothing
        If runner.Validation Is Nothing Then
            Dim cited As New System.Collections.Generic.HashSet(Of AutoSource)()
            For Each h As AutoSuggestion In reply.Items
                cited.Add(h.Source)
                If h.Other IsNot Nothing Then cited.Add(h.Other)
            Next
            ' An empty recheck is conclusive only for the same live text.
            If runner.Repairing Then cited.UnionWith(runner.Samples.Take(runner.FocusCount))
            runner.Verified.Clear()
            runner.Validation = New System.Collections.Generic.Queue(Of AutoSource)(
                cited.OrderByDescending(Function(item) item.First = _cursor).ThenBy(Function(item) ViewDistance(item.First)))
        End If
        If runner.Validation.Count > 0 Then
            If _detachedDispatch OrElse now < runner.ReadAfter Then Return False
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
                    ' Let the editor process its messages before trying this exact
                    ' snapshot again. Never wait on the UI thread or rerun the model.
                    If Live(sample) AndAlso runner.DeferredReads.Add(sample) Then
                        runner.Validation.Enqueue(sample)
                        runner.ReadAfter = now.AddMilliseconds(100)
                        ReviewTrace("Citation read deferred " & ex.HResult.ToString("X8"))
                        Return True
                    End If
                    reply.Rejected += 1
                    If Not runner.Samples.Take(runner.FocusCount).Contains(sample) Then reply.UnassignedRejection = True
                    If reply.UnassignedRejection Then runner.Notice = "The editor could not read a related passage."
                    If FullDocumentReview() AndAlso Live(sample) Then
                        If runner.Comparison IsNot Nothing Then
                            runner.Comparison.Incomplete = True
                        ElseIf Not runner.Deep Then
                            _blocks(sample.First).ProofProblem = AutoReviewIssue.EditorRead
                            _blocks(sample.First).ProofRepair = False
                            _blocks(sample.First).ProofSkipped = True
                        ElseIf runner.Samples.Take(runner.FocusCount).Contains(sample) Then
                            _blocks(sample.First).ContentProblem = AutoReviewIssue.EditorRead
                            _blocks(sample.First).ContentRepair = False
                            _blocks(sample.First).ContentSkipped = True
                        End If
                    End If
                    System.Diagnostics.Trace.WriteLine("WordAuto.Citation: " & ex.HResult.ToString("X8"))
                End Try
                If runner.Comparison IsNot Nothing AndAlso runner.Comparison IsNot CurrentComparisons() Then
                    runner.ClearRequest()
                    Return True
                End If
                If runner.Verified.Contains(sample) Then
                    For Each h As AutoSuggestion In reply.Items
                        If h.Source IsNot sample AndAlso h.Other IsNot sample Then Continue For
                        If Not Live(h.Source) OrElse Not runner.Verified.Contains(h.Source) OrElse
                            (h.Other IsNot Nothing AndAlso (Not Live(h.Other) OrElse Not runner.Verified.Contains(h.Other))) Then Continue For
                        OfferHint(h)
                    Next
                    ConsolidateEdits(sample)
                End If
            End If
            If runner.Validation.Count > 0 Then Return True
        End If
        If runner.Comparison IsNot Nothing Then
            If reply.Rejected > 0 Then runner.Comparison.Incomplete = True
            runner.Comparison.Finish(runner.Window, False, reply.ContentAtLimit)
            If runner.Comparison.Windows.Count = 0 AndAlso Not runner.Comparison.Incomplete Then
                For Each p In runner.Comparison.Ordered
                    If Live(p.Sample) Then p.ContentDone = True
                Next
                _wholeRevision = runner.SentRevision
                _wholeNeeded = False
                _lastWhole = now
            End If
            ReviewTrace("Comparison completed=" & runner.Comparison.Completed.ToString() &
                " pending=" & runner.Comparison.Windows.Count.ToString() & " incomplete=" & runner.Comparison.Incomplete.ToString())
        Else
            If runner.ReviewMode = "document" OrElse (Not runner.Deep AndAlso runner.FocusCount = _blocks.Count) Then runner.Unassigned = False
            If reply.UnassignedRejection AndAlso runner.ReviewMode <> "overview" Then runner.Unassigned = True
            If runner.ReviewMode <> "overview" Then CompletePassages(runner, reply)
            If runner.ReviewMode <> "" Then RecordWholeReview(runner, now, reply)
            If ContinuousReview() AndAlso runner.Deep Then
                For Each h As AutoSuggestion In reply.Items
                    If Live(h.Source) AndAlso h.Other IsNot Nothing AndAlso Not Live(h.Other) Then _blocks(h.Source.First).ContentDone = False
                Next
            End If
        End If
        ReviewTrace("Published deep=" & runner.Deep.ToString() &
            " verifiedSources=" & runner.Verified.Count.ToString() & " hints=" & _hints.Count.ToString())
        Dim overview As System.Boolean = runner.ReviewMode = "overview"
        Dim failedRecheck As System.Boolean = runner.Repairing AndAlso
            (reply.Rejected > 0 OrElse reply.ContentAtLimit OrElse reply.ProofAtLimit)
        runner.Failures = 0
        runner.ClearRequest()
        TrimAnchors()
        If runner.Notice <> "" Then Return True
        If Not failedRecheck AndAlso Not overview Then
            Dim needsNotice As System.Boolean = reply.Rejected > 0 AndAlso reply.Notice = "" AndAlso
                (Not FullDocumentReview() OrElse reply.UnassignedRejection OrElse reply.RejectedFocus.Count = 0)
            runner.Notice = If(needsNotice, reply.Rejected.ToString() & " suggestions omitted because the evidence was unclear.", reply.Notice)
        End If
        Return True
    End Function

    Private Sub MarkRecheckOpen(runner As Lane, reply As AutoResult)
        For index As System.Int32 = 0 To runner.FocusCount - 1
            Dim sample = runner.Samples(index)
            If Not Live(sample) Then Continue For
            Dim block As Passage = _blocks(sample.First)
            Dim problem = If(reply.RetrySeconds > 0, AutoReviewIssue.Connection, reply.IssueFor(index))
            If runner.Deep Then
                block.ContentRepair = False
                block.ContentSkipped = True
                block.ContentDone = False
                block.ContentProblem = problem
            Else
                block.ProofRepair = False
                block.ProofSkipped = True
                block.ProofDone = False
                block.ProofProblem = problem
            End If
        Next
    End Sub

    Private Sub CompletePassages(runner As Lane, reply As AutoResult)
        For i As System.Int32 = 0 To runner.FocusCount - 1
            Dim sample = runner.Samples(i)
            If Not Live(sample) Then Continue For
            If runner.Deep Then
                Dim contentBlock As Passage = _blocks(sample.First)
                If contentBlock.ContentSkipped Then Continue For
                If FullDocumentReview() AndAlso reply.ContentAtLimit Then
                    ' Never let an over-reporting model turn a large document
                    ' into a sequence of one-paragraph content requests.
                    contentBlock.ContentDone = False
                    contentBlock.ContentRepair = False
                    If Not runner.Repairing AndAlso runner.FocusCount > 1 AndAlso
                        (Not runner.LimitedOutput OrElse (runner.FocusCount >= 16 AndAlso reply.Items.Count > 0)) Then
                        contentBlock.ContentBatchLimit = (runner.FocusCount + 1) \ 2
                    Else
                        contentBlock.ContentProblem = AutoReviewIssue.OutputLimit
                        contentBlock.ContentSkipped = True
                    End If
                ElseIf FullDocumentReview() AndAlso reply.RejectedFocus.Contains(i) Then
                    contentBlock.ContentDone = False
                    contentBlock.ContentRepair = Not runner.Repairing
                    contentBlock.ContentProblem = reply.IssueFor(i)
                    contentBlock.ContentSkipped = runner.Repairing
                Else
                    contentBlock.ContentRepair = False
                    contentBlock.ContentBatchLimit = System.Int32.MaxValue
                    contentBlock.BeforeEdit = Nothing
                    contentBlock.MeaningRetained = False
                    contentBlock.ContentDone = True
                End If
            ElseIf FullDocumentReview() AndAlso _blocks(sample.First).ProofSkipped Then
                Continue For
            ElseIf FullDocumentReview() AndAlso Not reply.ProofAtLimit AndAlso reply.RejectedFocus.Contains(i) Then
                Dim block As Passage = _blocks(sample.First)
                block.ProofRepair = Not runner.Repairing
                block.ProofProblem = reply.IssueFor(i)
                block.ProofSkipped = runner.Repairing
            ElseIf FullDocumentReview() AndAlso reply.ProofAtLimit Then
                ' A full response may have left the last focus passages unchecked.
                ' Split it on the next pass, without ever retrying a single
                ' saturated passage indefinitely or dropping verified findings.
                Dim block As Passage = _blocks(sample.First)
                block.ProofRepair = False
                block.ProofProblem = AutoReviewIssue.OutputLimit
                If runner.LimitedOutput AndAlso reply.Items.Count = 0 Then
                    ' Repeated "more" with zero usable evidence cannot be resolved
                    ' by sending every single sentence back to the same model.
                    block.ProofSkipped = True
                ElseIf runner.FocusCount > 1 Then
                    block.ProofBatchLimit = runner.FocusCount \ 2
                ElseIf Not block.SplitProof() Then
                    block.ProofSkipped = True
                End If
                ReviewTrace("Proof retry focus=" & runner.FocusCount.ToString() &
                    " pieces=" & block.ProofParts.Count.ToString() & " incomplete=" & block.ProofSkipped.ToString())
            Else
                Dim block As Passage = _blocks(sample.First)
                If FullDocumentReview() AndAlso block.ProofParts.Count > 0 Then block.ProofParts.Dequeue()
                block.ProofRepair = False
                block.ProofDone = block.ProofParts.Count = 0
                If block.ProofDone Then block.ProofBatchLimit = System.Int32.MaxValue
                If block.ProofDone AndAlso block.BeforeEdit IsNot Nothing Then
                    If reply.UnchangedMeaning.Contains(i) AndAlso MinorCandidate(block.BeforeEdit, sample.Text) AndAlso
                        _commentVersion = runner.CommentVersion AndAlso Not block.ContentSkipped Then
                        block.ContentDone = True
                        block.MeaningRetained = True
                        ReviewTrace("Retained content after confirmed minor edit")
                    End If
                    block.BeforeEdit = Nothing
                End If
            End If
        Next
    End Sub

    Private _hostIdleStatus As System.Func(Of System.String)
    Private _hostReadFailure As System.Action(Of System.Exception)

    Private _countdownDue As System.DateTime
    Private _countdownText As System.String
    Private _countdownKind As System.String = ""

    ' All review hosts share the same compact captions and the full description.
    ' A direct status (pause, error, settings) supersedes any previous counts.
    Private _progressCaption As System.String = ""
    Private _progressFirst As System.String = ""
    Private _progressSecond As System.String = ""
    Private _progressDetail As System.String = ""
    Private _progressAttention As System.Boolean

    Private Function HasProgressCaption() As System.Boolean
        Return _progressCaption.Length > 0 AndAlso _status.Text = _progressCaption
    End Function

    Private Sub PresentProgress(first As System.String, second As System.String, detail As System.String, attention As System.Boolean)
        Dim caption As System.String = If(first.Length = 0, detail,
            If(attention, "⚠ ", "") & first & If(second.Length = 0, "", "   ·   " & second))
        If _status.Text = caption AndAlso _progressDetail = detail AndAlso
            _progressFirst = first AndAlso _progressSecond = second AndAlso _progressAttention = attention Then Return
        _progressFirst = first
        _progressSecond = second
        _progressDetail = detail
        _progressAttention = attention
        _progressCaption = If(first.Length = 0, "", caption)
        If _status.Text <> caption Then
            _status.Text = caption
        Else
            ' Only the detail changed. Leave the link controls and keyboard focus intact.
            UpdateProgressTip()
            _reviewView?.RefreshView()
        End If
    End Sub

    Private Sub AdvanceCountdown(now As System.DateTime)
        If _countdownDue = System.DateTime.MinValue OrElse If(HasProgressCaption(), _progressDetail, _status.Text) <> _countdownText Then Return
        Dim remaining As System.Int32 = CInt(System.Math.Max(0.0R, System.Math.Ceiling((_countdownDue - now).TotalSeconds)))
        Dim current As System.String = If(remaining = 0, "Check due · waiting for active editor and pause", "Next check in " & remaining.ToString() & " s")
        If remaining > 0 OrElse FullDocumentReview() Then current &= _countdownKind
        If _limited Then current &= " · Partial coverage"
        If current = _countdownText Then Return
        _countdownText = current
        If HasProgressCaption() Then
            PresentProgress(_progressFirst, _progressSecond, current, _progressAttention)
        Else
            _status.Text = current
        End If
    End Sub

    ' A link targets a live captured passage, never a rejected model offset.
    ' The web view receives a versioned command, no editable coordinates.
    Private NotInheritable Class OpenCheck
        Friend Source As AutoSource
        Friend Deep As System.Boolean
        Friend Ordinal As System.Int32
        Friend Problem As AutoReviewIssue
    End Class

    Private _openChecks As OpenCheck() = New OpenCheck() {}
    Private _openIndex As System.Int32 = -1
    Private _openVersion As System.Int64
    Private _openWarning As System.String = ""
    Private _openProof As System.String = ""
    Private _openContent As System.String = ""
    Private _pendingProofCount As System.Int32
    Private _pendingContentCount As System.Int32

    Private Sub ResetOpenChecks()
        _pendingProofCount = 0
        _pendingContentCount = 0
        If _openChecks.Length = 0 Then Return
        _openChecks = New OpenCheck() {}
        _openVersion += 1
        _openIndex = -1
        _openWarning = ""
        _openProof = ""
        _openContent = ""
    End Sub

    Private Sub RefreshOpenChecks(eligible As System.Collections.Generic.IEnumerable(Of Passage), content As System.Boolean,
                                  proofLabel As System.String, contentLabel As System.String)
        If Not eligible.Any(Function(p) p.ProofSkipped OrElse (content AndAlso p.ContentSkipped)) Then
            ResetOpenChecks()
            Return
        End If
        Dim pendingProof As System.Int32 = 0
        Dim pendingContent As System.Int32 = 0
        Dim entries As New System.Collections.Generic.List(Of OpenCheck)()
        Dim ordinal As System.Int32 = 0
        For Each block As Passage In eligible.OrderBy(Function(p) p.Sample.First)
            ordinal += 1
            If Not block.ProofDone AndAlso Not block.ProofSkipped Then pendingProof += 1
            If content AndAlso Not block.ContentDone AndAlso Not block.ContentSkipped Then pendingContent += 1
            If content AndAlso block.ContentSkipped AndAlso Not block.ContentDone Then
                entries.Add(New OpenCheck With {.Source = block.Sample, .Deep = True, .Ordinal = ordinal, .Problem = block.ContentProblem})
            End If
            If block.ProofSkipped AndAlso Not block.ProofDone Then
                entries.Add(New OpenCheck With {.Source = block.Sample, .Ordinal = ordinal, .Problem = block.ProofProblem})
            End If
        Next
        _openContent = If(entries.Any(Function(item) item.Deep), contentLabel, "")
        _openProof = If(entries.Any(Function(item) Not item.Deep), proofLabel, "")
        If pendingProof = _pendingProofCount AndAlso pendingContent = _pendingContentCount AndAlso
            entries.Count = _openChecks.Length AndAlso System.Linq.Enumerable.Range(0, entries.Count).All(
            Function(i) entries(i).Source Is _openChecks(i).Source AndAlso entries(i).Deep = _openChecks(i).Deep AndAlso
                entries(i).Ordinal = _openChecks(i).Ordinal AndAlso entries(i).Problem = _openChecks(i).Problem) Then Return
        Dim previous As OpenCheck = If(_openIndex < 0, Nothing, _openChecks(_openIndex))
        _openIndex = If(previous Is Nothing, -1, entries.FindIndex(Function(e) e.Source Is previous.Source AndAlso e.Deep = previous.Deep))
        _pendingProofCount = pendingProof
        _pendingContentCount = pendingContent
        _openChecks = entries.ToArray()
        _openVersion += 1
        _openWarning = ""
        For Each item As OpenCheck In entries.Take(12)
            ReviewTrace("Open passage=" & item.Ordinal.ToString() & " deep=" & item.Deep.ToString() & " reason=" & item.Problem.ToString())
        Next
    End Sub

    Private Shared Function CheckFailed(problem As AutoReviewIssue) As System.Boolean
        Select Case problem
            Case AutoReviewIssue.OutputLimit, AutoReviewIssue.SourceLimit, AutoReviewIssue.EditorRead,
                 AutoReviewIssue.Connection, AutoReviewIssue.ResponseFormat
                Return True
            Case Else
                Return False
        End Select
    End Function

    Private Function CheckFailedIn(deep As System.Boolean) As System.Boolean
        Return _openChecks.Any(Function(entry) entry.Deep = deep AndAlso CheckFailed(entry.Problem))
    End Function

    Private Shared Function CheckExplanation(issue As AutoReviewIssue) As System.String
        Select Case issue
            Case AutoReviewIssue.Quotation
                Return "The suggested change refers to different wording. Review the original passage in context."
            Case AutoReviewIssue.RepeatedQuote
                Return "The same words appear more than once. It is unclear which occurrence the suggestion concerns."
            Case AutoReviewIssue.RelatedPassage
                Return "A comparison needs a second matching passage. There is too little evidence to draw a conclusion."
            Case AutoReviewIssue.MissingReason
                Return "The suggestion gave no clear reason for changing this passage."
            Case AutoReviewIssue.UnsupportedCheck
                Return "The suggestion falls outside the checks you selected."
            Case AutoReviewIssue.ConflictingEdits
                Return "There are several possible corrections. Check which spelling fits the context."
            Case AutoReviewIssue.NumericChange
                Return "The proposed wording would change a number. Check the figures in context."
            Case AutoReviewIssue.PartialWord
                Return "The change would affect only part of a word. Review the whole word in context."
            Case AutoReviewIssue.MultiLineEdit
                Return "The change would introduce a line break or a special character. Review the wording in context."
            Case AutoReviewIssue.LongEdit
                Return "The proposed rewrite is too long for a local change. Review the passage as a whole."
            Case AutoReviewIssue.MissingEdit
                Return "There is no distinct replacement to suggest for this wording."
            Case AutoReviewIssue.OutputLimit
                Return "The response reached its limit before the check finished."
            Case AutoReviewIssue.SourceLimit
                Return "This passage exceeds the current model’s input limit."
            Case AutoReviewIssue.EditorRead
                Return "The editor could not read this passage after two attempts."
            Case AutoReviewIssue.Connection
                Return "The model did not respond successfully after two attempts."
            Case AutoReviewIssue.ResponseFormat
                Return "The model returned an incomplete or unreadable answer."
            Case Else
                Return "There is no clear recommendation for this passage. You can review it in context."
        End Select
    End Function

    Private Function OpenCheckText() As System.String
        If _openIndex < 0 Then Return ""
        Dim item = _openChecks(_openIndex)
        Dim snippet = System.Text.RegularExpressions.Regex.Replace(item.Source.Text, "\s+", " ").Trim()
        If snippet.Length > 52 Then
            Dim limit As System.Int32 = If(System.Char.IsHighSurrogate(snippet(51)), 51, 52)
            snippet = snippet.Substring(0, limit).TrimEnd() & "…"
        End If
        Dim heading As System.String = If(item.Deep, "Content", "Spelling") & " · Passage " & item.Ordinal.ToString()
        Dim pending = If(item.Deep, _pendingContentCount, _pendingProofCount)
        Dim sameKind = _openChecks.Where(Function(entry) entry.Deep = item.Deep).ToArray()
        If sameKind.Length > 1 OrElse pending > 0 Then
            heading &= " · " & (System.Array.IndexOf(sameKind, item) + 1).ToString() & " of " & sameKind.Length.ToString() & " to review"
        End If
        If pending > 0 Then heading &= " · " & pending.ToString() & " pending"
        Dim detail As System.String = If(_openWarning <> "", _openWarning, CheckExplanation(item.Problem))
        Return heading & System.Environment.NewLine & snippet & System.Environment.NewLine & detail
    End Function

    Private Function CurrentOpenCheck(item As OpenCheck) As System.Boolean
        If Not Live(item.Source) OrElse Not InReviewScope(item.Source) Then Return False
        Dim block As Passage = _blocks(item.Source.First)
        Return block.LayoutVersion = _layoutVersion AndAlso If(item.Deep,
            ContentChecks() <> "" AndAlso block.ContentSkipped AndAlso Not block.ContentDone, block.ProofSkipped AndAlso Not block.ProofDone)
    End Function

    Private Function CanRetryChecks(allOpen As System.Boolean) As System.Boolean
        If _openIndex < 0 OrElse _pauseUntil > System.DateTime.UtcNow OrElse _restAt < _length OrElse
            Not FullDocumentReview() OrElse FindingsCleared() OrElse _closing OrElse _configuring OrElse Not _accepted Then Return False
        For Each runner As Lane In {_proof, _deep}
            Dim included = If(allOpen, _openChecks.Any(Function(entry) entry.Deep = runner.Deep), _openChecks(_openIndex).Deep = runner.Deep)
            If Not included Then Continue For
            If runner.Pending IsNot Nothing OrElse runner.Unavailable Then Return False
        Next
        Return True
    End Function

    Private Sub RetryChecks(allOpen As System.Boolean)
        If Not CanRetryChecks(allOpen) Then Return
        _showActive = False
        _nextWordWork = System.DateTime.MinValue
        Dim targets = If(allOpen, _openChecks, New OpenCheck() {_openChecks(_openIndex)})
        Dim queued As System.Int32 = 0
        For Each entry As OpenCheck In targets
            If Not CurrentOpenCheck(entry) Then Continue For
            Dim block = _blocks(entry.Source.First)
            Dim runner = If(entry.Deep, _deep, _proof)
            If entry.Deep Then
                block.ContentSkipped = False
                block.ContentRepair = True
                block.ContentBatchLimit = System.Int32.MaxValue
            Else
                block.ProofSkipped = False
                block.ProofRepair = True
                block.ProofBatchLimit = System.Int32.MaxValue
                block.ProofParts.Clear()
            End If
            runner.Notice = ""
            runner.Failures = 0
            runner.InvalidSample = Nothing
            runner.NextRun = System.DateTime.MinValue
            queued += 1
        Next
        _openIndex = -1
        _openWarning = ""
        _openVersion += 1
        _probeAfter = System.DateTime.MinValue
        _retryAt = System.DateTime.MinValue
        _notice = ""
        ReviewTrace("User retry open checks=" & queued.ToString())
    End Sub

    Private Sub PassageCommand(key As System.String, version As System.Int64)
        If _openChecks.Length = 0 OrElse version <> _openVersion OrElse _inTick OrElse _acting OrElse
            _closing OrElse _configuring OrElse Not _accepted OrElse FindingsCleared() OrElse Not FullDocumentReview() OrElse
            Not ReviewHostVisible() OrElse Not IsTarget() Then Return
        If key = "retryPassage" OrElse key = "retryOpen" Then
            RetryChecks(key = "retryOpen")
            ReviewStatus(System.DateTime.UtcNow)
            Return
        End If
        Dim index As System.Int32
        Select Case key
            Case "closePassage"
                _openIndex = -1
                _openVersion += 1
                Return
            Case "showContent", "showSpelling"
                index = System.Array.FindIndex(_openChecks, Function(candidate) candidate.Deep = (key = "showContent"))
            Case "nextPassage", "previousPassage"
                If _openIndex < 0 Then Return
                index = (_openIndex + _openChecks.Length + If(key = "nextPassage", 1, -1)) Mod _openChecks.Length
            Case "showPassage"
                index = _openIndex
            Case Else
                Return
        End Select
        If index < 0 Then Return
        _openIndex = index
        _openVersion += 1
        _openWarning = ""
        Dim entry As OpenCheck = _openChecks(index)
        _acting = True
        Try
            If CurrentOpenCheck(entry) Then
                Dim area = SourceBounds(entry.Source)
                If area IsNot Nothing AndAlso area.Document Is Document AndAlso
                    area.StoryType = Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory AndAlso
                    System.String.Equals(ReviewText(area), entry.Source.Text, System.StringComparison.Ordinal) AndAlso
                    CurrentOpenCheck(entry) AndAlso ReviewHostVisible() AndAlso IsTarget() Then
                    If RevealReviewPassage(area) Then Return
                End If
            End If
            _openWarning = "The passage has moved or changed. Inky will refresh the text."
            _probeAfter = System.DateTime.MinValue
            If Live(entry.Source) Then _nearby = entry.Source.First
        Catch ex As System.Exception
            _openWarning = "The editor could not show this passage. Try Show again or choose another passage."
            ReviewTrace("Show passage unavailable " & ex.GetType().Name)
        Finally
            _acting = False
        End Try
    End Sub

    Private Sub ReviewStatus(now As System.DateTime)
        _countdownDue = System.DateTime.MinValue
        If FindingsCleared() Then
            _status.Text = If(_notice <> "", _notice, "Hints cleared · waiting for changes")
            Return
        End If
        Dim state As System.String = ""
        Dim eligible = _blocks.Values.Where(Function(p) InReviewScope(p.Sample) AndAlso p.LayoutVersion = _layoutVersion)
        Dim full As System.Boolean = FullDocumentReview()
        Dim reading As System.Boolean = full AndAlso _restAt < _length
        Dim includeContent As System.Boolean = ContentChecks() <> ""
        If Not full OrElse reading OrElse Not eligible.Any() Then ResetOpenChecks()
        Dim proofWaiting As System.Boolean = HasReviewTrigger(_proof) AndAlso (full OrElse eligible.Any(Function(p) p.NeedsReview(False)))
        Dim awaitingComments = _reviewExistingText AndAlso includeContent AndAlso _commentsPending AndAlso Not _commentsIncomplete
        Dim contentWaiting As System.Boolean = includeContent AndAlso HasReviewTrigger(_deep) AndAlso (full OrElse eligible.Any(Function(p) p.NeedsReview(True)))
        ' A worker waiting on the network does not need to poll the Word
        ' object model. Wake as soon as either result or a dispatch is due.
        If _reviewExistingText Then
            _nextWordWork = If(reading OrElse _commentsPending, System.DateTime.MinValue, System.DateTime.MaxValue)
            If proofWaiting AndAlso _proof.Pending Is Nothing Then
                Dim proofDue As System.DateTime = ReviewDue(_proof)
                If proofDue < _nextWordWork Then _nextWordWork = proofDue
            End If
            If contentWaiting AndAlso _deep.Pending Is Nothing Then
                Dim contentDue As System.DateTime = ReviewDue(_deep)
                If contentDue < _nextWordWork Then _nextWordWork = contentDue
            End If
        End If
        Dim firstLabel As System.String = ""
        Dim secondLabel As System.String = ""
        Dim attention As System.Boolean = _limited
        Dim reviewing As System.Boolean = full AndAlso (reading OrElse proofWaiting OrElse contentWaiting)
        If (_proof.Pending IsNot Nothing AndAlso Not _proof.Pending.IsCompleted) OrElse
            (_deep.Pending IsNot Nothing AndAlso Not _deep.Pending.IsCompleted) Then
            state = If(_deep.ReviewMode = "overview", "Comparing sections…",
                If(_proof.Pending IsNot Nothing AndAlso _deep.Pending IsNot Nothing, "Checking spelling and content…",
                If(_proof.Pending IsNot Nothing, "Checking spelling…", "Checking content…")))
        ElseIf _proof.Pending IsNot Nothing OrElse _deep.Pending IsNot Nothing Then
            state = "Verifying hints…"
            If full Then state &= " · " & If(_proof.Pending IsNot Nothing, _proof.Caption, _deep.Caption)
        ElseIf _notice <> "" AndAlso Not reviewing AndAlso
            Not (_noticeIsConfirmation AndAlso includeContent AndAlso (_commentsIncomplete OrElse _commentContextLimited)) AndAlso
            Not (full AndAlso (_proof.Notice <> "" OrElse
            (includeContent AndAlso _deep.Notice <> "") OrElse eligible.Any(Function(p) p.ProofSkipped OrElse p.ContentSkipped))) Then
            state = _notice
            attention = attention OrElse Not _noticeIsConfirmation
        ElseIf Not reviewing AndAlso _proof.Notice <> "" AndAlso Not HasReviewTrigger(_proof) Then
            state = _proof.Notice
            attention = True
            If full AndAlso includeContent AndAlso _deep.Notice <> "" Then state &= System.Environment.NewLine & _deep.Notice
        ElseIf Not reviewing AndAlso _deep.Notice <> "" AndAlso Not HasReviewTrigger(_deep) Then
            state = _deep.Notice
            attention = True
        ElseIf awaitingComments Then
            state = "Reading comments for the content review…"
        ElseIf proofWaiting OrElse contentWaiting Then
            Dim due As System.DateTime = System.DateTime.MaxValue
            For Each runner As Lane In {_proof, _deep}
                If (runner.Deep AndAlso Not contentWaiting) OrElse (Not runner.Deep AndAlso Not proofWaiting) Then Continue For
                Dim target As System.DateTime = ReviewDue(runner)
                If due > target Then
                    due = target
                    _countdownKind = " · " & runner.Caption
                End If
            Next
            If due > now Then
                _countdownDue = due
                state = "Next check in " & System.Math.Ceiling((due - now).TotalSeconds).ToString() & " s" & _countdownKind
            Else
                state = If(reading, If(_reviewExistingText, "Reading document…", "Reading mail…"), "Queued…")
            End If
        ElseIf reading Then
            state = If(_reviewExistingText, "Reading document…", "Reading mail…")
        ElseIf includeContent AndAlso (_commentsIncomplete OrElse _commentContextLimited) Then
            state = If(_commentsPending, "Text reviewed separately. Comments pending.", "Content review · some comments unavailable")
            attention = True
        ElseIf full AndAlso eligible.Any(Function(p) p.ProofSkipped) Then
            state = ""
        ElseIf full AndAlso includeContent AndAlso eligible.Any(Function(p) p.ContentSkipped) Then
            state = ""
        ElseIf eligible.Any(Function(p) p.ProofSkipped OrElse p.ContentSkipped) Then
            state = "Some passages skipped"
        ElseIf _hostIdleStatus IsNot Nothing Then
            state = _hostIdleStatus.Invoke()
            attention = full AndAlso state <> "Waiting for changes" AndAlso state <> ""
        ElseIf _rest.Checked Then
            state = "Waiting for changes"
        ElseIf _blocks.Count > 0 Then
            state = "Checked"
        End If
        If full AndAlso eligible.Any() Then
            Dim progress As System.String
            If reading Then
                firstLabel = "Reading text…"
                progress = System.Environment.NewLine & "Reading text · " & eligible.Count().ToString() & " passages captured"
            Else
                Dim total = eligible.Count()
                Dim proofDone = eligible.Count(Function(p) p.ProofDone)
                Dim deepDone = eligible.Count(Function(p) p.ContentDone)
                Dim retained = eligible.Count(Function(p) p.MeaningRetained AndAlso p.ContentDone)
                Dim showContent As System.Boolean = includeContent AndAlso Not WantsComparison()
                Dim proofLabel = "Spelling " & proofDone.ToString() & "/" & total.ToString()
                Dim contentLabel = "Content " & deepDone.ToString() & "/" & total.ToString()
                RefreshOpenChecks(eligible, showContent, proofLabel, contentLabel)
                firstLabel = proofLabel
                If showContent Then secondLabel = contentLabel
                attention = attention OrElse _proof.Unassigned OrElse (includeContent AndAlso
                    (_deep.Unassigned OrElse (_overviewWarning AndAlso _overviewDetail <> "" AndAlso Not _wholeNeeded) OrElse _commentsIncomplete OrElse _commentContextLimited))
                progress = System.Environment.NewLine & "Completed passages · " & proofLabel
                If showContent Then
                    progress &= " · " & contentLabel
                    If retained > 0 Then progress &= " (" & retained.ToString() & " retained)"
                    If _reviewExistingText AndAlso _commentsPending AndAlso _commentsIncomplete Then
                        progress &= System.Environment.NewLine & "Comment context is incomplete. Inky will check any newly available comments automatically."
                    End If
                    If _deep.Pending IsNot Nothing AndAlso _deep.Repairing Then
                        progress &= System.Environment.NewLine & "Rechecking unverified content · " & _deep.FocusCount.ToString()
                    ElseIf _deep.Pending IsNot Nothing AndAlso _deep.LimitedOutput Then
                        progress &= System.Environment.NewLine & "Content · smaller batch after response limit or error · " & _deep.FocusCount.ToString()
                    ElseIf _deep.Pending IsNot Nothing AndAlso _deep.ReviewMode <> "overview" AndAlso _deep.FocusCount > 0 Then
                        progress &= System.Environment.NewLine & "Content · " & _deep.FocusCount.ToString() &
                            If(_deep.Pending.IsCompleted, " being verified", " in review")
                    ElseIf _deep.ReviewMode = "overview" Then
                        progress &= System.Environment.NewLine & If(_deep.Excerpts, "Comparing key passages", "Checking the full text")
                    ElseIf OverviewPending() AndAlso deepDone = total Then
                        progress &= System.Environment.NewLine & "Comparison across passages pending"
                    ElseIf _overviewDetail <> "" AndAlso Not _wholeNeeded Then
                        progress &= System.Environment.NewLine & _overviewDetail
                    ElseIf _wholeRevision >= 0 AndAlso deepDone = total AndAlso Not _commentsIncomplete AndAlso Not _commentContextLimited Then
                        progress &= System.Environment.NewLine & If(_lastExtracts, "Compared selected excerpts", "Comparison across passages complete")
                    End If
                End If
                If _proof.Unassigned OrElse (includeContent AndAlso _deep.Unassigned) Then
                    progress &= System.Environment.NewLine & "Inky left out passage suggestions it could not verify."
                End If
                If _manualScan AndAlso _proof.Pending Is Nothing AndAlso _deep.Pending Is Nothing AndAlso
                    Not proofWaiting AndAlso Not contentWaiting AndAlso Not awaitingComments Then _manualScan = False
            End If
            Dim plan As ComparisonPlan = CurrentComparisons()
            If plan IsNot Nothing Then
                Dim compared As System.String = plan.Completed.ToString() & "/" & (plan.Completed + plan.Windows.Count).ToString()
                progress &= System.Environment.NewLine & "Contradiction checks " & compared
                If Not reading Then secondLabel = "Comparisons " & compared
                If plan.Incomplete Then attention = True
                If plan.Selective Then progress &= " · Selected comparisons"
                If plan.Incomplete Then progress &= " · Incomplete"
            End If
            ' Avoid a second, generic heading for information shown by the
            ' counters. Retain actionable host, connection and pause messages.
            If state = "Waiting for changes" OrElse (reading AndAlso (state = "Reading document…" OrElse state = "Reading mail…")) OrElse
                (Not reading AndAlso includeContent AndAlso (state = "Checking content…" OrElse state = "Verifying hints… · Content")) Then state = ""
            state = If(state.Length = 0, progress.TrimStart(), state & progress)
            If _countdownDue <> System.DateTime.MinValue Then _countdownKind &= progress
        End If
        If _manualScan AndAlso Not reading AndAlso Not eligible.Any() AndAlso _baselineReady Then _manualScan = False
        If _limited Then state &= " · Partial coverage"
        If includeContent AndAlso firstLabel.Length > 0 AndAlso _backgroundDetail <> "" Then
            state &= System.Environment.NewLine & _backgroundDetail
        End If
        _countdownText = state
        PresentProgress(firstLabel, secondLabel, state, attention)
    End Sub

    ' In an idle editor consume a few cheap reads together. A single expensive
    ' COM read ends the slice. Never wait for a user or a worker on this thread.
    Private Function CollectSlice(now As System.DateTime, watch As System.Diagnostics.Stopwatch, stamp As System.UInt32) As System.Boolean
        Dim progressed As System.Boolean = False
        For i As System.Int32 = 1 To 8
            Dim didWork As System.Boolean = False
            For Each runner As Lane In {_proof, _deep}
                If _closing OrElse _configuring OrElse Not _accepted OrElse InputChanged(stamp) Then Return progressed
                If Collect(runner, now) Then
                    didWork = True
                    progressed = True
                End If
                If progressed AndAlso watch.ElapsedMilliseconds >= 10 Then Return True
            Next
            If Not didWork Then Exit For
        Next
        Return progressed
    End Function

    Private Sub ReadSweep(limit As System.Int32, stamp As System.UInt32, watch As System.Diagnostics.Stopwatch)
        If _reviewExistingText AndAlso _rest.Checked Then
            ' A repeat scan is due. The independent Word pump takes one new
            ' snapshot on the next UI turn, regardless of document focus.
            _sweepAfter = System.DateTime.MinValue
            Return
        End If
        Dim maximum As System.Int32 = If(FullDocumentReview(), 48, 1)
        For i As System.Int32 = 1 To maximum
            If _restAt >= limit OrElse _closing OrElse _configuring OrElse Not _accepted OrElse InputChanged(stamp) Then Exit For
            If i > 1 AndAlso (watch.ElapsedMilliseconds >= 12 OrElse YieldLiveReview() OrElse Not IsTarget()) Then Exit For
            Dim versionBeforeRead As System.Int64 = _layoutVersion
            Dim position As System.Int32 = _restAt
            Dim nextPosition As System.Int32 = CapturePassage(position, False)
            If _reviewInterrupted OrElse versionBeforeRead <> _layoutVersion OrElse _restAt <> position OrElse nextPosition <= position Then Exit For
            _restAt = nextPosition
        Next
    End Sub

    ' Dispatch on a completed, detached snapshot does not consume input
    ' or depend on the caret. Citation validation still needs the live host.
    Private _detachedDispatch As System.Boolean

    Private Sub Tick(sender As System.Object, e As System.EventArgs)
        If _inTick OrElse _acting OrElse _configuring OrElse _closing OrElse Not _accepted OrElse CardInteraction() Then Return
        Dim now As System.DateTime = System.DateTime.UtcNow
        If now < _pauseUntil Then Return
        If (Not _behindChat AndAlso Not Me.Visible) OrElse _pane Is Nothing Then Return
        If Not _reviewExistingText AndAlso Not _showActive Then AdvanceCountdown(now)
        If now < _retryAt Then Return
        ' This must precede PollWordSnapshot as well as the live Probe.
        ' Existing background tasks keep running. Scrolling has its own clock.
        If WordTypingPauseActive() Then Return
        Dim deferLive As System.Boolean = YieldLiveReview()
        If _reviewExistingText AndAlso _rest.Checked Then
            Dim handled As System.Boolean = False
            PollWordSnapshot(now, deferLive, handled)
            If handled OrElse _closing OrElse Not _accepted OrElse _configuring Then Return
        End If
        If deferLive OrElse (_reviewExistingText AndAlso YieldLiveReview()) Then Return
        Dim stamp As System.UInt32
        Dim idle As System.Int64 = IdleMilliseconds(stamp)
        If (Not _behindChat AndAlso Not Me.Visible) OrElse idle < 0 OrElse (Not _rest.Checked AndAlso idle < CLng(_idleSeconds) * 1000L) Then Return
        Dim foreground As System.IntPtr = GetForegroundWindow()
        If foreground = System.IntPtr.Zero OrElse WaitingInput() Then Return
        If foreground <> _hwnd AndAlso GetAncestor(_hwnd, 2UI) <> foreground AndAlso
            (Not Me.IsHandleCreated OrElse GetAncestor(Me.Handle, 2UI) <> foreground) Then Return
        ' Share the viewport timer's selection check before reading document
        ' text, inspecting comments, validating queued results or updating cards.
        ' Pending workers remain alive. Their citations are validated on resume.
        If SelectionProtected(stamp) OrElse (_reviewExistingText AndAlso YieldLiveReview()) Then Return
        If _reviewExistingText Then AdvanceCountdown(now)
        Dim moving As System.Boolean = False
        ClassifyPointer(stamp, moving)
        If _reviewExistingText AndAlso now < _nextWordWork AndAlso (stamp = _inputStamp OrElse moving) AndAlso
            now < _probeAfter AndAlso Not _contextInProgress AndAlso
            _nearby < 0 AndAlso _pendingReviewPosition < 0 AndAlso _viewportProbe < 0 AndAlso
            (_proof.Pending Is Nothing OrElse Not _proof.Pending.IsCompleted) AndAlso
            (_deep.Pending Is Nothing OrElse Not _deep.Pending.IsCompleted) AndAlso
            _restAt >= If(_rest.Checked, _length, _localEnd) AndAlso
            (_lastSweepInput = _inputStamp OrElse now < _sweepAfter) Then
            If _lastSweepInput = _inputStamp Then _lastSweepInput = stamp
            _inputStamp = stamp
            Return
        End If
        If Globals.ThisAddIn.AutoDocumentBusy() Then
            If Not HasProgressCaption() Then _status.Text = If(_proof.Pending IsNot Nothing OrElse _deep.Pending IsNot Nothing, "Checking…", "Waiting for Word edits…")
            Return
        End If
        _inTick = True
        Dim watch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
        Try
            If (_reviewExistingText AndAlso YieldLiveReview()) OrElse (Not _behindChat AndAlso Not ReviewHostVisible()) OrElse
                InputChanged(stamp) OrElse Not IsTarget() OrElse _pane Is Nothing OrElse WaitingInput() Then Return
            If InputChanged(stamp) OrElse YieldLiveReview() OrElse Not PrepareReviewSlice() Then Return
            If ModelStamp() <> _modelStamp OrElse (_proof.Model IsNot Nothing AndAlso
                _proof.Model.Context.INI_TextAnalyzeMaxSourceChars <> ThisAddIn._context.INI_TextAnalyzeMaxSourceChars) Then
                _on.Checked = False
                _status.Text = "Model changed. Turn on again."
                Return
            End If
            _pause.Text = "Pause"
            Dim mayReadNext As System.Boolean = False
            _nextWordWork = System.DateTime.MinValue
            Dim probed As System.Boolean = Not _baselineReady OrElse (stamp <> _inputStamp AndAlso Not moving) OrElse now >= _probeAfter
            If probed Then
                Probe(stamp, now)
            ElseIf moving Then
                _inputStamp = stamp
            End If
            If InputChanged(stamp) OrElse _closing OrElse Not _accepted Then Return
            If _reviewExistingText Then
                If _rest.Checked AndAlso (_restAt < _length OrElse _sweepAfter = System.DateTime.MinValue) Then Return
                ReadWordContext(now)
                If InputChanged(stamp) Then Return
            End If
            ' Cursor movement can fill the neighbour queue on every tick. A
            ' completed worker still gets a validation turn before prefetching.
            Dim collected As System.Boolean = CollectSlice(now, watch, stamp)
            If _closing OrElse Not _accepted OrElse InputChanged(stamp) Then Return
            If probed AndAlso Not ContinuousReview() Then
                ' Preserve paragraph mode and the Outlook draft boundary probe.
            ElseIf _nearby >= 0 AndAlso (_rest.Checked OrElse (_nearby >= _localStart AndAlso _nearby < _localEnd)) Then
                Dim pos As System.Int32 = _nearby
                If pos >= _length OrElse CapturePassage(pos, False, True) > pos Then _nearby = -1
            ElseIf collected Then
                ' Validate more citations on the next UI slice.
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
            ' Word COM calls may pump messages. Check again before changing controls.
            If GetForegroundWindow() <> foreground OrElse YieldLiveReview() Then Return
            If _configuring OrElse _closing OrElse Not _accepted OrElse InputChanged(stamp) OrElse YieldLiveReview() Then Return
            If ContinuousReview() Then mayReadNext = True
            If _reviewExistingText Then StoreWordHints(False)
            PrepareComparisons()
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
                If ContinuousReview() AndAlso _restAt >= limit AndAlso idle < CLng(_idleSeconds) * 1000L Then Return
                If _restAt >= limit Then _restAt = If(_rest.Checked, 0, _localStart)
                ReadSweep(limit, stamp, watch)
                If _restAt >= limit Then
                    If FullDocumentReview() Then
                        FinishSweep()
                    End If
                    _lastSweepInput = stamp
                    _sweepAfter = NextSweep(now)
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
