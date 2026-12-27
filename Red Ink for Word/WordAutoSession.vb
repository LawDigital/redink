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
        Friend ProofBatchLimit As System.Int32 = 20
        Friend ContentDone As System.Boolean
        Friend ComparedSource As AutoSource
        Friend ContentBatchLimit As System.Int32 = 20
        Private _indexedSample As AutoSource
        Private _terms As System.String()

        Friend Function Terms() As System.String()
            If _indexedSample IsNot Sample Then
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
        Friend Model As Global.SharedLibrary.SharedLibrary.SharedMethods.IsolatedSpecialTaskModel
        Friend Pending As System.Threading.Tasks.Task(Of AutoResult)
        Friend Stopper As System.Threading.CancellationTokenSource
        Friend Samples As AutoSource()
        Friend FocusCount As System.Int32
        Friend Comparison As ComparisonPlan
        Friend Window As ComparisonWindow
        Friend Supplement As ReviewSupplement
        Friend SentRevision As System.Int64
        Friend SentVisit As System.Int64
        Friend GatherUntil As System.DateTime
        Friend LastStart As System.DateTime
        Friend NextRun As System.DateTime
        Friend Validation As System.Collections.Generic.Queue(Of AutoSource)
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
            Samples = Nothing
            Comparison = Nothing
            Window = Nothing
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
    Private _reviewExistingText As System.Boolean
    Private _freeze As System.DateTime

    Private Function FullDocumentReview() As System.Boolean
        Return _reviewExistingText AndAlso _rest.Checked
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
            ' Preparation runs asynchronously. If the user has since moved to Chat,
            ' leave the initial target check and baseline read to the regular timer.
            Dim deferBaseline As System.Boolean = YieldToChat()
            If Not _on.Checked OrElse (Not deferBaseline AndAlso Not IsTarget()) OrElse ModelStamp() <> stamp Then
                failure = "Document or model changed. Turn on again."
                Return
            End If
            _modelStamp = stamp
            _proof.Model = models(0)
            _deep.Model = models(1)
            Try
                ' Capture only the active passage and the story length on entry.
                ' Remaining passages are captured incrementally during typing pauses.
                If Not deferBaseline AndAlso Not YieldToChat() AndAlso PrepareReviewSlice() Then Probe(_inputStamp, System.DateTime.UtcNow)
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
        _comparisons = Nothing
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
            runner.GatherUntil = System.DateTime.MinValue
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
    Private Sub OfferHint(h As AutoSuggestion)
        If Not Live(h.Source) OrElse (h.Other IsNot Nothing AndAlso Not Live(h.Other)) Then Return
        If _uncertain.Count > 0 AndAlso _uncertain.Contains(h.Identity()) Then Return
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
                _renderNeeded = True
            End If
            MarkIgnored(h)
            Return
        End If
        If equivalent IsNot Nothing Then
            Dim merged = MergeCorrection(equivalent, h)
            If merged IsNot equivalent Then
                _hints(_hints.IndexOf(equivalent)) = merged
                _renderNeeded = True
            End If
            Return
        End If
        If _hints.Exists(Function(existing) existing.Kind = h.Kind AndAlso
            (existing.Source Is h.Source OrElse existing.Source Is h.Other) AndAlso
            (h.Other IsNot Nothing OrElse existing.Offset = h.Offset) AndAlso existing.Identity() = h.Identity()) Then Return
        If IsWordCorrection(h) AndAlso _hints.Exists(Function(existing) existing.Kind = h.Kind AndAlso
            existing.Quote = h.Quote AndAlso existing.Source Is h.Source AndAlso existing.Offset = h.Offset) Then Return
        _hints.Add(h)
        _renderNeeded = True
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
                _renderNeeded = True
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
        Dim findings = WordAutoReview.LocalPunctuation(sample, ThisAddIn._context.INI_DoubleS)
        If findings.Count = 0 Then Return
        ' The range was just read on this thread. Reuse it, without another
        ' Word call. Keep the overlap for recognition, not duplicate cards.
        For Each h As AutoSuggestion In findings
            If h.Offset >= 3000 Then Continue For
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
        _ignored.Clear()
        Dim restore As AutoSuggestion() = _suppressed.ToArray()
        _suppressed.Clear()
        For Each h As AutoSuggestion In restore
            OfferHint(h)
        Next
        For Each sample As AutoSource In restore.Select(Function(h) h.Source).Distinct()
            ConsolidateEdits(sample)
        Next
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
        If FullDocumentReview() Then
            ResetComparisons()
            _limited = False
            _proof.Failures = 0
            _deep.Failures = 0
        End If
        _nearby = -1
        _viewportProbe = If(_rest.Checked AndAlso Not _viewApproximate, _viewPosition, -1)
        _sweepAfter = System.DateTime.MinValue
        _retryAt = System.DateTime.MinValue
        _notice = ""
        For Each runner As Lane In {_proof, _deep}
            runner.GatherUntil = System.DateTime.MinValue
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
        If target = root AndAlso _reviewWindow Is Nothing AndAlso _pane.DockPosition = Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionRight Then
            Dim edge As System.Drawing.Point = Me.PointToScreen(System.Drawing.Point.Empty)
            If edge.X > area.Left AndAlso edge.X < area.Right AndAlso edge.Y >= area.Top AndAlso edge.Y < area.Bottom Then
                area = System.Drawing.Rectangle.FromLTRB(area.Left, edge.Y, edge.X, area.Bottom)
            End If
        End If
        Return area
    End Function

    ' Implemented only by the Word host. The call is omitted in Outlook.
    Partial Private Sub CheckChatInput(ByRef defer As System.Boolean)
    End Sub

    ' UI thread only. Do not stop the clocks, clear a pending worker or move
    ' keyboard focus. Recheck the live document before using any waiting result.
    Private Function YieldToChat() As System.Boolean
        Dim defer As System.Boolean = False
        CheckChatInput(defer)
        If defer Then
            _probeAfter = System.DateTime.MinValue
            _viewRefresh = System.DateTime.MinValue
        End If
        Return defer
    End Function

    ' UI-thread only. Never read document text, collect responses or start a
    ' request here. Word scrolling must not wait for a review pause or retry.
    Private Sub ViewTick(sender As System.Object, e As System.EventArgs)
        If _inTick OrElse _acting OrElse _configuring OrElse _closing OrElse Not _accepted OrElse
            Not Me.Visible OrElse _window Is Nothing OrElse _pane Is Nothing OrElse (Not _rest.Checked AndAlso _hints.Count = 0) Then Return
        Dim now = System.DateTime.UtcNow
        If now < _viewAfter OrElse now < _pauseUntil OrElse KeyPending() OrElse YieldToChat() OrElse CardInteraction() Then Return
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
            If KeyPending() OrElse Not IsTarget() OrElse Not ReviewHostVisible() Then Return
            If sampleDue Then
                _viewInput = input.Stamp
                _viewRefresh = now.AddMilliseconds(250)
                FollowDocument(now, root)
                If idle < 200 Then _viewRefresh = now.AddMilliseconds(200)
            End If
            If KeyPending() OrElse _closing OrElse _configuring OrElse GetForegroundWindow() <> root OrElse YieldToChat() Then Return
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
            If KeyPending() OrElse YieldToChat() Then Return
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
        If KeyPending() OrElse _closing OrElse _configuring OrElse GetForegroundWindow() <> root OrElse YieldToChat() Then Return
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

    ' Word moves the live anchor when an earlier paragraph changes length.
    ' Reuse that passage instead of keeping two cache entries for one range.
    ' Match the complete projected text AND the current physical boundaries.
    Private Function ReuseMovedPassage(first As System.Int32, finish As System.Int32, text As System.String,
                                       area As Microsoft.Office.Interop.Word.Range, priority As System.Boolean) As System.Boolean
        Dim prior As AutoSource = Nothing
        For Each pair In _anchors
            Dim sample As AutoSource = pair.Key
            If sample.First = first OrElse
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
        For Each runner As Lane In {_proof, _deep}
            If runner.Samples IsNot Nothing AndAlso runner.Samples.Contains(prior) Then Return True
        Next
        Dim updated As New AutoSource(first, finish, text, prior.ProofingLanguage)
        _blocks.Remove(prior.First)
        block.Sample = updated
        block.LayoutVersion = _layoutVersion
        If priority Then block.Priority = True
        _blocks.Add(first, block)
        _anchors.Remove(prior)
        _anchors.Add(updated, area)
        For Each item As AutoSuggestion In _hints.Concat(_suppressed)
            If item.Source Is prior Then item.Source = updated
            If item.Other Is prior Then item.Other = updated
            If item.PreviewContext IsNot Nothing AndAlso item.PreviewContext.Source Is prior Then item.PreviewContext.Source = updated
        Next
        _renderNeeded = True
        System.Diagnostics.Trace.WriteLine("InkyAuto.Reindex: retained verified passage at its current Word position.")
        Return True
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
            ' Identical text at a former position may be a different occurrence.
            Dim priorPin As Microsoft.Office.Interop.Word.Range = Nothing
            Dim samePosition As System.Boolean = Not _anchors.TryGetValue(old.Sample, priorPin) OrElse
                (priorPin.Start = first AndAlso priorPin.End = finish)
            If samePosition AndAlso old.Sample.Finish = finish AndAlso old.Sample.Text = text Then
                old.LayoutVersion = _layoutVersion
                If priority Then old.Priority = True
                Return nextPosition
            End If
            If Not samePosition AndAlso _rest.Checked AndAlso priorPin.Start <> first AndAlso priorPin.Start < _length Then
                _nearby = priorPin.Start
            End If
            ' One insertion can shift all following offsets. Replacing cached
            ' slices at those offsets is part of the already observed edit.
            If _baselineReady AndAlso old.LayoutVersion = _layoutVersion AndAlso old.Sample.Text <> text Then _changeRevision += 1
            Forget(old.Sample)
        End If
        If System.String.IsNullOrWhiteSpace(text.TrimEnd(Microsoft.VisualBasic.ChrW(7))) Then Return nextPosition
        If ReuseMovedPassage(first, finish, text, slice, priority OrElse recent) Then Return nextPosition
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
        _blocks(first) = New Passage With {.Sample = New AutoSource(first, finish, text, ReadProofingLanguage(slice)), .Priority = priority OrElse recent, .Age = _sequence,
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
            If FullDocumentReview() Then _restAt = 0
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
        Friend YieldToContent As System.Boolean

        Friend Sub New(current As Passage(), revisionNumber As System.Int64, sequenceNumber As System.Int64)
            Revision = revisionNumber
            Sequence = sequenceNumber
            Ordered = current.OrderBy(Function(p) p.Sample.First).ToArray()
            If Ordered.Length = 0 Then Return
            If Ordered.Length <= 40 AndAlso Ordered.Sum(Function(p) CLng(p.Sample.Text.Length)) <= 8000 Then
                Windows.Enqueue(New ComparisonWindow(Ordered.Select(Function(p) p.Sample).ToArray()))
                Return
            End If
            ' A pair of groups fits the existing 8000 character / 40 passage limit.
            Dim groups As New System.Collections.Generic.List(Of AutoSource())()
            Dim group As New System.Collections.Generic.List(Of AutoSource)()
            Dim size As System.Int32 = 0
            For Each block As Passage In Ordered
                If block.Sample.Text.Length > 4000 Then
                    Incomplete = True
                    Continue For
                End If
                If group.Count >= 20 OrElse size + block.Sample.Text.Length > 4000 Then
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
            Dim size As System.Int32 = 8000 - targets.Sum(Function(s) s.Text.Length)
            Dim others As New System.Collections.Generic.List(Of AutoSource)()
            Dim center As System.Int32 = targets(0).First
            Dim nearby = Ordered.OrderBy(Function(p) System.Math.Abs(p.Sample.First - center))
            For Each p As Passage In RelatedContext(targets, Ordered).Concat(Ordered.Take(1)).
                    Concat(Ordered.Skip(Ordered.Length - 1)).Concat(nearby)
                If targets.Contains(p.Sample) OrElse others.Contains(p.Sample) OrElse p.Sample.Text.Length > size Then Continue For
                others.Add(p.Sample)
                size -= p.Sample.Text.Length
                If targets.Count + others.Count >= 40 OrElse size <= 0 Then Exit For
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
            If Not invalid AndAlso saturated AndAlso window.Focus.Length > 1 Then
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
        Return FullDocumentReview() AndAlso ("," & ContentChecks() & ",").Contains(",contradiction,")
    End Function

    Private Function OtherChecks() As System.String
        Return System.String.Join(",", ContentChecks().Split(","c).Where(Function(kind) kind <> "contradiction"))
    End Function

    Private Function CurrentComparisons() As ComparisonPlan
        If Not WantsComparison() OrElse _comparisons Is Nothing OrElse Not _comparisons.Current(_changeRevision, _sequence) Then Return Nothing
        Return _comparisons
    End Function

    Private Sub PrepareComparisons()
        If Not WantsComparison() OrElse _deep.Unavailable OrElse _restAt < _length OrElse
           Not _baselineReady OrElse CurrentComparisons() IsNot Nothing Then Return
        Dim current = _blocks.Values.Where(Function(p) p.LayoutVersion = _layoutVersion AndAlso InReviewScope(p.Sample)).ToArray()
        _comparisons = New ComparisonPlan(current, _changeRevision, _sequence)
        ReviewTrace("Plan revision=" & _changeRevision.ToString() & " passages=" & current.Length.ToString() &
            " windows=" & _comparisons.Windows.Count.ToString() & " selective=" & _comparisons.Selective.ToString())
    End Sub

    Private Sub ResetComparisons()
        _comparisons = Nothing
        For Each block As Passage In _blocks.Values
            block.ComparedSource = Nothing
        Next
    End Sub

    Private Shared Function ReviewDue(runner As Lane) As System.DateTime
        Dim intervalEnd As System.DateTime = runner.LastStart.AddSeconds(If(runner.Deep, _contentSeconds, _proofSeconds))
        Return If(runner.NextRun > intervalEnd, runner.NextRun, intervalEnd)
    End Function

    Private Function HasReviewTrigger(runner As Lane) As System.Boolean
        If runner.Unavailable Then Return False
        If FullDocumentReview() Then
            ' Revision zero is a real document. A dispatched batch covers only
            ' its focus passages, not all text captured in the same revision.
            If runner.Deep AndAlso ContentChecks() = "" Then Return False
            If runner.Failures >= 2 AndAlso runner.SentRevision = _changeRevision Then Return False
            If runner.Deep AndAlso WantsComparison() Then
                Dim plan As ComparisonPlan = CurrentComparisons()
                If plan IsNot Nothing AndAlso plan.Windows.Count > 0 Then Return True
                If OtherChecks() = "" Then Return False
            End If
            Return _blocks.Values.Any(Function(p) p.LayoutVersion = _layoutVersion AndAlso p.NeedsReview(runner.Deep))
        End If
        ' Keep the existing edit trigger for mail and visit trigger for a paragraph.
        If runner.Deep AndAlso _criteriaPending Then Return True
        If runner.SentRevision <> _changeRevision Then Return True
        Return Not _rest.Checked AndAlso _localStart >= 0 AndAlso runner.SentVisit <> _localVisit
    End Function

    Private _supplementLane As System.Func(Of Lane)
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
        Dim frequency As New System.Collections.Generic.Dictionary(Of System.String, System.Int32)(System.StringComparer.OrdinalIgnoreCase)
        For Each p As Passage In candidates
            If focus.Contains(p.Sample) Then
                For Each term As System.String In p.Terms()
                    frequency(term) = 0
                Next
            End If
        Next
        Dim sharedTerms As New System.Collections.Generic.Dictionary(Of Passage, System.String())()
        For Each p As Passage In candidates
            If focus.Contains(p.Sample) Then Continue For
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

    Private Sub StartReview(runner As Lane, now As System.DateTime, stamp As System.UInt32)
        ' Serialise requests per editor only. A waiting lane never advances
        ' its revision or interval. Other documents have their own workers.
        If _proof.Pending IsNot Nothing OrElse _deep.Pending IsNot Nothing Then Return
        If _rest.Checked AndAlso (_nearby >= 0 OrElse _pendingReviewPosition >= 0 OrElse _inputStamp <> stamp) Then Return
        If now < ReviewDue(runner) OrElse InputChanged(stamp) Then Return
        If Not HasReviewTrigger(runner) Then Return
        If runner.InvalidSample IsNot Nothing AndAlso (runner.SentRevision <> _changeRevision OrElse Not Live(runner.InvalidSample) OrElse Not InReviewScope(runner.InvalidSample)) Then runner.InvalidSample = Nothing
        Dim checks As System.String = If(runner.Deep, ContentChecks(), "spelling,grammar,punctuation,style")
        If checks = "" Then Return
        Dim complete As System.Boolean = FullDocumentReview()
        If runner.Deep AndAlso WantsComparison() Then
            Dim plan As ComparisonPlan = CurrentComparisons()
            checks = OtherChecks()
            Dim localPending As System.Boolean = checks.Length > 0 AndAlso
                _blocks.Values.Any(Function(p) p.LayoutVersion = _layoutVersion AndAlso p.NeedsReview(True))
            If plan Is Nothing Then
                ' Give a short document time to finish its first sweep. For long
                ' documents keep incremental feedback during the initial read.
                If runner.GatherUntil = System.DateTime.MinValue Then runner.GatherUntil = now.AddSeconds(30)
                If now < runner.GatherUntil Then Return
            ElseIf plan.Windows.Count > 0 AndAlso (Not plan.YieldToContent OrElse Not localPending) Then
                runner.Comparison = plan
                runner.Window = plan.NextWindow()
                DispatchReview(runner, now, stamp, runner.Window.AllSources(), runner.Window.Focus.Length,
                               "contradiction", Nothing)
                Return
            End If
            If Not localPending Then Return
        End If
        Dim capacity As System.Int32 = If(runner.Deep, 8000, 4000)
        Dim size As System.Int32 = capacity
        Dim maxPassages As System.Int32 = 20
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
        For Each p As Passage In candidates
            If runner.InvalidSample IsNot Nothing AndAlso runner.InvalidSample IsNot p.Sample Then Continue For
            If complete AndAlso p.Sample.Text.Length > capacity Then
                ' A projected passage can exceed the limit even for a bounded
                ' physical slice. Skip only this snapshot in this check.
                If runner.Deep Then
                    p.ContentSkipped = True
                Else
                    p.ProofSkipped = True
                End If
                System.Diagnostics.Trace.WriteLine("InkyAuto." & runner.Caption & ": projected passage exceeds the request limit.")
                Continue For
            End If
            If complete Then
                Dim batchLimit As System.Int32 = If(runner.Deep, p.ContentBatchLimit, p.ProofBatchLimit)
                If batch.Count >= batchLimit Then Continue For
                If p.Sample.Text.Length <= size Then maxPassages = System.Math.Min(maxPassages, batchLimit)
            End If
            If batch.Count >= maxPassages Then Exit For
            If p.Sample.Text.Length > size Then Continue For
            If runner.Deep AndAlso batch.Count > 0 AndAlso size - p.Sample.Text.Length < 3200 Then Exit For
            batch.Add(p.Sample)
            If runner.InvalidSample Is p.Sample Then
                size -= p.Sample.Text.Length
                Exit For
            End If
            size -= p.Sample.Text.Length
        Next
        ' Collect enough passages for comparison without blocking the UI.
        ' Dispatching one check must not restart the other check's wait.
        If complete AndAlso runner.InvalidSample Is Nothing AndAlso _restAt < _length AndAlso
            batch.Count > 0 AndAlso batch.Count < maxPassages AndAlso batch.Count = candidates.Length AndAlso size > 0 Then
            If runner.GatherUntil = System.DateTime.MinValue Then runner.GatherUntil = now.AddSeconds(8)
            If now < runner.GatherUntil Then Return
        End If
        If complete Then runner.GatherUntil = System.DateTime.MinValue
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
        Dim count As System.Int32 = batch.Count
        If runner.Deep AndAlso runner.InvalidSample IsNot batch(0) Then
            Dim center As System.Int32 = batch(0).First
            Dim ordered = eligible.Where(Function(p) p.LayoutVersion = _layoutVersion).OrderBy(Function(p) p.Sample.First).ToArray()
            Dim nearby = ordered.Where(Function(p) Not batch.Contains(p.Sample)).OrderBy(Function(p) System.Math.Abs(p.Sample.First - center)).ToArray()
            Dim related As Passage() = New Passage() {}
            If nearby.Length + count > 40 OrElse nearby.Sum(Function(p) CLng(p.Sample.Text.Length)) > size Then
                related = RelatedContext(batch, ordered)
            End If
            ' Keep the best cross-reference, a neighbour, both ends and more related evidence as space allows.
            For Each p As Passage In related.Take(1).Concat(nearby.Take(1)).Concat(ordered.Take(1)).
                    Concat(ordered.Skip(System.Math.Max(0, ordered.Length - 1))).Concat(related).Concat(nearby)
                If batch.Contains(p.Sample) OrElse p.Sample.Text.Length > size Then Continue For
                batch.Add(p.Sample)
                size -= p.Sample.Text.Length
                If batch.Count >= 40 Then Exit For
            Next
        End If
        DispatchReview(runner, now, stamp, batch.ToArray(), count, checks, extra)
    End Sub

    Private Sub DispatchReview(runner As Lane, now As System.DateTime, stamp As System.UInt32,
            samples As AutoSource(), count As System.Int32, checks As System.String, extra As ReviewSupplement)
        Dim complete As System.Boolean = FullDocumentReview()
        runner.Supplement = extra
        Dim chosen = runner.Model
        ' The model snapshot can outlive a settings change. Read the current Location
        ' before dispatch and respect an explicitly cleared setting.
        Dim reviewLocation As System.String = If(ThisAddIn.INI_Location, ThisAddIn.Location)
        Dim deep As System.Boolean = runner.Deep
        Dim guide As System.String = If(deep, _guidance.Text.Trim(), "")
        Dim goal As System.String = If(deep, _goal.Text.Trim(), "")
        runner.Samples = samples
        runner.FocusCount = count
        runner.Stopper = New System.Threading.CancellationTokenSource()
        Dim token As System.Threading.CancellationToken = runner.Stopper.Token
        If _configuring OrElse _closing OrElse Not _accepted OrElse InputChanged(stamp) Then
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
        _status.Text = "Checking… · " & If(deep, "Content", "Spelling")
        ReviewTrace("Start deep=" & deep.ToString() & " focus=" & count.ToString() &
            " comparison=" & (runner.Comparison IsNot Nothing).ToString() & " supplied=" & samples.Length.ToString() &
            " full=" & complete.ToString() & " characters=" & samples.Sum(Function(sample) sample.Text.Length).ToString() &
            " revision=" & _changeRevision.ToString() & " cursorFirst=" & (samples(0).First = _cursor).ToString() &
            " idleSeconds=" & _idleSeconds.ToString() & " intervalSeconds=" & If(deep, _contentSeconds, _proofSeconds).ToString())
        runner.Pending = System.Threading.Tasks.Task.Run(Of AutoResult)(
            Function() WordAutoReview.RunAsync(chosen, samples, count, deep, checks, guide, goal, reviewLocation, extra, token), token)
    End Sub

    ' The timer only observes completed workers. It never waits for the model.
    ' Validate a single cited passage per idle slice before publishing the cards.
    Private Function Collect(runner As Lane, now As System.DateTime) As System.Boolean
        Dim work = runner.Pending
        If work Is Nothing OrElse Not work.IsCompleted Then Return False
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
        If runner.Supplement IsNot Nothing AndAlso _publishSupplement IsNot Nothing Then
            Dim extra = runner.Supplement
            runner.Supplement = Nothing
            If runner.SentRevision = _changeRevision Then _publishSupplement.Invoke(extra, reply)
        End If
        If runner.Validation Is Nothing Then
            ReviewTrace("Response deep=" & runner.Deep.ToString() &
                " comparison=" & (runner.Comparison IsNot Nothing).ToString() &
                " contradictions=" & reply.Items.Where(Function(h) h.Kind = "contradiction").Count().ToString() &
                " capped=" & (reply.ContentAtLimit OrElse reply.ProofAtLimit).ToString() &
                " focus=" & runner.FocusCount.ToString() & " valid=" & reply.Items.Count.ToString() &
                " rejected=" & reply.Rejected.ToString() & " invalid=" & reply.InvalidResponse.ToString())
        End If
        If Not runner.Samples.Take(runner.FocusCount).Any(Function(sample) Live(sample)) Then
            runner.ClearRequest()
            Return True
        End If
        If reply.InvalidResponse Then
            If runner.Comparison IsNot Nothing Then
                runner.Comparison.Finish(runner.Window, True, False)
                runner.Notice = reply.Notice
                If runner.NextRun < now.AddSeconds(4) Then runner.NextRun = now.AddSeconds(4)
                ReviewTrace("Invalid comparison attempt=" & runner.Window.Attempts.ToString())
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
            ReviewTrace("Disabled deep=" & runner.Deep.ToString())
            Return True
        End If
        If reply.RetrySeconds > 0 Then
            ReviewTrace("Retry seconds=" & reply.RetrySeconds.ToString())
            runner.Notice = reply.Notice.Replace("Retrying…", "Waiting for changes.")
            runner.Failures += 1
            If FullDocumentReview() AndAlso runner.Failures >= 2 Then
                runner.Notice = runner.Caption & " incomplete. Check the connection or model. Retry after editing or switching review off and on."
            End If
            Dim retry = now.AddSeconds(System.Math.Min(1800, reply.RetrySeconds * System.Math.Pow(2, System.Math.Min(5, runner.Failures - 1))))
            If runner.NextRun < retry Then runner.NextRun = retry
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
                    If FullDocumentReview() AndAlso Live(sample) Then
                        If runner.Comparison IsNot Nothing Then
                            runner.Comparison.Incomplete = True
                        ElseIf Not runner.Deep Then
                            _blocks(sample.First).ProofSkipped = True
                        ElseIf runner.Samples.Take(runner.FocusCount).Contains(sample) Then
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
                        If Not runner.Verified.Contains(h.Source) OrElse
                            (h.Other IsNot Nothing AndAlso Not runner.Verified.Contains(h.Other)) Then Continue For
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
            ReviewTrace("Comparison completed=" & runner.Comparison.Completed.ToString() &
                " pending=" & runner.Comparison.Windows.Count.ToString() & " incomplete=" & runner.Comparison.Incomplete.ToString())
        Else
            CompletePassages(runner, reply)
        End If
        ReviewTrace("Published deep=" & runner.Deep.ToString() &
            " verifiedSources=" & runner.Verified.Count.ToString() & " hints=" & _hints.Count.ToString())
        runner.Failures = 0
        runner.ClearRequest()
        TrimAnchors()
        UpdateHintCount()
        runner.Notice = If(reply.Rejected > 0 AndAlso reply.Notice = "", reply.Rejected.ToString() & " unverified suggestions skipped.", reply.Notice)
        Return True
    End Function

    Private Sub CompletePassages(runner As Lane, reply As AutoResult)
        For i As System.Int32 = 0 To runner.FocusCount - 1
            Dim sample = runner.Samples(i)
            If Not Live(sample) Then Continue For
            If runner.Deep Then
                Dim contentBlock As Passage = _blocks(sample.First)
                If contentBlock.ContentSkipped Then Continue For
                If FullDocumentReview() AndAlso reply.ContentAtLimit Then
                    ' Preserve verified cards and split saturated batches. Bound retries by halving.
                    If runner.FocusCount > 1 Then
                        contentBlock.ContentBatchLimit = runner.FocusCount \ 2
                    Else
                        contentBlock.ContentSkipped = True
                    End If
                    System.Diagnostics.Trace.WriteLine("InkyAuto.Content: result limit, focus=" & runner.FocusCount.ToString())
                Else
                    contentBlock.ContentDone = True
                End If
            ElseIf FullDocumentReview() AndAlso _blocks(sample.First).ProofSkipped Then
                Continue For
            ElseIf FullDocumentReview() AndAlso reply.ProofAtLimit Then
                ' A full response may have left the last focus passages unchecked.
                ' Split it on the next pass, without ever retrying a single
                ' saturated passage indefinitely or dropping verified findings.
                Dim block As Passage = _blocks(sample.First)
                If runner.FocusCount > 1 Then
                    block.ProofBatchLimit = runner.FocusCount \ 2
                Else
                    block.ProofSkipped = True
                End If
            Else
                _blocks(sample.First).ProofDone = True
            End If
        Next
    End Sub

    Private _hostIdleStatus As System.Func(Of System.String)
    Private _hostReadFailure As System.Action(Of System.Exception)

    Private _countdownDue As System.DateTime
    Private _countdownText As System.String
    Private _countdownKind As System.String = ""

    Private Sub AdvanceCountdown(now As System.DateTime)
        If _countdownDue = System.DateTime.MinValue OrElse _status.Text <> _countdownText Then Return
        Dim remaining As System.Int32 = CInt(System.Math.Max(0.0R, System.Math.Ceiling((_countdownDue - now).TotalSeconds)))
        Dim current As System.String = If(remaining = 0, "Check due · waiting for active editor and pause", "Next check in " & remaining.ToString() & " s")
        If remaining > 0 OrElse FullDocumentReview() Then current &= _countdownKind
        If _limited Then current &= " · Partial coverage"
        If current = _countdownText Then Return
        _countdownText = current
        _status.Text = current
    End Sub

    Private Sub ReviewStatus(now As System.DateTime)
        _countdownDue = System.DateTime.MinValue
        Dim state As System.String = ""
        Dim eligible = _blocks.Values.Where(Function(p) InReviewScope(p.Sample) AndAlso p.LayoutVersion = _layoutVersion)
        Dim full As System.Boolean = FullDocumentReview()
        Dim reading As System.Boolean = full AndAlso _restAt < _length
        Dim includeContent As System.Boolean = ContentChecks() <> ""
        Dim proofWaiting As System.Boolean = HasReviewTrigger(_proof) AndAlso (full OrElse eligible.Any(Function(p) p.NeedsReview(False)))
        Dim contentWaiting As System.Boolean = includeContent AndAlso HasReviewTrigger(_deep) AndAlso (full OrElse eligible.Any(Function(p) p.NeedsReview(True)))
        Dim reviewing As System.Boolean = full AndAlso (reading OrElse proofWaiting OrElse contentWaiting)
        If (_proof.Pending IsNot Nothing AndAlso Not _proof.Pending.IsCompleted) OrElse
            (_deep.Pending IsNot Nothing AndAlso Not _deep.Pending.IsCompleted) Then
            state = "Checking… · " & If(_proof.Pending IsNot Nothing, "Spelling", If(_deep.Comparison IsNot Nothing, "Contradictions", "Content"))
        ElseIf _proof.Pending IsNot Nothing OrElse _deep.Pending IsNot Nothing Then
            state = "Verifying hints…"
            If full Then state &= " · " & If(_proof.Pending IsNot Nothing, _proof.Caption, _deep.Caption)
        ElseIf _renderNeeded Then
            state = "Updating hints…"
        ElseIf _notice <> "" AndAlso Not reviewing AndAlso Not (full AndAlso (_proof.Notice <> "" OrElse
            (includeContent AndAlso _deep.Notice <> "") OrElse eligible.Any(Function(p) p.ProofSkipped OrElse p.ContentSkipped))) Then
            state = _notice
        ElseIf Not reviewing AndAlso _proof.Notice <> "" AndAlso Not HasReviewTrigger(_proof) Then
            state = _proof.Notice
            If full AndAlso includeContent AndAlso _deep.Notice <> "" Then state &= System.Environment.NewLine & _deep.Notice
        ElseIf Not reviewing AndAlso _deep.Notice <> "" AndAlso Not HasReviewTrigger(_deep) Then
            state = _deep.Notice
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
                state = If(reading, "Reading document…", "Queued…")
            End If
        ElseIf reading Then
            state = "Reading document…"
        ElseIf full AndAlso eligible.Any(Function(p) p.ProofSkipped) Then
            state = "Spelling incomplete · some passages skipped or at the result limit"
        ElseIf full AndAlso includeContent AndAlso eligible.Any(Function(p) p.ContentSkipped) Then
            state = "Content incomplete · some passages skipped or at the result limit"
        ElseIf eligible.Any(Function(p) p.ProofSkipped OrElse p.ContentSkipped) Then
            state = "Some passages skipped"
        ElseIf _hostIdleStatus IsNot Nothing Then
            state = _hostIdleStatus.Invoke()
        ElseIf _rest.Checked Then
            state = "Waiting for changes"
        ElseIf _blocks.Count > 0 Then
            state = "Checked"
        End If
        If full AndAlso eligible.Any() Then
            ' The final counts remain visible even when there were no hints.
            ' While reading, the number of passages is not yet known.
            Dim total As System.String = If(reading, "", "/" & eligible.Count().ToString())
            Dim progress As System.String = System.Environment.NewLine & "Passages · " & _proof.Caption & " " &
                eligible.Count(Function(p) p.ProofDone).ToString() & total
            If includeContent AndAlso (Not WantsComparison() OrElse OtherChecks().Length > 0) Then
                progress &= " · " & _deep.Caption & " " & eligible.Count(Function(p) p.ContentDone).ToString() & total
            End If
            Dim plan As ComparisonPlan = CurrentComparisons()
            If plan IsNot Nothing Then
                progress &= System.Environment.NewLine & "Contradiction checks " & plan.Completed.ToString() & "/" &
                    (plan.Completed + plan.Windows.Count).ToString()
                If plan.Selective Then progress &= " · Selected comparisons"
                If plan.Incomplete Then progress &= " · Incomplete"
            End If
            state &= progress
            If _countdownDue <> System.DateTime.MinValue Then _countdownKind &= progress
        End If
        If _limited Then state &= " · Partial coverage"
        _countdownText = state
        If _status.Text <> state Then _status.Text = state
    End Sub

    Private Sub Tick(sender As System.Object, e As System.EventArgs)
        If _inTick OrElse _acting OrElse _configuring OrElse _closing OrElse Not _accepted OrElse YieldToChat() OrElse CardInteraction() Then Return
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
            If Not IsTarget() OrElse _pane Is Nothing OrElse Not ReviewHostVisible() OrElse WaitingInput() Then Return
            If InputChanged(stamp) OrElse YieldToChat() OrElse Not PrepareReviewSlice() Then Return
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
            ' Word COM calls may pump messages. Check again before changing controls.
            If GetForegroundWindow() <> foreground OrElse YieldToChat() Then Return
            If _renderNeeded AndAlso now >= _freeze AndAlso Not WaitingInput() Then Render()
            If _configuring OrElse _closing OrElse Not _accepted OrElse InputChanged(stamp) OrElse YieldToChat() Then Return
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
                If _restAt >= limit Then _restAt = If(_rest.Checked, 0, _localStart)
                _restAt = CapturePassage(_restAt, False)
                If _restAt >= limit Then
                    If FullDocumentReview() Then
                        ' Retire obsolete coordinates only after the full traversal.
                        ' Keep live anchors and pending citations for validation.
                        For Each obsolete As Passage In _blocks.Values.Where(Function(p) p.LayoutVersion <> _layoutVersion AndAlso
                            Not _anchors.ContainsKey(p.Sample) AndAlso
                            (_proof.Samples Is Nothing OrElse Not _proof.Samples.Contains(p.Sample)) AndAlso
                            (_deep.Samples Is Nothing OrElse Not _deep.Samples.Contains(p.Sample))).ToArray()
                            Forget(obsolete.Sample)
                        Next
                    End If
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
