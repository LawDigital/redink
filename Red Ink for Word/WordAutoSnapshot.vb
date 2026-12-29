' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' One main-story copy on the Office thread. Managed-only analysis and projection
' on a worker, followed by publication on the owning pane's timer.
Option Strict On
Option Explicit On
Option Infer On

Partial Friend NotInheritable Class WordAutoPane
    Private NotInheritable Class ReviewBlock
        Friend ReadOnly First, Finish As System.Int32
        Friend ReadOnly Language As System.String
        Private ReadOnly _text As System.String
        Private ReadOnly _starts, _finishes As System.Collections.Generic.List(Of System.Int32)
        Private ReadOnly _ends As New System.Collections.Generic.List(Of System.Int32)()

        Friend Sub New(firstPosition As System.Int32, lastPosition As System.Int32, body As System.String,
                       languageTag As System.String,
                       Optional starts As System.Collections.Generic.List(Of System.Int32) = Nothing,
                       Optional finishes As System.Collections.Generic.List(Of System.Int32) = Nothing)
            First = firstPosition
            Finish = lastPosition
            Language = languageTag
            _text = body
            _starts = starts
            _finishes = finishes
            If body Is Nothing OrElse First < 0 OrElse Finish <= First OrElse
                (starts Is Nothing) <> (finishes Is Nothing) OrElse
                (starts Is Nothing AndAlso body.Length <> Finish - First) OrElse
                (starts IsNot Nothing AndAlso (starts.Count <> body.Length OrElse finishes.Count <> body.Length)) Then
                Throw New System.IO.InvalidDataException("Invalid Word block extent.")
            End If

            Dim boundary As System.Int32 = First
            For i As System.Int32 = 0 To body.Length - 1
                If starts IsNot Nothing Then
                    ' A note token or a supplementary character can occupy one
                    ' native span with several projected UTF-16 units.
                    If starts(i) < First OrElse finishes(i) > Finish OrElse starts(i) >= finishes(i) OrElse
                        (i > 0 AndAlso starts(i) < finishes(i - 1) AndAlso
                         (starts(i) <> starts(i - 1) OrElse finishes(i) <> finishes(i - 1))) Then
                        Throw New System.IO.InvalidDataException("Non-monotone Word block map.")
                    End If
                End If
                If body(i) = Microsoft.VisualBasic.ChrW(13) Then
                    If i + 1 < body.Length AndAlso body(i + 1) = Microsoft.VisualBasic.ChrW(7) Then Continue For
                ElseIf body(i) <> Microsoft.VisualBasic.ChrW(7) Then
                    Continue For
                End If
                Dim last = If(finishes Is Nothing, First + i + 1, finishes(i))
                If last <= boundary Then Throw New System.IO.InvalidDataException("Invalid Word paragraph boundary.")
                _ends.Add(last)
                boundary = last
            Next
            ' A deleted paragraph mark joins two physical paragraphs. Use
            ' the verified visible boundaries, never a native paragraph count.
            If boundary < Finish Then
                If starts Is Nothing Then Throw New System.IO.InvalidDataException("Missing final paragraph mark.")
                _ends.Add(Finish)
            End If
        End Sub

        Friend Function Bounds(position As System.Int32, ByRef start As System.Int32, ByRef limit As System.Int32) As System.Boolean
            If position < First OrElse position >= Finish Then Return False
            Dim index As System.Int32 = _ends.BinarySearch(position + 1)
            If index < 0 Then index = Not index
            start = If(index = 0, First, _ends(index - 1))
            limit = _ends(index)
            Return True
        End Function

        Friend Function SafeEnd(position As System.Int32) As System.Int32
            If _starts Is Nothing OrElse position >= Finish Then Return position
            Dim at As System.Int32 = _starts.BinarySearch(position)
            If at >= 0 Then Return position
            at = Not at
            If at > 0 AndAlso _finishes(at - 1) > position Then Return _finishes(at - 1)
            Return position
        End Function

        Friend Function Offset(position As System.Int32) As System.Int32
            If _starts Is Nothing Then Return position - First
            Dim lower As System.Int32 = 0
            Dim upper As System.Int32 = _starts.Count
            While lower < upper
                Dim middle As System.Int32 = lower + (upper - lower) \ 2
                If _starts(middle) < position Then
                    lower = middle + 1
                Else
                    upper = middle
                End If
            End While
            If lower > 0 AndAlso _finishes(lower - 1) > position Then Return -1
            Return lower
        End Function

        Friend Function Slice(start As System.Int32, limit As System.Int32) As System.String
            If start < First OrElse limit > Finish OrElse limit < start Then Return Nothing
            Dim a As System.Int32 = Offset(start)
            Dim b As System.Int32 = Offset(limit)
            If a < 0 OrElse b < a Then Return Nothing
            Return _text.Substring(a, b - a)
        End Function
    End Class

    ' A live citation uses the same projection as the detached story. Field
    ' codes, removed revisions and native note tokens have different widths.
    Private Shared Function ReviewLinks(area As Microsoft.Office.Interop.Word.Range, text As System.String) As AutoLinkMap
        Dim native = NativeReviewLinks(area)
        If native Is AutoLinkMap.Empty OrElse native Is AutoLinkMap.Unknown Then Return native
        Try
            Dim map = ThisAddIn.ReadChatNoteProjection(area)
            If Not System.String.Equals(map.Text, text, System.StringComparison.Ordinal) Then Return AutoLinkMap.Unknown
            Dim frame As New ReviewBlock(area.Start, area.End, text, "", map.Starts, map.Finishes)
            Return native.Project(AddressOf frame.Offset)
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("WordAuto.Link projection " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
            Return AutoLinkMap.Unknown
        End Try
    End Function

    Private NotInheritable Class StoryCopy
        Friend Links As AutoLinkMap = AutoLinkMap.Empty
        Friend Body As System.String
        Friend Starts, Finishes As System.Collections.Generic.List(Of System.Int32)
        Friend Finish, Budget As System.Int32
        Friend Language, LanguageXml As System.String
        Friend IndexTerms, DoubleS As System.Boolean
    End Class

    Private NotInheritable Class StoryResult
        Friend ReadOnly Rows As New System.Collections.Generic.List(Of Passage)()
        Friend ReadOnly Local As New System.Collections.Generic.Dictionary(Of AutoSource, System.Collections.Generic.List(Of AutoSuggestion))()
        Friend Finish, Tagged As System.Int32
        Friend Failure As System.Exception
        Friend LanguageWarning As System.String
        Friend Elapsed As System.Int64
    End Class

    ' The XML is optional metadata for mixed-language documents. Never derive
    ' body text or positions from it. Ignore headers, text boxes, deleted runs
    ' and unknown styles. Only attach a tag to an exact, unambiguous match.
    Private Shared Function LanguageHints(xml As System.String, token As System.Threading.CancellationToken) As System.Collections.Generic.Dictionary(Of System.String, System.String)
        Dim tags As New System.Collections.Generic.Dictionary(Of System.String, System.String)(System.StringComparer.Ordinal)
        If System.String.IsNullOrEmpty(xml) Then Return tags
        Const word As System.String = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        Dim settings As New System.Xml.XmlReaderSettings With {.XmlResolver = Nothing, .DtdProcessing = System.Xml.DtdProcessing.Prohibit}
        Using reader As System.Xml.XmlReader = System.Xml.XmlReader.Create(New System.IO.StringReader(xml), settings)
            If Not reader.ReadToFollowing("body", word) Then Return tags
            Using body As System.Xml.XmlReader = reader.ReadSubtree()
                While body.ReadToFollowing("p", word)
                    token.ThrowIfCancellationRequested()
                    Dim doc As New System.Xml.XmlDocument With {.XmlResolver = Nothing, .PreserveWhitespace = True}
                    Using fragment As System.Xml.XmlReader = body.ReadSubtree()
                        doc.Load(fragment)
                    End Using
                    Dim ns As New System.Xml.XmlNamespaceManager(doc.NameTable)
                    ns.AddNamespace("w", word)
                    Dim text As New System.Text.StringBuilder()
                    Dim tag As System.String = Nothing
                    For Each part As System.Xml.XmlNode In doc.SelectNodes("//w:r[not(ancestor::w:txbxContent or ancestor::w:del or ancestor::w:moveFrom)]/w:t", ns)
                        text.Append(part.InnerText)
                        If System.String.IsNullOrWhiteSpace(part.InnerText) Then Continue For
                        Dim lang = part.ParentNode.SelectSingleNode("w:rPr/w:lang/@w:val", ns)
                        Dim code As System.String = ""
                        If lang IsNot Nothing Then
                            Dim value = lang.Value.Split("-"c)(0).ToLowerInvariant()
                            If value.Length = 2 AndAlso value <> "iv" AndAlso value.All(Function(c) c >= "a"c AndAlso c <= "z"c) Then code = value
                        End If
                        If tag Is Nothing Then tag = code
                        If tag <> code Then tag = ""
                    Next
                    If text.Length = 0 Then Continue While
                    Dim key = text.ToString()
                    Dim prior As System.String = Nothing
                    If tags.TryGetValue(key, prior) AndAlso prior <> tag Then tag = ""
                    tags(key) = If(tag, "")
                End While
            End Using
        End Using
        Return tags
    End Function

    ' Executed exclusively on a worker. No closure over a pane, Range, Document,
    ' model state or controls. Revision gaps retain physical Word coordinates.
    Private Shared Function PrepareStory(copy As StoryCopy, token As System.Threading.CancellationToken) As StoryResult
        Dim watch = System.Diagnostics.Stopwatch.StartNew()
        Dim output As New StoryResult With {.Finish = copy.Finish}
        Try
            token.ThrowIfCancellationRequested()
            Dim frame As New ReviewBlock(0, copy.Finish, copy.Body, copy.Language, copy.Starts, copy.Finishes)
            Dim links = copy.Links.Project(AddressOf frame.Offset)
            Dim tags As System.Collections.Generic.Dictionary(Of System.String, System.String) = Nothing
            If frame.Language = "" Then
                Try
                    tags = LanguageHints(copy.LanguageXml, token)
                Catch ex As System.Xml.XmlException
                    output.LanguageWarning = ex.GetType().Name
                End Try
            End If
            Dim stepSize As System.Int32 = System.Math.Min(3000, System.Math.Max(1, copy.Budget \ 2))
            Dim width As System.Int32 = System.Math.Min(copy.Budget, stepSize + System.Math.Min(stepSize \ 6, WordAutoReview.SentenceLimit))
            Dim position As System.Int32 = 0
            While position < frame.Finish
                token.ThrowIfCancellationRequested()
                Dim first, limit As System.Int32
                If Not frame.Bounds(position, first, limit) OrElse first <> position OrElse limit <= first Then
                    Throw New System.IO.InvalidDataException("Invalid paragraph span.")
                End If
                Dim tag As System.String = frame.Language
                If tags IsNot Nothing AndAlso tags.Count > 0 Then
                    Dim paragraph = frame.Slice(first, limit)
                    If paragraph IsNot Nothing Then
                        If Not tags.TryGetValue(paragraph.TrimEnd(Microsoft.VisualBasic.ChrW(13), Microsoft.VisualBasic.ChrW(7)), tag) Then tag = ""
                    End If
                End If
                While position < limit
                    token.ThrowIfCancellationRequested()
                    Dim finish As System.Int32 = frame.SafeEnd(position + System.Math.Min(width, limit - position))
                    Dim following As System.Int32 = frame.SafeEnd(position + System.Math.Min(stepSize, limit - position))
                    Dim value As System.String = frame.Slice(position, finish)
                    If value Is Nothing OrElse following <= position OrElse following > limit OrElse finish > limit Then
                        Throw New System.IO.InvalidDataException("Unverified text boundary.")
                    End If
                    Dim localLinks = If(links.Key = "", AutoLinkMap.Empty, links.Slice(frame.Offset(position), value.Length))
                    Dim sample As New AutoSource(position, finish, value, tag, localLinks)
                    Dim row As New Passage With {.Sample = sample}
                    If Not System.String.IsNullOrWhiteSpace(value.TrimEnd(Microsoft.VisualBasic.ChrW(7))) Then
                        If copy.IndexTerms Then row.Terms()
                        Dim findings = WordAutoReview.LocalPunctuation(sample, copy.DoubleS)
                        If findings.Count > 0 Then output.Local.Add(sample, findings)
                        If tag <> "" Then output.Tagged += 1
                    End If
                    output.Rows.Add(row)
                    position = following
                End While
            End While
        Catch ex As System.OperationCanceledException
            Throw
        Catch ex As System.Exception
            output.Failure = ex
        End Try
        output.Elapsed = watch.ElapsedMilliseconds
        Return output
    End Function

    Private Shared Function StartStory(copy As StoryCopy, token As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of StoryResult)
        Return System.Threading.Tasks.Task.Run(Of StoryResult)(Function() PrepareStory(copy, token), token)
    End Function

    Private _storyJob As System.Threading.Tasks.Task(Of StoryResult)
    Private _storyStop As System.Threading.CancellationTokenSource
    Private _storyStamp As System.UInt32
    Private _storyFailures As System.Int32
    Private _snapshotSignal As System.Boolean
    Private _nextDispatch As System.DateTime
    Private _storyGeneration As System.Int64

    Private Sub CancelWordSnapshot()
        _nextDispatch = System.DateTime.MinValue
        _storyGeneration += 1
        _storyJob = Nothing
        If _storyStop IsNot Nothing Then
            _storyStop.Cancel()
            _storyStop.Dispose()
            _storyStop = Nothing
        End If
        _storyFailures = 0
    End Sub

    ' Office objects stay on the owner thread. Read one whole main story,
    ' including unsaved edits. Neither Selection nor Paragraphs is needed.
    Private Function CopyStory(idleAtCopy As System.Int64) As StoryCopy
        Dim watch = System.Diagnostics.Stopwatch.StartNew()
        Dim source As Microsoft.Office.Interop.Word.Range = Document.Content
        Dim limit As System.Int32 = source.End
        If source.Start <> 0 OrElse limit < 1 Then Throw New System.IO.InvalidDataException("Invalid main story.")
        Dim copy As New StoryCopy With {.Finish = limit, .DoubleS = ThisAddIn._context.INI_DoubleS,
            .IndexTerms = limit > 12000 AndAlso ContentChecks() <> "",
            .Budget = If(ContentChecks() = "", _proof.CaptureBudget, System.Math.Min(_proof.CaptureBudget, _deep.CaptureBudget))}
        Try
            copy.Body = PlainReviewText(source, limit)
        Catch ex As System.Runtime.InteropServices.COMException
            ReviewTrace("Story plain probe unavailable " & ex.HResult.ToString("X8"))
        End Try
        If copy.Body Is Nothing Then
            Dim map = ThisAddIn.ReadChatNoteProjection(source)
            copy.Body = map.Text
            copy.Starts = map.Starts
            copy.Finishes = map.Finishes
        End If
        copy.Links = NativeReviewLinks(source)
        copy.Language = ReadProofingLanguage(source)
        If copy.Language = "" Then
            Try
                copy.LanguageXml = source.WordOpenXML
            Catch ex As System.Runtime.InteropServices.COMException
                ReviewTrace("Story optional language metadata unavailable " & ex.HResult.ToString("X8"))
            End Try
        End If
        If source.Start <> 0 OrElse source.End <> limit Then Throw New System.IO.InvalidDataException("Word story changed during capture.")
        ReviewTrace("Story copied positions=" & limit.ToString() & " mapped=" & (copy.Starts IsNot Nothing).ToString() &
                    " ms=" & watch.ElapsedMilliseconds.ToString() & " idleSeconds=" & _idleSeconds.ToString() & WordPauseTrace(idleAtCopy))
        Return copy
    End Function

    Private Sub InstallStory(result As StoryResult, now As System.DateTime)
        Dim previous As Passage = Nothing
        Dim structural As System.Boolean = _baselineReady AndAlso result.Finish <> _length
        If _baselineReady AndAlso Not structural Then
            For Each row As Passage In result.Rows
                If _blocks.TryGetValue(row.Sample.First, previous) AndAlso previous.LayoutVersion = _layoutVersion AndAlso
                    previous.Sample.Finish <> row.Sample.Finish Then
                    structural = True
                    Exit For
                End If
            Next
        End If
        If structural Then BeginLayoutChange()
        Dim generation As System.Int64 = _storyGeneration
        _length = result.Finish
        Dim requested As System.Int32 = _pendingReviewPosition
        _pendingReviewPosition = -1
        For Each row As Passage In result.Rows
            Dim sample As AutoSource = row.Sample
            Dim priority As System.Boolean = requested >= sample.First AndAlso requested < sample.Finish
            If priority Then requested = -1
            Dim marks As System.Collections.Generic.List(Of AutoSuggestion) = Nothing
            result.Local.TryGetValue(sample, marks)
            AcceptPassage(sample, Nothing, priority, False, sample.Finish, row, marks)
            If generation <> _storyGeneration OrElse _closing OrElse Not _accepted Then Return
        Next
        _baselineReady = True
        _restAt = _length
        FinishSweep()
        _inputStamp = _storyStamp
        _lastSweepInput = _storyStamp
        _sweepAfter = NextSweep(now)
        _probeAfter = If(_snapshotSignal, System.DateTime.MinValue, now.AddSeconds(10))
        _viewportProbe = -1
        _nextWordWork = System.DateTime.MinValue
        _storyFailures = 0
        If result.LanguageWarning IsNot Nothing Then ReviewTrace("Story language metadata " & result.LanguageWarning)
        ReviewTrace("Story ready passages=" & result.Rows.Count.ToString() & " tagged=" & result.Tagged.ToString() &
                    " workerMs=" & result.Elapsed.ToString() & " changedDuringRead=" & _snapshotSignal.ToString())
    End Sub

    ' The two lanes already run asynchronously. Drain completed requests
    ' without touching live citations and dispatch from the immutable copy.
    Private Sub ContinueStory(now As System.DateTime)
        _detachedDispatch = True
        Try
            For Each runner As Lane In {_proof, _deep}
                If runner.Pending IsNot Nothing AndAlso runner.Pending.IsCompleted AndAlso
                    (runner.Validation Is Nothing OrElse runner.Validation.Count = 0) Then Collect(runner, now)
            Next
            PrepareComparisons()
            StartReview(_proof, now, _storyStamp)
            StartReview(_deep, now, _storyStamp)
            ReviewStatus(now)
        Finally
            _detachedDispatch = False
        End Try
    End Sub

    ' A pause in typing is never permission to touch an unrelated control.
    ' Check the real owner again after any operation that can pump messages.
    Private Function MayReadSnapshot(allowQuietChat As System.Boolean) As System.Boolean
        If WordTypingPauseActive() OrElse Globals.ThisAddIn.AutoDocumentBusy() OrElse WaitingInput() OrElse
            System.Windows.Forms.Control.MouseButtons <> System.Windows.Forms.MouseButtons.None Then Return False
        If EditorOwnsInput() OrElse ReviewOwnsInput() Then Return True
        If Not allowQuietChat OrElse Not OwnsForegroundInput() OrElse Not Globals.ThisAddIn.FocusedReviewChat(Document) Then Return False
        Dim stamp As System.UInt32
        Return IdleMilliseconds(stamp) >= 2000L
    End Function

    ' This phase precedes live selection checks. Timer ticks merely
    ' pick up a finished batch, never enumerate the story one passage per tick.
    Private Sub PollWordSnapshot(now As System.DateTime, deferLive As System.Boolean, ByRef handled As System.Boolean)
        Dim needStory As System.Boolean = Not _baselineReady OrElse _restAt < _length OrElse _sweepAfter = System.DateTime.MinValue
        Dim followUp As System.Boolean = _commentsPending OrElse _contextInProgress
        Dim held As System.Boolean = deferLive OrElse _selectionHeld OrElse GetForegroundWindow() <> GetAncestor(_hwnd, 2UI)
        If Not needStory AndAlso _storyJob Is Nothing AndAlso Not followUp AndAlso Not held Then Return
        _inTick = True
        Try
            If Not _clock.Enabled OrElse _closing OrElse Not _accepted OrElse _configuring Then
                handled = True
                Return
            End If
            If ModelStamp() <> _modelStamp OrElse (_proof.Model IsNot Nothing AndAlso
                _proof.Model.Context.INI_TextAnalyzeMaxSourceChars <> ThisAddIn._context.INI_TextAnalyzeMaxSourceChars) Then
                CancelWordSnapshot()
                _on.Checked = False
                _status.Text = "Model changed. Turn on again."
                handled = True
                Return
            End If
            Dim initial As System.Boolean = Not _baselineReady AndAlso _storyJob Is Nothing AndAlso needStory
            Dim allowQuietChat As System.Boolean = initial OrElse followUp
            If _storyJob Is Nothing AndAlso needStory Then
                handled = True
                If _storyFailures >= 3 OrElse Not MayReadSnapshot(allowQuietChat) OrElse Not IsTarget() OrElse
                    (Not _behindChat AndAlso Not ReviewHostVisible()) OrElse Not MayReadSnapshot(allowQuietChat) Then Return
                Dim idleAtCopy As System.Int64 = -1L
                If WordTypingPauseActive(idleAtCopy, _storyStamp) OrElse idleAtCopy < 0 Then Return
                _snapshotSignal = False
                _reviewInterrupted = False
                Dim generation As System.Int64 = _storyGeneration
                Dim copy = CopyStory(idleAtCopy)
                If generation <> _storyGeneration OrElse _closing OrElse Not _accepted OrElse Not _clock.Enabled Then Return
                _storyStop = New System.Threading.CancellationTokenSource()
                _storyJob = StartStory(copy, _storyStop.Token)
                If Not HasProgressCaption() Then _status.Text = "Preparing document…"
                If Not _scannedNotes AndAlso ContentChecks() <> "" Then
                    _commentsPending = True
                    ' Collect a first bounded batch alongside the worker. In a
                    ' document without comments both lanes can start even if
                    ' the user moves into Chat before publication.
                    If MayReadSnapshot(allowQuietChat) Then
                        _reviewInterrupted = False
                        ReadSnapshotComments(now)
                    End If
                End If
                Return
            End If
            If _storyJob IsNot Nothing Then
                handled = True
                If Not _storyJob.IsCompleted Then Return
                ' Rebinding an existing pinned finding requires its live range.
                If (_anchors.Count > 0 OrElse _displaced.Count > 0) AndAlso
                    (deferLive OrElse Not MayReadSnapshot(False) OrElse Not IsTarget() OrElse Not MayReadSnapshot(False)) Then Return
                Dim finished = _storyJob
                _storyJob = Nothing
                _storyStop.Dispose()
                _storyStop = Nothing
                If finished.IsCanceled Then Return
                Dim result = finished.GetAwaiter().GetResult()
                If result.Failure IsNot Nothing Then Throw result.Failure
                ' If new editor input and a Word notification both arrived
                ' during preparation, capture the latest text after the pause
                ' instead of submitting a superseded first draft.
                If _idleSeconds > 0 AndAlso _snapshotSignal AndAlso EditorOwnsInput() Then
                    Dim latest As New LastInput With {.Size = 8UI}
                    If Not GetLastInputInfo(latest) OrElse latest.Stamp <> _storyStamp Then
                        _sweepAfter = System.DateTime.MinValue
                        ReviewTrace("Refreshing snapshot after input during preparation")
                        Return
                    End If
                End If
                InstallStory(result, now)
                If _closing OrElse Not _accepted OrElse Not _clock.Enabled OrElse _restAt < _length Then Return
            End If
            If (followUp OrElse _commentsPending) AndAlso MayReadSnapshot(allowQuietChat) AndAlso
                IsTarget() AndAlso MayReadSnapshot(allowQuietChat) Then
                _reviewInterrupted = False
                ReadSnapshotComments(now)
                If _closing OrElse Not _accepted OrElse Not _clock.Enabled Then Return
            End If
            If handled OrElse ((held OrElse followUp) AndAlso now >= _nextDispatch) Then
                _nextDispatch = now.AddSeconds(1)
                ContinueStory(now)
            End If
        Catch ex As System.Exception
            handled = True
            _storyFailures += 1
            _retryAt = now.AddSeconds(System.Math.Min(8, _storyFailures * 2))
            ReviewTrace("Story processing failed attempt=" & _storyFailures.ToString() & " " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
            If _storyFailures >= 3 Then
                _manualScan = False
                _status.Text = "Cannot verify document text. Use Review all to retry."
            Else
                _status.Text = "Document changed or busy. Retrying…"
            End If
        Finally
            _inTick = False
        End Try
    End Sub
End Class
