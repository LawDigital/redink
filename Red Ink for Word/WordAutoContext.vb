' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' File: WordAutoContext.vb
' Purpose: Hold Word annotations and temporary per-user finding history.
' Architecture: Read Word on its UI thread and persist protected copies on a serial worker.
Option Strict On
Option Explicit On
Option Infer On

Partial Public Class frmAIChat
    Friend Shared Function AutoHistoryKey(path As System.String) As System.String
        Return ChatStorageKey(path).Substring(5)
    End Function

    Friend Shared ReadOnly Property AutoHistoryDays As System.Int32
        Get
            Return RetentionDays
        End Get
    End Property
End Class

' Only immutable copies of these fields cross the worker boundary.
' No Office objects, paragraph bodies, comment texts or raw paths are stored.
Friend NotInheritable Class WordHintStore
    Friend NotInheritable Class Card
        Public Created As System.Int64
        Public Criteria As System.String
        Public First As System.Int32
        Public Fingerprint As System.String
        Public Second As System.Int32 = -1
        Public OtherFingerprint As System.String
        Public Quote As System.String
        Public Evidence As System.String
        Public Kind As System.String
        Public Message As System.String
        Public Reason As System.String
        Public Replacement As System.String
        Public LocalMark As System.Boolean
        Public Direct As System.Boolean
        Public Deep As System.Boolean
        Public Offset As System.Int32
    End Class

    Private Const MaxBytes As System.Int32 = 4194304
    Private Shared ReadOnly Gate As New System.Object()
    Private Shared _tail As System.Threading.Tasks.Task = System.Threading.Tasks.Task.CompletedTask

    Private Shared Function Folder() As System.String
        Dim root = System.Environment.GetFolderPath(System.Environment.SpecialFolder.ApplicationData)
        If System.String.IsNullOrEmpty(root) Then Throw New System.IO.DirectoryNotFoundException()
        Return System.IO.Path.Combine(root, "redink", "redink-word-auto")
    End Function

    Private Shared Function Filename(key As System.String) As System.String
        If Not System.Text.RegularExpressions.Regex.IsMatch(key, "\A[0-9A-F]{64}\z") Then Throw New System.ArgumentException()
        Return System.IO.Path.Combine(Folder(), key & ".hints")
    End Function

    Private Shared Function Entropy(key As System.String) As System.Byte()
        Return System.Text.Encoding.UTF8.GetBytes("RedInk.WordAuto.1." & key)
    End Function

    Friend Shared Function Fresh(ticks As System.Int64, now As System.DateTime, days As System.Int32) As System.Boolean
        Return ticks > 0 AndAlso ticks <= now.Ticks AndAlso (now.Ticks - ticks) \ System.TimeSpan.TicksPerDay < days
    End Function

    Private Shared Sub LogFailure(operation As System.String, ex As System.Exception)
        System.Diagnostics.Trace.WriteLine("InkyAuto.History." & operation & " " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
    End Sub

    Private Shared Function ReadCards(key As System.String, days As System.Int32) As Card()
        Try
            Dim path As System.String = Filename(key)
            Dim info As New System.IO.FileInfo(path)
            If Not info.Exists Then Return New Card() {}
            Dim now = System.DateTime.UtcNow
            If info.Length > MaxBytes OrElse Not Fresh(info.LastWriteTimeUtc.Ticks, now, days) Then
                info.Delete()
                Return New Card() {}
            End If
            Dim plain = System.Security.Cryptography.ProtectedData.Unprotect(System.IO.File.ReadAllBytes(path), Entropy(key),
                System.Security.Cryptography.DataProtectionScope.CurrentUser)
            Dim cards = Newtonsoft.Json.JsonConvert.DeserializeObject(Of Card())(System.Text.Encoding.UTF8.GetString(plain),
                New Newtonsoft.Json.JsonSerializerSettings With {.MaxDepth = 6, .TypeNameHandling = Newtonsoft.Json.TypeNameHandling.None})
            Return cards.Where(Function(c) c IsNot Nothing AndAlso Fresh(c.Created, now, days)).ToArray()
        Catch ex As System.Exception
            LogFailure("Read", ex)
            Return New Card() {}
        End Try
    End Function

    Private Shared Function WriteCards(key As System.String, cards As Card(), days As System.Int32) As System.Boolean
        Dim temp As System.String = Nothing
        Try
            Dim path As System.String = Filename(key)
            Dim now = System.DateTime.UtcNow
            Dim current = cards.Where(Function(c) Fresh(c.Created, now, days)).OrderByDescending(Function(c) c.Created).ToArray()
            If current.Length = 0 Then
                ' File.Exists may report false on denied access. Ask the file
                ' system to delete this exact archive and observe the result.
                Try
                    System.IO.File.Delete(path)
                Catch ex As System.IO.DirectoryNotFoundException
                    ' There is no archive if its parent directory is absent.
                End Try
                Return True
            End If
            Dim plain = System.Text.Encoding.UTF8.GetBytes(Newtonsoft.Json.JsonConvert.SerializeObject(current))
            Dim data = System.Security.Cryptography.ProtectedData.Protect(plain, Entropy(key),
                System.Security.Cryptography.DataProtectionScope.CurrentUser)
            If data.Length > MaxBytes Then Throw New System.IO.InvalidDataException()
            System.IO.Directory.CreateDirectory(Folder())
            temp = path & "." & System.Guid.NewGuid().ToString("N") & ".tmp"
            System.IO.File.WriteAllBytes(temp, data)
            ' Reopening alone must never renew retention.
            System.IO.File.SetLastWriteTimeUtc(temp, New System.DateTime(current(0).Created, System.DateTimeKind.Utc))
            If System.IO.File.Exists(path) Then
                System.IO.File.Replace(temp, path, Nothing)
            Else
                System.IO.File.Move(temp, path)
            End If
            Return True
        Catch ex As System.Exception
            LogFailure("Write", ex)
            Return False
        Finally
            Try
                If temp IsNot Nothing AndAlso System.IO.File.Exists(temp) Then System.IO.File.Delete(temp)
            Catch ex As System.Exception
                LogFailure("Temp", ex)
            End Try
        End Try
    End Function

    Private Shared Sub Purge(days As System.Int32)
        Try
            Dim dir As New System.IO.DirectoryInfo(Folder())
            If Not dir.Exists Then Return
            Dim now = System.DateTime.UtcNow
            Dim count As System.Int32 = 0
            For Each info As System.IO.FileInfo In dir.GetFiles().OrderByDescending(Function(f) f.LastWriteTimeUtc)
                Try
                    If System.Text.RegularExpressions.Regex.IsMatch(info.Name, "\A[0-9A-F]{64}\.hints\z") Then
                        count += 1
                        If count > 64 OrElse Not Fresh(info.LastWriteTimeUtc.Ticks, now, days) Then info.Delete()
                    ElseIf System.Text.RegularExpressions.Regex.IsMatch(info.Name, "\A[0-9A-F]{64}\.hints\.[0-9a-f]{32}\.tmp\z") AndAlso
                        info.LastWriteTimeUtc < now.AddHours(-1) Then
                        info.Delete()
                    End If
                Catch ex As System.Exception
                    LogFailure("Expire", ex)
                End Try
            Next
        Catch ex As System.Exception
            LogFailure("Cleanup", ex)
        End Try
    End Sub

    ' Serialize close/reopen operations without blocking Word or its COM thread.
    Friend Shared Function Load(key As System.String, days As System.Int32) As System.Threading.Tasks.Task(Of Card())
        SyncLock Gate
            Dim work = _tail.ContinueWith(Function(previous) ReadCards(key, days), System.Threading.Tasks.TaskScheduler.Default)
            _tail = work
            Return work
        End SyncLock
    End Function

    Friend Shared Function Save(key As System.String, cards As Card(), days As System.Int32) As System.Threading.Tasks.Task(Of System.Boolean)
        SyncLock Gate
            Dim work = _tail.ContinueWith(Function(previous) WriteCards(key, cards, days), System.Threading.Tasks.TaskScheduler.Default)
            _tail = work
            Return work
        End SyncLock
    End Function

    Friend Shared Sub Cleanup(days As System.Int32)
        SyncLock Gate
            _tail = _tail.ContinueWith(Sub(previous) Purge(days), System.Threading.Tasks.TaskScheduler.Default)
        End SyncLock
    End Sub
End Class

Partial Friend NotInheritable Class WordAutoPane
    Private _historyKey As System.String
    Private _historyPath As System.String
    Private _historyProbe As System.DateTime
    Private _historyNext As System.DateTime
    Private _historyDelete As System.Threading.Tasks.Task(Of System.Boolean)
    Private _historyLoad As System.Threading.Tasks.Task(Of WordHintStore.Card())
    Private _waitingCards As New System.Collections.Generic.Queue(Of WordHintStore.Card)()
    Private _historyLast As System.String
    Private _lastFindings As AutoSuggestion() = New AutoSuggestion() {}
    Private _lastSources As AutoSource() = New AutoSource() {}
    Private _lastWaiting As System.Int32 = -1
    Private _lastComments As System.Int64 = -1
    Private _historyLoaded As System.Boolean

    Private Shared Function Fingerprint(source As AutoSource) As System.String
        Return frmAIChat.AutoHistoryKey(source.Finish.ToString(System.Globalization.CultureInfo.InvariantCulture) &
            Microsoft.VisualBasic.vbNullChar & PassageKey(source.Text, source.ProofingLanguage))
    End Function

    Private Function HistoryCriteria(deep As System.Boolean) As System.String
        Dim criteria As System.String = _modelStamp
        If deep Then
            Dim sep As System.String = Microsoft.VisualBasic.vbNullChar
            criteria &= sep & _rest.Checked.ToString() & sep & ContentChecks() & sep & _goal.Text & sep & _guidance.Text & sep & CommentStamp()
        End If
        Return frmAIChat.AutoHistoryKey(criteria)
    End Function

    Private Sub ClearHostEntries(syncWindows As System.Boolean)
        ' A pending read must not restore removed hints. The existing ordered
        ' writer deletes the file for this key after all earlier saves finish.
        _historyDelete = Nothing
        _historyLoad = Nothing
        _waitingCards.Clear()
        _lastFindings = New AutoSuggestion() {}
        _lastSources = New AutoSource() {}
        _lastWaiting = -1
        _historyLast = Nothing
        _historyLoaded = False
        _historyKey = ""
        _historyPath = Nothing
        Try
            If Not System.String.IsNullOrEmpty(Document.Path) Then
                _historyPath = Document.FullName
                _historyKey = frmAIChat.AutoHistoryKey(_historyPath)
                _historyLoaded = True
                _historyDelete = WordHintStore.Save(_historyKey, New WordHintStore.Card() {}, frmAIChat.AutoHistoryDays)
            End If
        Catch ex As System.Exception
            ShowArchiveFailure()
            ReviewTrace("History clear failed " & ex.GetType().Name)
        End Try
        If syncWindows Then Globals.ThisAddIn.ClearOtherReviewWindows(Me)
    End Sub

    Private Sub ShowArchiveFailure()
        _clearRetry = True
        _notice = "Hints cleared here · stored hints could not be deleted. Use the trash button to retry."
        RequestCardRefresh()
    End Sub

    Private Sub StartHistory(now As System.DateTime)
        If now < _historyProbe Then Return
        _historyProbe = now.AddSeconds(3)
        Dim path = If(System.String.IsNullOrEmpty(Document.Path), "", Document.FullName)
        If System.String.Equals(path, _historyPath, System.StringComparison.Ordinal) Then Return
        _historyDelete = Nothing
        _clearRetry = False
        _historyPath = path
        _historyKey = If(path.Length = 0, "", frmAIChat.AutoHistoryKey(path))
        _historyLoaded = False
        _historyLast = Nothing
        _lastWaiting = -1
        _waitingCards.Clear()
        _historyLoad = Nothing
        If _historyKey <> "" Then
            If _manualScan Then
                _historyLoaded = True
            Else
                _historyLoad = WordHintStore.Load(_historyKey, frmAIChat.AutoHistoryDays)
            End If
        End If
    End Sub

    Private Function RestoreCard(c As WordHintStore.Card) As System.Boolean
        If Not WordHintStore.Fresh(c.Created, System.DateTime.UtcNow, frmAIChat.AutoHistoryDays) OrElse
            c.First < 0 OrElse c.First >= _length OrElse c.Second >= _length OrElse
            System.String.IsNullOrEmpty(c.Quote) OrElse System.String.IsNullOrEmpty(c.Kind) OrElse c.Replacement Is Nothing Then Return True
        If c.Deep AndAlso _commentsPending Then Return False
        If c.Criteria <> HistoryCriteria(c.Deep) OrElse (c.Deep AndAlso (ContentChecks() = "" OrElse _commentsIncomplete OrElse _commentContextLimited)) Then Return True
        Dim first As Passage = Nothing, other As Passage = Nothing
        If Not _blocks.TryGetValue(c.First, first) OrElse (c.Second >= 0 AndAlso Not _blocks.TryGetValue(c.Second, other)) Then
            Return _rest.Checked AndAlso _restAt >= _length
        End If
        If Not InReviewScope(first.Sample) OrElse (other IsNot Nothing AndAlso Not InReviewScope(other.Sample)) Then Return False
        If Fingerprint(first.Sample) <> c.Fingerprint OrElse c.Offset < 0 OrElse c.Offset > first.Sample.Text.Length - c.Quote.Length OrElse
            System.String.CompareOrdinal(first.Sample.Text, c.Offset, c.Quote, 0, c.Quote.Length) <> 0 Then Return True
        If other IsNot Nothing AndAlso (Fingerprint(other.Sample) <> c.OtherFingerprint OrElse System.String.IsNullOrEmpty(c.Evidence) OrElse
            WordAutoReview.Locate(other.Sample.Text, c.Evidence) < 0) Then Return True
        If (other Is Nothing AndAlso (c.Kind = "contradiction" OrElse Not System.String.IsNullOrEmpty(c.Evidence))) OrElse
            Not SameSource(first.Sample) OrElse (other IsNot Nothing AndAlso Not SameSource(other.Sample)) Then Return True
        Dim h As New AutoSuggestion With {.Source = first.Sample, .Other = If(other Is Nothing, Nothing, other.Sample),
            .Kind = c.Kind, .Message = c.Message, .Reason = c.Reason, .Replacement = c.Replacement, .Quote = c.Quote,
            .Offset = c.Offset, .LocalMark = c.LocalMark, .Deep = c.Deep, .Evidence = c.Evidence, .Direct = c.Direct, .CreatedUtc = c.Created}
        OfferHint(h)
        ConsolidateEdits(first.Sample)
        Return True
    End Function

    Private Sub RestoreHistory(now As System.DateTime)
        StartHistory(now)
        If _historyDelete IsNot Nothing AndAlso _historyDelete.IsCompleted Then
            Dim deletion = _historyDelete
            _historyDelete = Nothing
            If Not deletion.GetAwaiter().GetResult() Then
                ShowArchiveFailure()
                ReviewTrace("History clear failed")
            End If
        End If
        If _historyLoad IsNot Nothing AndAlso _historyLoad.IsCompleted Then
            Dim cards = _historyLoad.GetAwaiter().GetResult()
            _historyLoad = Nothing
            _waitingCards = New System.Collections.Generic.Queue(Of WordHintStore.Card)(cards)
            _historyLoaded = True
            ReviewTrace("History candidates=" & cards.Length.ToString())
        End If
        If _waitingCards.Count = 0 OrElse WaitingInput() OrElse Not _baselineReady Then Return
        Dim watch = System.Diagnostics.Stopwatch.StartNew()
        For i As System.Int32 = 1 To System.Math.Min(4, _waitingCards.Count)
            Dim c = _waitingCards.Peek()
            If Not RestoreCard(c) Then _waitingCards.Enqueue(c)
            _waitingCards.Dequeue()
            If watch.ElapsedMilliseconds >= 6 OrElse WaitingInput() OrElse _closing Then Exit For
        Next
    End Sub

    Friend Sub PrepareHistoryClose()
        Try
            ' Save As may have happened since the last timer tick. Never write
            ' the new document's findings back to its former key.
            If System.String.IsNullOrEmpty(Document.Path) Then Return
            Dim path = Document.FullName
            If Not System.String.Equals(path, _historyPath, System.StringComparison.Ordinal) Then
                _historyPath = path
                _historyKey = frmAIChat.AutoHistoryKey(path)
                _waitingCards.Clear()
                _historyLoad = Nothing
                _historyLast = Nothing
                _historyLoaded = _hints.Count > 0
            End If
            StoreWordHints(True)
        Catch ex As System.Exception
            ReviewTrace("History close deferred " & ex.GetType().Name)
        End Try
    End Sub

    Private Sub StoreWordHints(flush As System.Boolean)
        If _manualScan AndAlso Not flush Then Return
        If Not _historyLoaded OrElse System.String.IsNullOrEmpty(_historyKey) Then Return
        Dim now As System.DateTime = System.DateTime.UtcNow
        If Not flush AndAlso now < _historyNext Then Return
        _historyNext = now.AddSeconds(5)
        If Not flush AndAlso _lastWaiting = _waitingCards.Count AndAlso _lastComments = _commentVersion AndAlso
            _lastFindings.SequenceEqual(_hints) AndAlso _lastSources.SequenceEqual(_hints.Select(Function(h) h.Source)) Then Return
        Try
            Dim proof As System.String = HistoryCriteria(False)
            Dim deep As System.String = HistoryCriteria(True)
            Dim cards As New System.Collections.Generic.List(Of WordHintStore.Card)(_waitingCards)
            For Each h As AutoSuggestion In _hints
                If Not Live(h.Source) OrElse (h.Other IsNot Nothing AndAlso Not Live(h.Other)) Then Continue For
                If h.Deep AndAlso (_commentsPending OrElse _commentsIncomplete OrElse _commentContextLimited) Then Continue For
                cards.Add(New WordHintStore.Card With {.Created = h.CreatedUtc, .Criteria = If(h.Deep, deep, proof),
                    .First = h.Source.First, .Fingerprint = Fingerprint(h.Source), .Second = If(h.Other Is Nothing, -1, h.Other.First),
                    .OtherFingerprint = If(h.Other Is Nothing, "", Fingerprint(h.Other)), .Quote = h.Quote, .Kind = h.Kind,
                    .Evidence = h.Evidence, .Replacement = h.Replacement, .Reason = h.Reason, .Message = h.Message,
                    .LocalMark = h.LocalMark, .Direct = h.Direct, .Deep = h.Deep, .Offset = h.Offset})
            Next
            Dim signature = frmAIChat.AutoHistoryKey(Newtonsoft.Json.JsonConvert.SerializeObject(cards))
            _lastFindings = _hints.ToArray()
            _lastSources = _hints.Select(Function(h) h.Source).ToArray()
            _lastWaiting = _waitingCards.Count
            _lastComments = _commentVersion
            If _historyLast = signature Then Return
            WordHintStore.Save(_historyKey, cards.ToArray(), frmAIChat.AutoHistoryDays)
            _historyLast = signature
        Catch ex As System.Exception
            ReviewTrace("History snapshot skipped " & ex.GetType().Name)
        End Try
    End Sub

    Private NotInheritable Class ThreadNote
        Friend First As System.Int32
        Friend Finish As System.Int32
        Friend Body As System.String
        Friend Resolved As System.Boolean
        Friend ReadOnly Replies As New System.Collections.Generic.List(Of System.String)()

        Friend Function Touches(sample As AutoSource) As System.Boolean
            Return First < sample.Finish AndAlso System.Math.Max(Finish, First + 1) > sample.First
        End Function

        Friend Function Key() As System.String
            Return Newtonsoft.Json.JsonConvert.SerializeObject(New With {
                .position = First, .stopAt = Finish, .closed = Resolved, .text = Body, .answers = Replies})
        End Function
    End Class

    Private _notes As New System.Collections.Generic.List(Of ThreadNote)()
    Private _nextNotes As System.Collections.Generic.List(Of ThreadNote)
    Private _nextComment As System.Int32
    Private _commentCount As System.Int32
    Private _nextPoll As System.DateTime
    Private _scannedNotes As System.Boolean
    Private _noteFailure As System.Boolean

    Private Function CommentStamp() As System.String
        Return frmAIChat.AutoHistoryKey(System.String.Join(Microsoft.VisualBasic.vbNullChar, _notes.Select(Function(n) n.Key())))
    End Function

    Private Sub ResetWordContext()
        _historyDelete = Nothing
        _clearRetry = False
        _historyKey = Nothing
        _historyPath = Nothing
        _historyLast = Nothing
        _lastFindings = New AutoSuggestion() {}
        _lastSources = New AutoSource() {}
        _lastWaiting = -1
        _historyProbe = System.DateTime.MinValue
        _historyNext = System.DateTime.MinValue
        _historyLoad = Nothing
        _waitingCards.Clear()
        _historyLoaded = False
        _notes.Clear()
        _nextNotes = Nothing
        _nextPoll = System.DateTime.MinValue
        _scannedNotes = False
        _commentsPending = False
        _commentsIncomplete = False
        _commentContextLimited = False
        _commentVersion = 0
    End Sub

    Private Sub ShiftCommentAnchors(first As System.Int32, finish As System.Int32, delta As System.Int32)
        For Each group In {_notes, _nextNotes}
            If group Is Nothing Then Continue For
            For Each note As ThreadNote In group
                If note.First >= finish Then note.First += delta
                If note.Finish > finish Then note.Finish += delta
                If note.First < finish AndAlso note.Finish > first Then _nextPoll = System.DateTime.MinValue
            Next
        Next
    End Sub

    Private Sub AddCommentContext(samples As AutoSource(), ByRef data As Newtonsoft.Json.Linq.JArray)
        If _notes.Count = 0 Then Return
        Dim room As System.Int32 = 10000
        data = New Newtonsoft.Json.Linq.JArray()
        For Each note As ThreadNote In _notes.OrderBy(Function(n) n.Resolved)
            If Not _rest.Checked AndAlso (note.First < _localStart OrElse note.Finish > _localEnd) Then Continue For
            Dim ids = System.Linq.Enumerable.Range(0, samples.Length).Where(Function(i) note.Touches(samples(i))).ToArray()
            If ids.Length = 0 Then Continue For
            Dim size As System.Int32 = note.Body.Length + note.Replies.Sum(Function(t) t.Length)
            If size > room OrElse data.Count >= 100 Then
                _commentsIncomplete = True
                ReviewTrace("Comment context limited, supplied=" & data.Count.ToString())
                Continue For
            End If
            room -= size
            data.Add(Newtonsoft.Json.Linq.JObject.FromObject(New With {
                .passageIds = ids, .resolved = note.Resolved, .text = note.Body, .replies = note.Replies.ToArray()}))
        Next
    End Sub

    Private Sub CompleteNotes(now As System.DateTime)
        If _scannedNotes OrElse _deferredComments Then
            Dim current As New System.Collections.Generic.HashSet(Of System.String)(_notes.Select(Function(n) n.Key()), System.StringComparer.Ordinal)
            Dim incoming As New System.Collections.Generic.HashSet(Of System.String)(_nextNotes.Select(Function(n) n.Key()), System.StringComparer.Ordinal)
            If Not current.SetEquals(incoming) Then
                Dim changed = _notes.Where(Function(n) Not incoming.Contains(n.Key())).Concat(
                    _nextNotes.Where(Function(n) Not current.Contains(n.Key()))).ToArray()
                ' The first complete comment context can affect remote claims
                ' as well as the marked passages. Replace the body-only run
                ' without losing proofreading or reusing an out-of-date answer.
                If _deferredComments Then
                    _deep.ClearRequest()
                    _deep.InvalidSample = Nothing
                    _deep.Failures = 0
                    _deep.NextRun = System.DateTime.MinValue
                    _deep.Notice = ""
                    _wholeRevision = -1
                    _lastWhole = System.DateTime.MinValue
                    ReviewTrace("Comment context ready, scheduling full content review")
                End If
                RequestWholeReview()
                _commentContextLimited = False
                _commentVersion += 1
                _changeRevision += 1
                _comparisons = Nothing
                Dim invalid As New System.Collections.Generic.HashSet(Of AutoSource)()
                For Each p As Passage In _blocks.Values
                    If Not _deferredComments AndAlso Not changed.Any(Function(n) n.Touches(p.Sample)) Then Continue For
                    p.BeforeEdit = Nothing
                    p.MeaningRetained = False
                    p.Claim = Nothing
                    p.ContentRepair = False
                    p.ContentBatchLimit = System.Int32.MaxValue
                    p.ContentDone = False
                    p.ContentSkipped = False
                    p.ComparedSource = Nothing
                    invalid.Add(p.Sample)
                Next
                For Each h As AutoSuggestion In _hints.Concat(_suppressed)
                    If h.Deep AndAlso invalid.Contains(h.Other) AndAlso Live(h.Source) Then _blocks(h.Source.First).ContentDone = False
                Next
                _suppressed.RemoveAll(Function(h) h.Deep AndAlso (invalid.Contains(h.Source) OrElse invalid.Contains(h.Other)))
                If _hints.RemoveAll(Function(h) h.Deep AndAlso (invalid.Contains(h.Source) OrElse invalid.Contains(h.Other))) > 0 Then RequestCardRefresh()
                ReviewTrace("Comments changed, affected passages=" & invalid.Count.ToString())
            End If
        End If
        _notes = _nextNotes
        _nextNotes = Nothing
        _scannedNotes = True
        _commentWaitUntil = System.DateTime.MinValue
        _deferredComments = False
        _commentsPending = False
        _commentsIncomplete = _noteFailure
        _nextPoll = now.AddSeconds(12)
    End Sub

    Private Sub ReadThread(comment As Microsoft.Office.Interop.Word.Comment)
        Dim parent As Microsoft.Office.Interop.Word.Comment = comment.Ancestor
        If parent IsNot Nothing AndAlso Not ThisAddIn.SameCommandComment(parent, comment) Then Return
        Dim area = comment.Scope
        If _reviewInterrupted OrElse area Is Nothing OrElse area.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory Then Return
        Dim note As New ThreadNote With {.First = area.Start, .Finish = area.End, .Body = ThisAddIn.GetChatVisibleText(comment.Range)}
        If _reviewInterrupted Then Return
        _nextNotes.Add(note)
        Try
            note.Resolved = CBool(Microsoft.VisualBasic.Interaction.CallByName(comment, "Done", Microsoft.VisualBasic.CallType.Get))
        Catch ex As System.Exception
            ReviewTrace("Comment resolution unavailable " & ex.GetType().Name)
            _noteFailure = True
        End Try
        Dim replies As Microsoft.Office.Interop.Word.Comments = comment.Replies
        Dim count = replies.Count
        If count > 16 Then
            _noteFailure = True
            ReviewTrace("Comment reply limit")
        End If
        For index As System.Int32 = 1 To System.Math.Min(count, 16)
            If _reviewInterrupted Then Return
            Dim answer = replies(index)
            If ThisAddIn.SameCommandComment(answer, comment) OrElse Not ThisAddIn.SameCommandComment(answer.Ancestor, comment) Then Continue For
            note.Replies.Add(ThisAddIn.GetChatVisibleText(answer.Range))
        Next
    End Sub

    ' Each step reads one thread. Never enumerate COM Replies, send
    ' an author name or put a comment into editable body text.
    Private Sub PollWordComments(now As System.DateTime)
        If ContentChecks() = "" OrElse now < _nextPoll Then Return
        Dim comments As Microsoft.Office.Interop.Word.Comments = Document.Comments
        Dim count = comments.Count
        If _nextNotes Is Nothing OrElse count <> _commentCount Then
            _nextNotes = New System.Collections.Generic.List(Of ThreadNote)()
            _nextComment = 1
            _commentCount = count
            _commentsPending = Not _scannedNotes
            _noteFailure = False
        End If
        ' There is no partial thread to discard for an empty collection.
        If _reviewInterrupted AndAlso _commentCount > 0 Then Return
        If _nextComment <= _commentCount Then
            Dim previousCount = _nextNotes.Count
            Dim previousFailure = _noteFailure
            Try
                ReadThread(comments(_nextComment))
            Catch ex As System.Exception
                _noteFailure = True
                ReviewTrace("Comment unavailable " & ex.GetType().Name)
            End Try
            ' Word can deliver a selection event between two replies. Keep the
            ' cursor on this thread and discard only its partial snapshot.
            If _reviewInterrupted Then
                If _nextNotes IsNot Nothing AndAlso _nextNotes.Count > previousCount Then _nextNotes.RemoveAt(previousCount)
                _noteFailure = previousFailure
                Return
            End If
            _nextComment += 1
        End If
        If _nextComment > _commentCount Then CompleteNotes(now)
    End Sub

    ' Comments inform content review. Resolving old hint anchors is separate
    ' and runs only in the live, input-safe review path.
    Private Sub ReadSnapshotComments(now As System.DateTime)
        Try
            Dim watch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
            For stepIndex As System.Int32 = 1 To 8
                PollWordComments(now)
                If _reviewInterrupted Then Return
                If _nextNotes Is Nothing OrElse watch.ElapsedMilliseconds >= 5 OrElse WaitingInput() OrElse _closing Then Exit For
            Next
        Catch ex As System.Exception
            If Not _scannedNotes Then _deferredComments = True
            _commentsPending = False
            _commentsIncomplete = True
            _nextNotes = Nothing
            _nextPoll = now.AddSeconds(12)
            ReviewTrace("Comment collection unavailable " & ex.GetType().Name)
        End Try
        _contextInProgress = _nextNotes IsNot Nothing AndAlso ContentChecks() <> ""
    End Sub

    Private Sub ReadWordContext(now As System.DateTime)
        ReadSnapshotComments(now)
        If _reviewInterrupted Then Return
        Try
            RestoreHistory(now)
        Catch ex As System.Exception
            ReviewTrace("History restore deferred " & ex.GetType().Name)
        End Try
    End Sub
End Class

Partial Public Class ThisAddIn
    Friend Sub ClearOtherReviewWindows(origin As WordAutoPane)
        For Each view As WordAutoPane In _autoPanes.ToArray()
            If view IsNot origin AndAlso Not view.IsDisposed AndAlso view.Document Is origin.Document Then
                view.ClearReviewEntries(False)
            End If
        Next
    End Sub

    Private Sub SaveAutoBeforeClose(document As Microsoft.Office.Interop.Word.Document, ByRef cancel As System.Boolean) Handles Application.DocumentBeforeClose
        If cancel Then Return
        For Each view As WordAutoPane In _autoPanes.ToArray()
            If Not view.IsDisposed AndAlso view.Document Is document Then view.PrepareHistoryClose()
        Next
    End Sub
End Class
