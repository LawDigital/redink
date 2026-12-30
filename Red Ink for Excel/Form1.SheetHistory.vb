' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
Option Strict On
Option Explicit On
Option Infer On

' Each operation works on a detached copy. Commit the entire change (including
' the previous current transcript) before replacing anything in the viewer.
Friend NotInheritable Class ExcelSheetHistory
    Friend NotInheritable Class Entry
        Public Id As System.String = System.Guid.NewGuid().ToString("N")
        Public Book As System.String
        Public Sheet As System.String
        Public Title As System.String
        Public Text As System.String
        Public Roles As System.String
        Public Stamp As System.Int64
        Public Archived As System.Boolean

        Friend Function CopyTo(target As Entry) As Entry
            Return New Entry With {.Book = target.Book, .Sheet = target.Sheet, .Title = target.Title,
                .Text = Text, .Roles = Roles, .Stamp = Stamp}
        End Function

        Friend Function Matches(other As Entry) As System.Boolean
            Return other IsNot Nothing AndAlso System.String.Equals(Book, other.Book, System.StringComparison.Ordinal) AndAlso
                System.String.Equals(Sheet, other.Sheet, System.StringComparison.Ordinal)
        End Function

        Friend Function DraftKey() As System.String
            Return Global.Newtonsoft.Json.JsonConvert.SerializeObject(New System.String() {Book, Sheet})
        End Function
    End Class

    Friend ReadOnly Items As System.Collections.Generic.List(Of Entry)
    Private ReadOnly _original As System.String

    Friend Sub New(days As System.Int32)
        _original = My.Settings.ExcelSheetChats
        If System.String.IsNullOrEmpty(_original) Then
            Items = New System.Collections.Generic.List(Of Entry)()
        Else
            Items = Global.Newtonsoft.Json.JsonConvert.DeserializeObject(Of System.Collections.Generic.List(Of Entry))(_original)
            If Items Is Nothing Then Throw New System.IO.InvalidDataException()
        End If
        Dim now = System.DateTime.UtcNow
        If Not System.String.IsNullOrEmpty(My.Settings.LastChatHistory) Then
            ' Earlier releases had no reliable sheet association.
            Items.Add(New Entry With {.Archived = True, .Title = "Earlier Excel chat", .Text = My.Settings.LastChatHistory,
                .Roles = My.Settings.ExcelChatRoles, .Stamp = My.Settings.ExcelChatModifiedUtc})
        End If
        Dim ids As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.Ordinal)
        Dim keys As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.Ordinal)
        For Each item In Items
            If item Is Nothing OrElse System.String.IsNullOrEmpty(item.Text) OrElse System.String.IsNullOrEmpty(item.Id) OrElse
                Not ids.Add(item.Id) OrElse (Not item.Archived AndAlso (System.String.IsNullOrEmpty(item.Book) OrElse
                System.String.IsNullOrEmpty(item.Sheet) OrElse Not keys.Add(item.DraftKey()))) Then Throw New System.IO.InvalidDataException()
            If item.Stamp <= 0 OrElse item.Stamp > now.Ticks Then item.Stamp = now.Ticks
        Next
        Items.RemoveAll(Function(item) Global.SharedLibrary.SharedLibrary.SharedMethods.ChatHistoryExpired(item.Stamp, now, days))
    End Sub

    Friend Function Current(target As Entry) As Entry
        Return Items.Find(Function(item) Not item.Archived AndAlso item.Matches(target))
    End Function

    Friend Function Find(id As System.String) As Entry
        Return Items.Find(Function(item) item.Id = id)
    End Function

    Friend Function Start(target As Entry, Optional source As Entry = Nothing) As Entry
        Dim previous = Current(target)
        If previous IsNot Nothing Then previous.Archived = True
        If source Is Nothing Then Return Nothing
        Dim result = source.CopyTo(target)
        Items.Add(result)
        Return result
    End Function

    Friend Sub RebindBook(previous As System.String, currentBook As System.String)
        ' First save moves session-only records. Save As keeps the original.
        If previous = currentBook Then Return
        For Each item In Items.ToArray()
            If item.Book <> previous Then Continue For
            If previous.StartsWith("session:", System.StringComparison.Ordinal) Then
                Dim destination As New Entry With {.Book = currentBook, .Sheet = item.Sheet}
                If Not item.Archived Then Start(destination)
                item.Book = currentBook
            ElseIf Not item.Archived Then
                Dim destination As New Entry With {.Book = currentBook, .Sheet = item.Sheet, .Title = item.Title}
                Start(destination, item)
            End If
        Next
    End Sub

    Friend Sub Commit(Optional retention As System.Int32 = 0)
        Dim packed = If(Items.Count = 0, "", Global.Newtonsoft.Json.JsonConvert.SerializeObject(Items))
        Dim oldDays = My.Settings.ExcelChatRetentionDays
        Dim oldText = My.Settings.LastChatHistory
        Dim oldRoles = My.Settings.ExcelChatRoles
        Dim oldStamp = My.Settings.ExcelChatModifiedUtc
        If _original <> My.Settings.ExcelSheetChats Then Throw New System.InvalidOperationException("Excel history changed. Refresh recent chats.")
        If retention <= 0 Then retention = oldDays
        If packed = _original AndAlso System.String.IsNullOrEmpty(oldText) AndAlso retention = oldDays Then Return
        Try
            My.Settings.ExcelSheetChats = packed
            My.Settings.LastChatHistory = ""
            My.Settings.ExcelChatRoles = ""
            My.Settings.ExcelChatModifiedUtc = 0
            My.Settings.ExcelChatRetentionDays = retention
            My.Settings.Save()
        Catch
            My.Settings.ExcelSheetChats = _original
            My.Settings.LastChatHistory = oldText
            My.Settings.ExcelChatRoles = oldRoles
            My.Settings.ExcelChatModifiedUtc = oldStamp
            My.Settings.ExcelChatRetentionDays = oldDays
            Throw
        End Try
    End Sub
End Class

Namespace My
    Partial Friend NotInheritable Class MySettings
        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("")>
        Public Property ExcelSheetChats As System.String
            Get
                Return DirectCast(Me(NameOf(ExcelSheetChats)), System.String)
            End Get
            Set(value As System.String)
                Me(NameOf(ExcelSheetChats)) = value
            End Set
        End Property
    End Class
End Namespace

Partial Public Class frmAIChat
    Private NotInheritable Class BookIdentity
        Friend Key As System.String
    End Class
    Private Shared ReadOnly _bookIds As New System.Runtime.CompilerServices.ConditionalWeakTable(Of Microsoft.Office.Interop.Excel.Workbook, BookIdentity)()
    Private ReadOnly _drafts As New System.Collections.Generic.Dictionary(Of System.String, System.String)(System.StringComparer.Ordinal)
    Private _bound As ExcelSheetHistory.Entry
    Private _switching As System.Boolean
    Private _scheduled As System.Boolean
    Private _started As System.Boolean

    Private Shared Function BookKey(book As Microsoft.Office.Interop.Excel.Workbook) As System.String
        Dim identity = _bookIds.GetValue(book, Function(b) New BookIdentity With {
            .Key = If(System.String.IsNullOrEmpty(b.Path), "session:" & System.Guid.NewGuid().ToString("N"), "file:" & b.FullName)})
        Return identity.Key
    End Function

    Private Function SheetTarget() As ExcelSheetHistory.Entry
        Dim window = If(_openingWindow, ExcelRequestWindow())
        Dim sheet = If(window Is Nothing, Nothing, TryCast(window.ActiveSheet, Microsoft.Office.Interop.Excel.Worksheet))
        If sheet Is Nothing Then Return New ExcelSheetHistory.Entry With {.Book = "excel", .Sheet = "none", .Title = "Excel · No worksheet"}
        Dim book = DirectCast(sheet.Parent, Microsoft.Office.Interop.Excel.Workbook)
        Dim code As System.String = ""
        Try
            code = sheet.CodeName
        Catch ex As System.Runtime.InteropServices.COMException
            System.Diagnostics.Trace.WriteLine("ExcelChat.SheetName " & ex.HResult.ToString("X8"))
        End Try
        Return New ExcelSheetHistory.Entry With {.Book = BookKey(book), .Sheet = If(System.String.IsNullOrEmpty(code), "name:" & sheet.Name, "code:" & code),
            .Title = book.Name & " · " & sheet.Name}
    End Function

    ' Excel can activate a window and sheet in one event sequence. Resolve the
    ' final target once the callback returns. Finish pending sends in their own
    ' transcript. Do not activate a window or request keyboard focus here.
    Private Sub ScheduleSheetChat()
        If _scheduled OrElse ChatLifetimeEnded OrElse Not _excelChatLoaded OrElse _excelChatFrame Is Nothing OrElse
            Not _excelChatFrame.IsHandleCreated Then Return
        _scheduled = True
        Try
            _excelChatFrame.BeginInvoke(New System.Action(
                Sub()
                    _scheduled = False
                    If ExcelHistoryReady() Then EnsureSheetChat()
                End Sub))
        Catch ex As System.InvalidOperationException
            _scheduled = False
        End Try
    End Sub

    Friend Sub ExcelBookSaved(book As Microsoft.Office.Interop.Excel.Workbook)
        Dim identity As BookIdentity = Nothing
        Try
            If book Is Nothing OrElse Not _bookIds.TryGetValue(book, identity) OrElse System.String.IsNullOrEmpty(book.Path) Then Return
            Dim key = "file:" & book.FullName
            If identity.Key = key Then Return
            Dim history As New ExcelSheetHistory(ExcelHistoryDays())
            StoreCurrent(history)
            history.RebindBook(identity.Key, key)
            history.Commit()
            If _bound IsNot Nothing AndAlso _bound.Book = identity.Key Then _bound.Book = key
            For Each oldKey In _drafts.Keys.ToArray()
                Dim ids = Global.Newtonsoft.Json.JsonConvert.DeserializeObject(Of System.String())(oldKey)
                If ids(0) <> identity.Key Then Continue For
                ids(0) = key
                _drafts(Global.Newtonsoft.Json.JsonConvert.SerializeObject(ids)) = _drafts(oldKey)
                _drafts.Remove(oldKey)
            Next
            identity.Key = key
            ScheduleSheetChat()
        Catch ex As System.Exception
            HistoryFailure(ex, False)
        End Try
    End Sub

    Private Sub HistoryFailure(ex As System.Exception, notify As System.Boolean)
        Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("EXCEL_CHAT_HISTORY", ex.GetType().Name)
        If notify Then ExcelChatMessage("Excel could not update the worksheet chat. Your current conversation has been kept. Check your user settings and retry.")
    End Sub

    Private Function EnsureSheetChat(Optional notify As System.Boolean = False, Optional requireSame As System.Boolean = False) As System.Boolean
        If ChatLifetimeEnded OrElse _switching OrElse Not btnSend.Enabled OrElse Not btnLoadContext.Enabled Then Return False
        _switching = True
        Try
            Dim target = SheetTarget()
            If target.Matches(_bound) Then
                _bound.Title = target.Title
                Return True
            End If
            Dim history As New ExcelSheetHistory(ExcelHistoryDays())
            StoreCurrent(history)
            history.Commit()
            If _bound IsNot Nothing Then
                If txtUserInput.TextLength = 0 Then
                    _drafts.Remove(_bound.DraftKey())
                Else
                    _drafts(_bound.DraftKey()) = txtUserInput.Text
                End If
            End If
            Dim draft As System.String = Nothing
            _drafts.TryGetValue(target.DraftKey(), draft)
            _bound = target
            RestoreEntry(history.Current(target))
            _conversation.ReplaceConversationDraft(If(draft, ""))
            Return Not requireSame
        Catch ex As System.Exception
            HistoryFailure(ex, notify)
            Return False
        Finally
            _switching = False
        End Try
    End Function

    Private Sub RestoreEntry(item As ExcelSheetHistory.Entry)
        ResetExcelTranscript()
        If item Is Nothing Then Return
        _started = True
        _lastExcelMessageUtc = item.Stamp
        _storedChat.Append(item.Text)
        ReplayExcelHistory(item.Text, item.Roles)
        PreceedingNewline = System.Environment.NewLine
        txtChatHistory.SelectionStart = txtChatHistory.TextLength
        txtChatHistory.ScrollToCaret()
    End Sub

    Private Sub StoreCurrent(history As ExcelSheetHistory)
        If _bound Is Nothing OrElse Not _started OrElse _storedChat.Length = 0 OrElse _excelTranscriptExpired OrElse
            Global.SharedLibrary.SharedLibrary.SharedMethods.ChatHistoryExpired(_lastExcelMessageUtc, System.DateTime.UtcNow, ExcelHistoryDays()) Then Return
        Dim length = If(_thinkingOffset >= 0 AndAlso _storedThinkingOffset >= 0, _storedThinkingOffset, _storedChat.Length)
        Dim cut = System.Math.Max(0, length - System.Math.Max(0, _context.INI_ChatCap))
        If cut >= length Then Return
        If cut > 0 AndAlso System.Char.IsLowSurrogate(_storedChat(cut)) Then cut += 1
        If cut >= length Then Return
        Dim retained As New System.Collections.Generic.SortedDictionary(Of System.Int32, System.String)()
        For Each pair In _chatRoles
            If pair.Key >= cut AndAlso pair.Key < length Then retained.Add(pair.Key - cut, pair.Value)
        Next
        Dim item = history.Current(_bound)
        If item Is Nothing Then
            item = New ExcelSheetHistory.Entry With {.Book = _bound.Book, .Sheet = _bound.Sheet}
            history.Items.Add(item)
        End If
        item.Title = _bound.Title
        item.Stamp = _lastExcelMessageUtc
        item.Text = _storedChat.ToString(cut, length - cut)
        item.Roles = Global.Newtonsoft.Json.JsonConvert.SerializeObject(retained)
    End Sub

    Private Sub SaveExcelTranscript()
        If Not _started Then Return
        Try
            Dim history As New ExcelSheetHistory(ExcelHistoryDays())
            StoreCurrent(history)
            history.Commit()
        Catch ex As System.Exception
            HistoryFailure(ex, False)
        End Try
    End Sub

    Friend Shared Sub ExpireSavedExcelChat()
        Dim history As New ExcelSheetHistory(ExcelHistoryDays())
        history.Commit()
    End Sub

    Private Sub SaveExcelHistoryDays(days As System.Int32)
        If days < 1 OrElse days = ExcelHistoryDays() Then Return
        Dim limit = System.Math.Min(days, ExcelHistoryDays())
        Dim history As New ExcelSheetHistory(limit)
        history.Commit(days)
        If Global.SharedLibrary.SharedLibrary.SharedMethods.ChatHistoryExpired(_lastExcelMessageUtc, System.DateTime.UtcNow, limit) Then _excelTranscriptExpired = True
    End Sub

    Private Sub ShowRecentExcelChat()
        If Not ExcelHistoryReady() OrElse Not EnsureSheetChat(True) Then Return
        Dim picker As InkyRecentChats = Nothing
        Try
            Dim history As New ExcelSheetHistory(ExcelHistoryDays())
            StoreCurrent(history)
            history.Commit()
            Dim destination = _bound
            picker = InkyRecentChats.Open(_excelChatFrame)
            If picker Is Nothing Then Return
            For Each entry In history.Items.OrderByDescending(Function(row) row.Stamp)
                Dim id = entry.Id
                Dim active = Not entry.Archived AndAlso entry.Matches(destination)
                Dim stamp = New System.DateTime(entry.Stamp, System.DateTimeKind.Utc).ToLocalTime().ToString("g")
                Dim title = entry.Title & " · " & stamp
                Dim preview = entry.Text.Replace(Microsoft.VisualBasic.vbCr, " ").Replace(Microsoft.VisualBasic.vbLf, " ").Trim()
                If preview.Length > 85 Then preview = preview.Substring(preview.Length - 85)
                Dim take As System.Action = Nothing
                If Not active Then take = Sub() ContinueExcelChat(destination, id)
                picker.AddChat(title & " · " & preview, active, Nothing, take, Sub() DeleteExcelEntry(destination, id, False))
            Next
            picker.AddOption("New chat", Sub() ContinueExcelChat(destination, Nothing))
            If history.Items.Count > 0 OrElse _started OrElse My.Settings.ChatContextPath <> "" OrElse Not System.String.IsNullOrEmpty(_loadedContextContent) Then
                picker.AddOption("Delete all Excel chats…", Sub() DeleteExcelEntry(destination, Nothing, True))
            End If
            picker.AddOption("Keep for " & ExcelHistoryPeriod() & "…", AddressOf EditExcelHistoryPeriod)
            picker.Finish("Continue with a copy in " & destination.Title & ". The previous chat stays in this list.")
        Catch ex As System.Exception
            picker?.Dispose()
            HistoryFailure(ex, True)
        End Try
    End Sub

    Private Function HistoryTargetCurrent(target As ExcelSheetHistory.Entry) As System.Boolean
        Return ExcelHistoryReady() AndAlso Not _switching AndAlso target IsNot Nothing AndAlso target.Matches(_bound) AndAlso target.Matches(SheetTarget())
    End Function

    Private Sub ContinueExcelChat(target As ExcelSheetHistory.Entry, id As System.String)
        Try
            If Not HistoryTargetCurrent(target) Then Return
            Dim history As New ExcelSheetHistory(ExcelHistoryDays())
            Dim source = If(id Is Nothing, Nothing, history.Find(id))
            If id IsNot Nothing AndAlso source Is Nothing Then
                ExcelChatMessage("This chat has expired or was deleted.")
                Return
            End If
            StoreCurrent(history)
            Dim copy = history.Start(target, source)
            history.Commit()
            ' Retain the draft and the independently loaded text context of the
            ' target. Never execute historical commands or load a source file.
            RestoreEntry(copy)
        Catch ex As System.Exception
            HistoryFailure(ex, True)
        End Try
    End Sub

    Private Sub DeleteSavedExcelChat()
        If Not ExcelHistoryReady() OrElse Not EnsureSheetChat(True, True) Then Return
        DeleteExcelEntry(_bound, Nothing, False)
    End Sub

    Private Sub DeleteExcelEntry(target As ExcelSheetHistory.Entry, id As System.String, all As System.Boolean)
        Try
            If Not HistoryTargetCurrent(target) Then Return
            Dim prompt = If(all, "Delete all saved Excel chats and the separately saved text context?",
                "Delete this Excel chat? Other chats and the separately loaded text context will be kept.")
            If ExcelChatConfirmation(prompt & " Your draft and worksheets are kept.", "Delete", "Cancel") <> 1 OrElse
                Not HistoryTargetCurrent(target) Then Return
            Dim history As New ExcelSheetHistory(ExcelHistoryDays())
            StoreCurrent(history)
            Dim chosen = If(id Is Nothing, history.Current(target), history.Find(id))
            If id IsNot Nothing AndAlso chosen Is Nothing Then Return
            Dim reset = all OrElse id Is Nothing OrElse (chosen IsNot Nothing AndAlso Not chosen.Archived AndAlso chosen.Matches(target))
            If all Then
                history.Items.Clear()
            ElseIf chosen IsNot Nothing Then
                history.Items.Remove(chosen)
            End If
            history.Commit()
            If reset Then ResetExcelTranscript()
            If all Then
                System.IO.File.Delete(GetPersistedContextFilePath())
                My.Settings.ChatContextPath = ""
                My.Settings.Save()
                ResetExcelContext()
                UpdateLoadContextButtonText()
                UpdatePersistContextTooltip()
            End If
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("EXCEL_CHAT_DELETE", ex.GetType().Name)
            ExcelChatMessage("Excel could not complete the deletion. Check recent chats and the saved context.")
        End Try
    End Sub
End Class
