' Part of "Red Ink for Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' File: OutlookMailHistory.vb
' Purpose: User-scoped, temporary conversations shared between mail windows.
' Architecture: Serialise encrypted text snapshots and expire them independently of agent files.
Option Strict On
Option Explicit On
Option Infer On

Namespace My
    Partial Friend NotInheritable Class MySettings
        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("3")>
        Public Property MailChatRetentionDays As System.Int32
            Get
                Return DirectCast(Me(NameOf(MailChatRetentionDays)), System.Int32)
            End Get
            Set(value As System.Int32)
                Me(NameOf(MailChatRetentionDays)) = value
            End Set
        End Property
    End Class
End Namespace

Friend NotInheritable Class OutlookMailHistory
    ' Cleanup runs on a worker. Publish a shorter lifetime only after Save
    ' succeeds, so a failed settings write cannot expire any conversations.
    Private Shared _retentionDays As System.Int32

    Friend Shared ReadOnly Property Days As System.Int32
        Get
            Dim value As System.Int32 = System.Threading.Volatile.Read(_retentionDays)
            If value > 0 Then Return value
            Dim saved As System.Int32 = My.Settings.MailChatRetentionDays
            System.Threading.Interlocked.CompareExchange(_retentionDays, If(saved > 0, saved, 3), 0)
            Return System.Threading.Volatile.Read(_retentionDays)
        End Get
    End Property

    Friend Shared Function Period() As System.String
        Return Global.SharedLibrary.SharedLibrary.SharedMethods.ChatHistoryPeriod(Days)
    End Function

    Friend Shared Sub SetDays(value As System.Int32)
        Dim previous As System.Int32 = Days
        If value < 1 OrElse value = previous Then Return
        Dim stored As System.Int32 = My.Settings.MailChatRetentionDays
        Try
            My.Settings.MailChatRetentionDays = value
            My.Settings.Save()
        Catch
            My.Settings.MailChatRetentionDays = stored
            Throw
        End Try
        System.Threading.Volatile.Write(_retentionDays, value)
        If value < previous Then Enqueue(Function() Scan(False))
    End Sub

    Private Const Prefix As System.String = "OutlookChat_"
    Private Shared ReadOnly Gate As New System.Object()
    Private Shared _tail As System.Threading.Tasks.Task = System.Threading.Tasks.Task.CompletedTask
    Private Shared _timer As System.Threading.Timer
    Private Shared ReadOnly Entropy As System.Byte() = System.Text.Encoding.UTF8.GetBytes("RedInk.OutlookMailHistory.v1")

    Friend NotInheritable Class Line
        Public Property role As System.String
        Public Property text As System.String
    End Class

    Friend NotInheritable Class Conversation
        Public Property Id As System.Guid
        Public Property Modified As System.Int64
        Public Property MailText As System.String
        Public Property ContextText As System.String
        Public Property Messages As Line()
    End Class

    Friend NotInheritable Class Listing
        Friend ReadOnly Chats As New System.Collections.Generic.List(Of Conversation)()
        ' Retain the exact set offered for deletion, including unreadable chat files.
        Friend ReadOnly Files As New System.Collections.Generic.Dictionary(Of System.Guid, System.Int64)()
        Friend Unavailable As System.Boolean
    End Class

    Private Shared Function Folder() As System.String
        Dim parent = System.Environment.GetFolderPath(System.Environment.SpecialFolder.ApplicationData)
        If System.String.IsNullOrEmpty(parent) Then Throw New System.IO.DirectoryNotFoundException()
        Return System.IO.Path.Combine(parent, "redink")
    End Function

    Private Shared Function ChatFile(id As System.Guid) As System.String
        Return System.IO.Path.Combine(Folder(), Prefix & id.ToString("N") & ".bin")
    End Function

    Friend Shared Function Fresh(ticks As System.Int64, now As System.DateTime) As System.Boolean
        Return ticks > 0 AndAlso ticks <= now.Ticks AndAlso
            Not Global.SharedLibrary.SharedLibrary.SharedMethods.ChatHistoryExpired(ticks, now, Days)
    End Function

    Private Shared Sub Report(action As System.String, ex As System.Exception)
        System.Diagnostics.Trace.WriteLine("MailChat.History." & action & " " & ex.GetType().Name)
    End Sub

    ' Work on immutable snapshots on a single queue. A clear cannot race an earlier write.
    Private Shared Function Enqueue(Of T)(job As System.Func(Of T)) As System.Threading.Tasks.Task(Of T)
        SyncLock Gate
            Dim pending = _tail.ContinueWith(Function(previous) job(), System.Threading.CancellationToken.None,
                System.Threading.Tasks.TaskContinuationOptions.None, System.Threading.Tasks.TaskScheduler.Default)
            _tail = pending
            Return pending
        End SyncLock
    End Function

    Friend Shared Sub StartCleanup()
        Try
            SyncLock Gate
                If _timer Is Nothing Then
                    _timer = New System.Threading.Timer(Sub(state) Enqueue(Function() Scan(False)), Nothing, 0, 3600000)
                End If
            End SyncLock
        Catch ex As System.Exception
            Report("Timer", ex)
        End Try
    End Sub

    Friend Shared Function Store(chat As Conversation) As System.Threading.Tasks.Task(Of System.Boolean)
        Return Enqueue(Function() Write(chat))
    End Function

    Private Shared Function Write(chat As Conversation) As System.Boolean
        Dim temp As System.String = Nothing
        Try
            Dim path = ChatFile(chat.Id)
            If chat.Messages Is Nothing OrElse chat.Messages.Length = 0 Then
                If System.IO.Directory.Exists(Folder()) Then System.IO.File.Delete(path)
                Return True
            End If
            If Not Fresh(chat.Modified, System.DateTime.UtcNow) Then Return False
            Dim data = System.Text.Encoding.UTF8.GetBytes(Newtonsoft.Json.JsonConvert.SerializeObject(chat))
            Dim sealedData = System.Security.Cryptography.ProtectedData.Protect(data, Entropy, System.Security.Cryptography.DataProtectionScope.CurrentUser)
            System.IO.Directory.CreateDirectory(Folder())
            temp = path & "." & System.Guid.NewGuid().ToString("N") & ".tmp"
            System.IO.File.WriteAllBytes(temp, sealedData)
            System.IO.File.SetLastWriteTimeUtc(temp, New System.DateTime(chat.Modified, System.DateTimeKind.Utc))
            If System.IO.File.Exists(path) Then
                System.IO.File.Replace(temp, path, Nothing)
            Else
                System.IO.File.Move(temp, path)
            End If
            Return True
        Catch ex As System.Exception
            Report("Write", ex)
            Return False
        Finally
            Try
                If temp IsNot Nothing AndAlso System.IO.File.Exists(temp) Then System.IO.File.Delete(temp)
            Catch ex As System.Exception
                Report("Temp", ex)
            End Try
        End Try
    End Function

    ' This runs on the same queue as automatic saves. A restored, unchanged copy
    ' already has an archive entry. Never replace another window's original.
    Friend Shared Function SaveBeforeSwitch(chat As Conversation, original As System.Guid) As System.Threading.Tasks.Task(Of System.Boolean)
        Return Enqueue(Function()
                           Try
                               Dim now = System.DateTime.UtcNow
                               If original <> System.Guid.Empty AndAlso System.IO.File.Exists(ChatFile(original)) Then
                                   Dim existing = Read(original, now)
                                   If existing IsNot Nothing AndAlso existing.Modified = chat.Modified AndAlso
                                       SameMessages(existing, chat) Then Return True
                               End If
                               If Not Write(chat) Then Return False
                               Dim saved = Read(chat.Id, System.DateTime.UtcNow)
                               Return saved IsNot Nothing AndAlso saved.Modified = chat.Modified AndAlso
                                   SameMessages(saved, chat) AndAlso
                                   System.String.Equals(saved.MailText, chat.MailText, System.StringComparison.Ordinal) AndAlso
                                   System.String.Equals(saved.ContextText, chat.ContextText, System.StringComparison.Ordinal)
                           Catch ex As System.Exception
                               Report("Switch", ex)
                               Return False
                           End Try
                       End Function)
    End Function

    Private Shared Function SameMessages(left As Conversation, right As Conversation) As System.Boolean
        If left.Messages.Length <> right.Messages.Length Then Return False
        For i As System.Int32 = 0 To left.Messages.Length - 1
            If left.Messages(i).role <> right.Messages(i).role OrElse
               Not System.String.Equals(left.Messages(i).text, right.Messages(i).text, System.StringComparison.Ordinal) Then Return False
        Next
        Return True
    End Function

    Friend Shared Function Recent() As System.Threading.Tasks.Task(Of Listing)
        Return Enqueue(Function() Scan(True))
    End Function

    Private Shared Function Read(id As System.Guid, now As System.DateTime) As Conversation
        Dim path = ChatFile(id)
        Dim raw = System.Security.Cryptography.ProtectedData.Unprotect(System.IO.File.ReadAllBytes(path), Entropy,
            System.Security.Cryptography.DataProtectionScope.CurrentUser)
        Dim chat = Newtonsoft.Json.JsonConvert.DeserializeObject(Of Conversation)(System.Text.Encoding.UTF8.GetString(raw))
        If chat Is Nothing OrElse chat.Id <> id OrElse chat.Messages Is Nothing OrElse chat.Messages.Length = 0 Then Throw New System.IO.InvalidDataException()
        If Not Fresh(chat.Modified, now) Then
            If chat.Modified <= now.Ticks Then System.IO.File.Delete(path)
            Return Nothing
        End If
        For Each entry In chat.Messages
            If entry Is Nothing OrElse (entry.role <> "user" AndAlso entry.role <> "assistant") OrElse
                System.String.IsNullOrWhiteSpace(entry.text) Then Throw New System.IO.InvalidDataException()
        Next
        Return chat
    End Function

    Friend Shared Function Recall(id As System.Guid) As System.Threading.Tasks.Task(Of Conversation)
        Return Enqueue(Function()
                           Try
                               Return Read(id, System.DateTime.UtcNow)
                           Catch ex As System.Exception
                               Report("Recall", ex)
                               Return DirectCast(Nothing, Conversation)
                           End Try
                       End Function)
    End Function

    ' Queue the entire selection behind pending saves. Never enumerate the directory
    ' again to decide what "all" meant, or remove a file updated during confirmation.
    Friend Shared Function DeleteSaved(targets As System.Collections.Generic.Dictionary(Of System.Guid, System.Int64),
                                       listed As System.Collections.Generic.List(Of Conversation)) As _
            System.Threading.Tasks.Task(Of System.Collections.Generic.HashSet(Of System.Guid))
        Return Enqueue(Function()
                           Dim removed As New System.Collections.Generic.HashSet(Of System.Guid)()
                           For Each target In targets
                               Try
                                   Dim id = target.Key
                                   Dim path = ChatFile(id)
                                   If System.IO.File.Exists(path) Then
                                       If System.IO.File.GetLastWriteTimeUtc(path).Ticks <> target.Value Then Continue For
                                       ' Changing only the context can preserve the time of the last message.
                                       Dim expected = listed.Find(Function(item) item.Id = id)
                                       If expected IsNot Nothing Then
                                           Dim current = Read(id, System.DateTime.UtcNow)
                                           If current IsNot Nothing AndAlso (current.Modified <> expected.Modified OrElse
                                               Not SameMessages(current, expected) OrElse current.MailText <> expected.MailText OrElse
                                               current.ContextText <> expected.ContextText) Then Continue For
                                       End If
                                   End If
                                   System.IO.File.Delete(path)
                                   removed.Add(target.Key)
                               Catch ex As System.IO.DirectoryNotFoundException
                                   removed.Add(target.Key)
                               Catch ex As System.Exception
                                   Report("Delete", ex)
                               End Try
                           Next
                           Return removed
                       End Function)
    End Function

    Private Shared Function Scan(load As System.Boolean) As Listing
        Dim result As New Listing()
        Try
            Dim root = Folder()
            If Not System.IO.Directory.Exists(root) Then Return result
            Dim now = System.DateTime.UtcNow
            For Each path In System.IO.Directory.EnumerateFiles(root, Prefix & "*")
                Try
                    Dim parts = System.IO.Path.GetFileName(path).Substring(Prefix.Length).Split("."c)
                    Dim id, tempId As System.Guid
                    If (parts.Length <> 2 AndAlso parts.Length <> 4) OrElse parts(1) <> "bin" OrElse
                        Not System.Guid.TryParseExact(parts(0), "N", id) Then Continue For
                    If parts.Length = 4 Then
                        If parts(3) = "tmp" AndAlso System.Guid.TryParseExact(parts(2), "N", tempId) AndAlso
                            System.IO.File.GetLastWriteTimeUtc(path) < now.AddHours(-1) Then System.IO.File.Delete(path)
                        Continue For
                    End If
                    Dim stamp = System.IO.File.GetLastWriteTimeUtc(path)
                    If Global.SharedLibrary.SharedLibrary.SharedMethods.ChatHistoryExpired(stamp.Ticks, now, Days) Then
                        System.IO.File.Delete(path)
                    ElseIf load Then
                        result.Files(id) = stamp.Ticks
                        Dim chat = Read(id, now)
                        If chat IsNot Nothing Then result.Chats.Add(chat)
                    End If
                Catch ex As System.Exception
                    Report("File", ex)
                    result.Unavailable = True
                End Try
            Next
            result.Chats.Sort(Function(a, b) b.Modified.CompareTo(a.Modified))
        Catch ex As System.Exception
            Report("Index", ex)
            result.Unavailable = True
        End Try
        Return result
    End Function
End Class

Partial Public Class ThisAddIn
    Friend Function MailHistorySessions() As OutlookMailChat()
        Return _mailChats.ToArray()
    End Function
End Class

Partial Friend NotInheritable Class OutlookMailChat
    Private ReadOnly _recent As System.Windows.Forms.Button = ButtonFor("Recent chats · " & OutlookMailHistory.Period())
    Private _chatId As System.Guid = System.Guid.NewGuid()
    Private _chatModified As System.Int64
    Private _copyOf As System.Guid
    Private _mailText As System.String = ""
    Private _fileText As System.String = ""
    Private _historyAttached As System.Boolean
    Private _saveFailed As System.Boolean
    Private _saving As System.Threading.Tasks.Task(Of System.Boolean)

    Private Function CurrentConversation() As OutlookMailHistory.Conversation
        Return New OutlookMailHistory.Conversation With {
            .Id = _chatId, .Modified = _chatModified, .Messages = _messages.ToArray(),
            .ContextText = _fileText, .MailText = _mailText}
    End Function

    Private Async Sub RecordChat(Optional changed As System.Boolean = True)
        If _messages.Count = 0 Then Return
        ' Explicitly attaching or removing text in a restored copy creates its own version.
        If changed OrElse _copyOf <> System.Guid.Empty Then _chatModified = System.DateTime.UtcNow.Ticks
        _copyOf = System.Guid.Empty
        Dim pending = OutlookMailHistory.Store(CurrentConversation())
        _saving = pending
        Dim success = Await pending
        Await ThisAddIn.AutoUiThread()
        If _closing OrElse IsDisposed OrElse _saving IsNot pending Then Return
        If Not success AndAlso Not _saveFailed Then Entry("error", "Chat history could not be saved. This conversation is available only in this window.")
        _saveFailed = Not success
    End Sub

    Private Sub ResetConversation(Optional publish As System.Boolean = True)
        _mailText = ""
        _fileText = ""
        If _historyAttached Then
            _contextName = ""
            _contextText = ""
            _historyAttached = False
        End If
        ClearMailInputs()
        _mailOutput = ""
        _mailFinding = Nothing
        _messages.Clear()
        _fragments.Clear()
        _history.Clear()
        _lastAnswer = ""
        _lastPrompt = ""
        _status.Text = ""
        _chatId = System.Guid.NewGuid()
        _chatModified = 0
        _copyOf = System.Guid.Empty
        _saving = Nothing
        _saveFailed = False
        If publish Then _surface?.Post(New With {.clear = True})
    End Sub

    Private Sub CheckAge()
        If _chatModified > 0 AndAlso _request Is Nothing AndAlso
            Not OutlookMailHistory.Fresh(_chatModified, System.DateTime.UtcNow) Then
            ResetConversation()
            UpdateCommands()
        End If
    End Sub

    ' The quick-clear button clears the working copy. Deleting a saved entry
    ' from Recent chats also clears unchanged views of that same entry.
    Private Sub ClearConversation(id As System.Guid)
        If id = _chatId Then DeleteMailChats(Nothing)
    End Sub

    Private Function SavedChatId() As System.Guid
        Return If(_copyOf = System.Guid.Empty, _chatId, _copyOf)
    End Function

    Private Async Sub DeleteMailChats(list As OutlookMailHistory.Listing, Optional selected As OutlookMailHistory.Conversation = Nothing)
        If _closing OrElse _loading OrElse _request IsNot Nothing Then Return
        Dim quickClear = list Is Nothing
        Dim locked As New System.Collections.Generic.List(Of OutlookMailChat)()
        Try
            Dim targets As New System.Collections.Generic.Dictionary(Of System.Guid, System.Int64)()
            If quickClear Then
                If _copyOf <> System.Guid.Empty Then
                    ResetConversation()
                    UpdateCommands()
                    Return
                End If
                targets.Add(_chatId, _chatModified)
            Else
                If list.Files.Count = 0 Then Return
                Dim question As System.String
                If selected Is Nothing Then
                    For Each pair In list.Files
                        targets.Add(pair.Key, pair.Value)
                    Next
                    question = "Delete all saved Outlook mail chats (" & targets.Count.ToString() & "), including open chats?"
                    If list.Unavailable Then question &= " This includes unreadable chat files."
                Else
                    targets.Add(selected.Id, list.Files(selected.Id))
                    question = "Delete this saved Outlook mail chat?" & System.Environment.NewLine & MailChatCaption(selected)
                End If
                Using scope = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(Me)
                    If Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomYesNoBox(
                        question & System.Environment.NewLine &
                        "This permanently deletes the history and saved text context. Open copies of the same chat will be cleared. Mail and unsent drafts are kept.",
                        If(selected Is Nothing, "Delete all", "Delete"), "Cancel") <> 1 Then Return
                End Using
                If _closing OrElse IsDisposed OrElse _loading OrElse _request IsNot Nothing Then Return
            End If
            ' A pending switch could restore the old messages after the disk delete.
            ' A modified copy has its own ID and must survive a single deletion.
            Dim panels = Globals.ThisAddIn.MailHistorySessions()
            For Each panel In panels
                If panel._closing OrElse panel.IsDisposed Then Continue For
                Dim affected = targets.ContainsKey(panel.SavedChatId())
                If panel._loading OrElse (affected AndAlso panel._request IsNot Nothing) Then
                    Entry("error", "Another mail chat is busy. Wait for it to finish, then reopen Recent chats.")
                    Return
                End If
            Next
            For Each panel In panels
                If panel._closing OrElse panel.IsDisposed Then Continue For
                If targets.ContainsKey(panel.SavedChatId()) OrElse panel Is Me Then locked.Add(panel)
            Next
            For Each panel In locked
                panel._loading = True
                panel.UpdateCommands()
            Next
            Dim removed As New System.Collections.Generic.HashSet(Of System.Guid)()
            If quickClear Then
                Dim id = _chatId
                If Await OutlookMailHistory.Store(New OutlookMailHistory.Conversation With {.Id = id}) Then removed.Add(id)
            Else
                removed = Await OutlookMailHistory.DeleteSaved(targets, list.Chats)
            End If
            Await ThisAddIn.AutoUiThread()
            For Each panel In locked
                If panel._closing OrElse panel.IsDisposed OrElse Not removed.Contains(panel.SavedChatId()) Then Continue For
                If Not quickClear Then
                    panel._contextName = ""
                    panel._contextText = ""
                End If
                panel.ResetConversation()
            Next
            If Not _closing AndAlso Not IsDisposed AndAlso removed.Count <> targets.Count Then
                Entry("error", "Some saved chats changed or could not be deleted. Reopen Recent chats to review the remaining entries.")
            End If
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("MailChat.History.Delete " & ex.GetType().Name)
            If Not _closing AndAlso Not IsDisposed Then Entry("error", "Outlook could not finish deleting the selected chats. Check Recent chats.")
        Finally
            For Each panel In locked
                panel._loading = False
                panel.UpdateCommands()
            Next
        End Try
    End Sub

    Private Shared Function MailChatCaption(chat As OutlookMailHistory.Conversation) As System.String
        Dim dateText = New System.DateTime(chat.Modified, System.DateTimeKind.Utc).ToLocalTime().ToString("g")
        Dim prompt = System.Text.RegularExpressions.Regex.Replace(chat.Messages(0).text, "\s+", " ").Trim()
        If prompt.Length > 48 Then prompt = prompt.Substring(0, 48) & "…"
        Return dateText & " · " & prompt
    End Function

    Private Async Sub UseConversation(id As System.Guid, includeContext As System.Boolean)
        If _closing OrElse _loading OrElse _request IsNot Nothing OrElse Not Showing Then Return
        _loading = True
        UpdateCommands()
        Try
            Dim active = _chatId
            If _messages.Count > 0 Then
                Dim pending = OutlookMailHistory.SaveBeforeSwitch(CurrentConversation(), _copyOf)
                _saving = pending
                Dim saved = Await pending
                Await ThisAddIn.AutoUiThread()
                If _closing OrElse IsDisposed OrElse active <> _chatId OrElse _saving IsNot pending Then Return
                _saveFailed = Not saved
                If Not saved Then
                    Entry("error", "Outlook could not save the current chat and its text context. This chat is still open. Please try again.")
                    Return
                End If
                If Not Showing OrElse _request IsNot Nothing Then Return
            End If
            Dim chat = Await OutlookMailHistory.Recall(id)
            Await ThisAddIn.AutoUiThread()
            If _closing OrElse IsDisposed OrElse Not Showing OrElse active <> _chatId OrElse _request IsNot Nothing Then Return
            If chat Is Nothing Then
                Entry("error", "This chat has expired or is no longer available.")
                Return
            End If
            ' A copy has no link to the previous MailItem, attachments, tools, or editor.
            ' Opening it never replays a command or refreshes its retention period.
            ' Files in the outgoing conversation have been saved with that chat.
            ' Keep a separately staged file in an otherwise empty window.
            If _messages.Count > 0 Then
                _contextName = ""
                _contextText = ""
            End If
            ResetConversation(publish:=False)
            If includeContext Then
                Dim previous As System.String = If(chat.ContextText, "")
                If Not System.String.IsNullOrWhiteSpace(chat.MailText) Then
                    previous &= System.Environment.NewLine & "Previous mail (read-only historical text):" & System.Environment.NewLine & chat.MailText
                End If
                If Not System.String.IsNullOrWhiteSpace(previous) Then
                    If Not System.String.IsNullOrWhiteSpace(_contextText) Then previous &= System.Environment.NewLine & _contextText
                    _fileText = previous
                    _contextText = previous
                    _contextName = "saved context"
                    _historyAttached = True
                End If
            End If
            _copyOf = chat.Id
            _chatModified = chat.Modified
            For Each line In chat.Messages
                If line.role = "user" Then _lastPrompt = line.text
                Entry(line.role, line.text, restoring:=True)
            Next
            ' Replace the visible transcript once. Do not interleave clear, live bubbles
            ' and the send preview, and never replay a command from a previous mail.
            PublishMailHistory()
            _surface?.Post(New With {.toast = If(_historyAttached, "Chat restored with text context.", "Chat restored without saved context.")})
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("MailChat.History.Import " & ex.GetType().Name)
            If Not _closing AndAlso Not IsDisposed Then Entry("error", "The conversation could not be opened.")
        Finally
            _loading = False
            If Not _closing Then UpdateCommands()
        End Try
    End Sub

    Private Shared Sub ReleaseMenu(menu As System.Windows.Forms.ContextMenuStrip)
        Try
            If Not menu.IsDisposed Then menu.Dispose()
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("OUTLOOK_CHAT_MENU_CLOSE", ex.GetType().Name & " " & ex.HResult.ToString("X8"))
        End Try
    End Sub

    Private Sub DisposeMailMenu(menu As System.Windows.Forms.ContextMenuStrip)
        If Not IsDisposed AndAlso IsHandleCreated Then
            Try
                Me.BeginInvoke(New System.Action(Sub() ReleaseMenu(menu)))
                Return
            Catch ex As System.InvalidOperationException
                System.Diagnostics.Trace.WriteLine("MailChat.Menu closing " & ex.GetType().Name)
            End Try
        End If
        ReleaseMenu(menu)
    End Sub

    Private Sub EditHistoryPeriod()
        If _closing OrElse IsDisposed OrElse _loading OrElse _request IsNot Nothing OrElse Not Showing Then Return
        Try
            Dim current As System.Int32 = OutlookMailHistory.Days
            Dim days As System.Int32
            Using scope As System.IDisposable = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(Me)
                days = Global.SharedLibrary.SharedLibrary.SharedMethods.ChooseChatRetentionDays(current, "Outlook chat history",
                    "How many days after the last message should Outlook keep chats and their saved text context? Applies to all Outlook windows. Mail, drafts and agent files are kept.",
                    "saved Outlook chats and their text context")
            End Using
            If days = current OrElse current <> OutlookMailHistory.Days OrElse _closing OrElse IsDisposed OrElse
                _loading OrElse _request IsNot Nothing OrElse Not Showing Then Return
            OutlookMailHistory.SetDays(days)
            For Each panel As OutlookMailChat In Globals.ThisAddIn.MailHistorySessions()
                If panel._closing OrElse panel.IsDisposed OrElse panel.Disposing Then Continue For
                panel._recent.Text = "Recent chats · " & OutlookMailHistory.Period()
                panel._surface?.RefreshView()
            Next
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("MailChat.History.Period " & ex.GetType().Name)
            If _closing OrElse IsDisposed OrElse Not Showing Then Return
            Using scope As System.IDisposable = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(Me)
                Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Outlook could not update the chat retention period.")
            End Using
        End Try
    End Sub

    Private Async Sub RecentConversations()
        If _closing OrElse _loading OrElse _request IsNot Nothing OrElse Not Showing Then Return
        Dim picker As InkyRecentChats = Nothing
        Try
            CheckAge()
            Dim current = _chatId
            picker = InkyRecentChats.Open(Me)
            If picker Is Nothing Then Return
            ' Listing is read-only. It must not hold the chat's write lock or
            ' reopen a dismissed list when a delayed storage read completes.
            Dim listing = OutlookMailHistory.Recent()
            Dim done = Await System.Threading.Tasks.Task.WhenAny(listing, picker.Closed)
            If done IsNot listing Then Return
            Await ThisAddIn.AutoUiThread()
            If picker.IsDisposed Then Return
            If Not Showing OrElse _loading OrElse _request IsNot Nothing OrElse current <> _chatId Then
                picker.Dispose()
                Return
            End If
            Dim list = Await listing
            Dim saved = SavedChatId()
            For Each chat In list.Chats
                Dim id = chat.Id
                Dim source = chat
                Dim withText As System.Action = Nothing
                Dim only As System.Action = Nothing
                If id <> _chatId Then
                    If Not System.String.IsNullOrWhiteSpace(chat.MailText) OrElse Not System.String.IsNullOrWhiteSpace(chat.ContextText) Then
                        withText = Sub() UseConversation(id, True)
                    End If
                    only = Sub() UseConversation(id, False)
                End If
                picker.AddChat(MailChatCaption(source), id = saved, withText, only, Sub() DeleteMailChats(list, source))
            Next
            If list.Files.Count > 0 Then picker.AddOption("Delete all Outlook mail chats…", Sub() DeleteMailChats(list))
            picker.AddOption("Keep for " & OutlookMailHistory.Period() & "…", AddressOf EditHistoryPeriod)
            picker.Finish("Chats and text context · " & OutlookMailHistory.Period() & " after the last message", list.Unavailable)
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("MailChat.History.Menu " & ex.GetType().Name)
            If picker IsNot Nothing AndAlso picker.IsDisposed Then Return
            picker?.Dispose()
            If Not _closing Then Entry("error", "Recent chats could not be opened.")
        End Try
    End Sub
End Class
