' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: Form1.DocumentStorage.vb
' Purpose:
'   Separate Word chat history, preferences, context and index files by document.
' Architecture:
'   Use scoped settings for saved documents and a temporary identity for drafts.
' =============================================================================

Option Strict On
Option Explicit On
Option Infer On

Partial Public Class frmAIChat
    ' Keep the existing settings provider and history format. A path is used only
    ' for persistence, never to authorize edits or identify a live COM document.
    Private _chatSettings As Global.Red_Ink_for_Word.My.MySettings
    Private _contextRestoreFailed As System.Boolean
    Private _documentName As System.String
    Private _storageKey As System.String
    Private _temporaryStorage As System.Boolean
    Private _storagePath As System.String

    Private Shared Function ChatStorageKey(path As System.String) As System.String
        Using digest As System.Security.Cryptography.SHA256 = System.Security.Cryptography.SHA256.Create()
            Return "Chat_" & System.BitConverter.ToString(digest.ComputeHash(System.Text.Encoding.UTF8.GetBytes(path))).Replace("-", "")
        End Using
    End Function

    Private Sub OpenDocumentStorage()
        _documentName = _document.Name
        _temporaryStorage = System.String.IsNullOrEmpty(_document.Path)
        _storagePath = If(_temporaryStorage, System.String.Empty, _document.FullName)
        _storageKey = If(_temporaryStorage, "Draft_" & System.Guid.NewGuid().ToString("N"), ChatStorageKey(_storagePath))
        _chatSettings = New Global.Red_Ink_for_Word.My.MySettings() With {.SettingsKey = _storageKey}
        If IsExpired(_chatSettings.WordChatModifiedUtc, System.DateTime.UtcNow, RetentionDays) Then
            Throw New System.InvalidOperationException("Cannot reopen expired chat storage. Check user settings access.")
        End If
        _hasConversation = HasChatData(_chatSettings)
        If _hasConversation AndAlso _chatSettings.WordChatModifiedUtc <= 0 Then RecordFirstSeen(_chatSettings, System.DateTime.UtcNow)
        If _hasConversation Then
            Try
                _snapshot = ReadChatText(_storageKey)
            Catch ex As System.Exception
                TraceWordPlan("Cannot read chat context: " & ex.GetType().Name)
                _contextRestoreFailed = True
            End Try
        End If
        ' Keep the source document's preferences only on its own settings key.
        Dim canWrite As System.Boolean = _chatSettings.DoCommands
        If _chatSettings.PropertyValues("DoCommands").UsingDefaultValue Then
            _chatSettings.DoCommands = chkPermitCommands.Checked
            _chatSettings.IncludeDocument = chkIncludeDocText.Checked
            _chatSettings.IncludeSelection = chkIncludeselection.Checked
        Else
            chkPermitCommands.Checked = canWrite
            chkIncludeDocText.Checked = _chatSettings.IncludeDocument
            chkIncludeselection.Checked = Not chkIncludeDocText.Checked AndAlso _chatSettings.IncludeSelection
        End If
        Dim otherDocs As System.Boolean = _chatSettings.ChatIncludeOtherOpenWordDocs
        If _chatSettings.PropertyValues("ChatIncludeOtherOpenWordDocs").UsingDefaultValue Then
            _chatSettings.ChatIncludeOtherOpenWordDocs = chkIncludeOtherDocs.Checked
        Else
            chkIncludeOtherDocs.Checked = otherDocs
        End If
        Dim model As System.String = _chatSettings.ChatAlternateModelName
        If _chatSettings.PropertyValues("ChatAlternateModelName").UsingDefaultValue Then
            _chatSettings.ChatAlternateModelName = My.Settings.ChatAlternateModelName
        End If
    End Sub

    Private Function ChatStorageFile(fileName As System.String) As System.String
        Return System.IO.Path.Combine(GetRedInkStorageDirectoryPath(), _storageKey & "_" & fileName)
    End Function

    ' A first save or Save As changes the persistence key but not the live chat.
    ' Preserve the old saved document's copy. A never-saved document has no
    ' stable name, so its temporary files are retired when its session ends.
    Friend Sub RefreshDocumentIdentity()
        Try
            If _document Is Nothing OrElse _chatSettings Is Nothing OrElse ChatLifetimeEnded Then Return
            If _documentName <> _document.Name Then
                _documentName = _document.Name
                UpdateTitle()
            End If
            If System.String.IsNullOrEmpty(_document.Path) Then Return
            Dim path As System.String = _document.FullName
            If path = _storagePath Then Return
            Dim key As System.String = ChatStorageKey(path)
            Dim nextSettings As New Global.Red_Ink_for_Word.My.MySettings() With {
                .SettingsKey = key, .LastChatHistory = _chatSettings.LastChatHistory,
                .WordChatModifiedUtc = _chatSettings.WordChatModifiedUtc, .WordChatCaption = _documentName,
                .DoCommands = _chatSettings.DoCommands, .IncludeDocument = _chatSettings.IncludeDocument,
                .IncludeSelection = _chatSettings.IncludeSelection, .ChatAlternateModelName = _chatSettings.ChatAlternateModelName,
                .ChatIncludeOtherOpenWordDocs = _chatSettings.ChatIncludeOtherOpenWordDocs,
                .LastChatHistoryHtml = _chatSettings.LastChatHistoryHtml, .LastPromptChat = _chatSettings.LastPromptChat,
                .ChatContextPath = _chatSettings.ChatContextPath, .ChatPersistContext = _chatSettings.ChatPersistContext}
            For Each fileName As System.String In {PersistedContextFileName, PersistedIndexFileName}
                Dim source As System.String = ChatStorageFile(fileName)
                Dim destination As System.String = System.IO.Path.Combine(GetRedInkStorageDirectoryPath(), key & "_" & fileName)
                If System.IO.File.Exists(source) Then
                    System.IO.File.Copy(source, destination, True)
                ElseIf System.IO.File.Exists(destination) Then
                    System.IO.File.Delete(destination)
                End If
            Next
            WriteChatText(key, _snapshot)
            If nextSettings.WordChatModifiedUtc <= 0 Then nextSettings.WordChatModifiedUtc = System.DateTime.UtcNow.Ticks
            nextSettings.Save()
            If _temporaryStorage Then System.IO.File.Delete(SnapshotPath(_storageKey))
            CleanDraftStorage()
            _chatSettings = nextSettings
            _storagePath = path
            _storageKey = key
            _temporaryStorage = False
            UpdatePersistContextTooltip()
        Catch ex As System.Exception
            TraceWordPlan("Cannot update document chat storage: " & ex.ToString())
        End Try
    End Sub

    Private Sub CleanDraftStorage()
        If Not _temporaryStorage Then Return
        DeletePersistedContextFile(False)
        DeletePersistedIndexFile(False)
    End Sub

    Private Sub SaveDocumentChat()
        Try
            If _temporaryStorage Then Return
            If _chatSettings.WordChatModifiedUtc <= 0 Then _chatSettings.WordChatModifiedUtc = System.DateTime.UtcNow.Ticks
            _chatSettings.Save()
        Catch ex As System.Exception
            TraceWordPlan("Cannot save document chat: " & ex.ToString())
        End Try
    End Sub

    Private Function BoundedTranscript() As System.String
        Dim text As System.String = txtChatHistory.Text
        Dim capacity As System.Int32 = System.Math.Max(0, _context.INI_ChatCap)
        Return If(text.Length > capacity, text.Substring(text.Length - capacity), text)
    End Function

    ' Only copy conversation data. A source chat cannot supply a target document,
    ' tool selection, write permission, undo state or other live Word objects.
    Friend NotInheritable Class ChatCopy
        Friend ReadOnly Key As System.String
        Friend ReadOnly LiveContext As ChatText
        Friend ReadOnly Title As System.String
        Friend ReadOnly Transcript As System.String
        Friend ReadOnly Html As System.String
        Friend ReadOnly Prompt As System.String
        Friend ReadOnly Modified As System.Int64
        Friend ReadOnly Legacy As System.Boolean
        Friend ReadOnly IsOpen As System.Boolean

        Friend Sub New(settings As Global.Red_Ink_for_Word.My.MySettings, origin As System.String,
                       caption As System.String, previousVersion As System.Boolean,
                       Optional liveText As System.String = Nothing, Optional context As ChatText = Nothing)
            Key = settings.SettingsKey
            LiveContext = context
            Modified = settings.WordChatModifiedUtc
            Legacy = previousVersion
            IsOpen = liveText IsNot Nothing
            Prompt = If(settings.LastPromptChat, "")
            Html = If(settings.LastChatHistoryHtml, "")
            Transcript = If(liveText, If(settings.LastChatHistory, ""))
            If System.String.IsNullOrWhiteSpace(Transcript) AndAlso Html.Length > 0 Then
                Transcript = ConvertHtmlToPlainText(Html)
            End If
            Dim stamp As New System.DateTime(Modified, System.DateTimeKind.Utc)
            Title = origin & " · " & caption & " · " & stamp.ToLocalTime().ToString("g")
        End Sub

        Friend Function Description() As System.String
            Dim sample As System.String = If(Prompt.Length > 0, Prompt, Transcript)
            sample = System.Text.RegularExpressions.Regex.Replace(sample.Substring(0, System.Math.Min(150, sample.Length)), "\s+", " ").Trim()
            If sample.Length > 55 Then sample = sample.Substring(0, 54) & "…"
            Return Title & If(sample.Length > 0, " · " & sample, "")
        End Function
    End Class

    Private Sub OfferPreviousChat()
        _recentButton = New System.Windows.Forms.Button() With {.Text = "Recent chats · " & HistoryPeriod(), .AutoSize = True, .Enabled = btnSend.Enabled}
        AddHandler _recentButton.Click, Sub() ShowRecentWordChats()
        AddHandler btnSend.EnabledChanged, Sub() _recentButton.Enabled = btnSend.Enabled AndAlso btnLoadContext.Enabled
        AddHandler btnLoadContext.EnabledChanged, Sub() _recentButton.Enabled = btnSend.Enabled AndAlso btnLoadContext.Enabled
        _contextToolTip.SetToolTip(_recentButton, "Continue, import or delete chats and change how long Word keeps them.")
        _contextToolTip.SetToolTip(btnExit, "Hide this view. Open Chat in this document to resume. Pending requests continue.")
        _contextToolTip.SetToolTip(btnClear, "Clear this document's conversation.")
        pnlButtons.Controls.Add(_recentButton)
    End Sub

    Private Sub ChangeRetentionDays()
        Dim current As System.Int32 = RetentionDays
        Dim answer As System.String
        Using ownerScope As System.IDisposable = ChatDialogScope()
            answer = Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomInputBox(
                "How many days should Word keep inactive chats and saved Inky Auto hints? Chats expire after their last change and hints after creation. Applies to all documents and the previous shared chat. Default 3.",
                "Word chat history", True, current.ToString(System.Globalization.CultureInfo.InvariantCulture))
        End Using
        If System.String.IsNullOrWhiteSpace(answer) Then Return
        Dim days As System.Int32
        If Not System.Int32.TryParse(answer.Trim(), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, days) OrElse days < 1 Then
            ChatMessage("Enter a positive whole number of days.")
            Return
        End If
        If days = current Then Return
        If days < current AndAlso ChatConfirmation(
            "Delete inactive chats, saved context copies and Inky Auto hints aged " & days.ToString() & " days or more?",
            "Shorten and delete", "Cancel") <> 1 Then Return
        Try
            My.Settings.WordChatRetentionDays = days
            My.Settings.Save()
        Catch ex As System.Exception
            My.Settings.WordChatRetentionDays = current
            Throw
        End Try
        WordHintStore.Cleanup(days)
        For Each chat In Globals.ThisAddIn.DocumentChatSessions()
            If chat.ChatLifetimeEnded Then Continue For
            If chat._recentButton IsNot Nothing Then chat._recentButton.Text = "Recent chats · " & chat.HistoryPeriod()
            chat._chatView?.RefreshView()
        Next
    End Sub

    Private _continuedKey As System.String
    Private _continuedStamp As System.Int64
    Private _recentButton As System.Windows.Forms.Button

    Private Function HistoryPeriod() As System.String
        Dim days = RetentionDays
        Return days.ToString() & If(days = 1, " day", " days")
    End Function

    Private Function ReadyForHistory() As System.Boolean
        Return Not ChatLifetimeEnded AndAlso Not _endingDocumentChat AndAlso Not _changingHost AndAlso
            Not _changingContext AndAlso btnSend.Enabled AndAlso btnLoadContext.Enabled AndAlso Not _chatStarting
    End Function

    Private Function AvailableWordChats(Optional includeCurrent As System.Boolean = False) As System.Collections.Generic.List(Of ChatCopy)
        Dim sessions = Globals.ThisAddIn.DocumentChatSessions()
        Dim earlier As New System.Collections.Generic.List(Of ChatCopy)()
        If Not CollectChatHistory(sessions, earlier) Then Throw New System.IO.IOException("Word chat history is unavailable.")
        Dim copies As New System.Collections.Generic.List(Of ChatCopy)()
        For Each chat As frmAIChat In sessions
            If (chat Is Me AndAlso Not includeCurrent) OrElse chat.ChatLifetimeEnded OrElse Not chat._hasConversation Then Continue For
            copies.Add(New ChatCopy(chat._chatSettings, If(chat Is Me, "Current", "Open"), chat._documentName, False, chat.txtChatHistory.Text, chat._snapshot))
        Next
        copies.Sort(Function(a, b) b.Modified.CompareTo(a.Modified))
        earlier.Sort(Function(a, b) b.Modified.CompareTo(a.Modified))
        copies.AddRange(earlier)
        Return copies
    End Function

    Private Sub ShowRecentWordChats()
        If Not ReadyForHistory() Then Return
        Dim menu As New System.Windows.Forms.ContextMenuStrip()
        Try
            Dim copies = AvailableWordChats(includeCurrent:=True)
            If Not ReadyForHistory() Then
                menu.Dispose()
                Return
            End If
            copies.Sort(Function(a, b) b.Modified.CompareTo(a.Modified))
            menu.Items.Add(New System.Windows.Forms.ToolStripMenuItem("Word chats and text context · " & HistoryPeriod()) With {.Enabled = False})
            For Each copy In copies
                Dim source As ChatCopy = copy
                Dim current = source.IsOpen AndAlso source.Key = _storageKey
                Dim row As New System.Windows.Forms.ToolStripMenuItem(source.Description().Replace("&", "&&")) With {
                    .Checked = current}
                If Not current AndAlso Not source.Legacy AndAlso Not IsExpired(source.Modified, System.DateTime.UtcNow, RetentionDays) AndAlso
                   Not System.String.IsNullOrWhiteSpace(source.Transcript) Then
                    If If(source.IsOpen, source.LiveContext IsNot Nothing AndAlso source.LiveContext.Sources().Count > 0,
                          HasEarlierText(source.Key)) Then
                        Dim withText As New System.Windows.Forms.ToolStripMenuItem("Continue with saved text context")
                        AddHandler withText.Click, Sub() ContinueWordChat(source, True)
                        row.DropDownItems.Add(withText)
                    End If
                    Dim only As New System.Windows.Forms.ToolStripMenuItem("Continue with chat only")
                    AddHandler only.Click, Sub() ContinueWordChat(source, False)
                    row.DropDownItems.Add(only)
                    row.DropDownItems.Add(New System.Windows.Forms.ToolStripSeparator())
                End If
                Dim remove As New System.Windows.Forms.ToolStripMenuItem("Delete saved chat…")
                AddHandler remove.Click, Sub() DeleteWordChats({source}, False)
                row.DropDownItems.Add(remove)
                menu.Items.Add(row)
            Next
            If copies.Count = 0 Then menu.Items.Add(New System.Windows.Forms.ToolStripMenuItem("No recent chats") With {.Enabled = False})
            menu.Items.Add(New System.Windows.Forms.ToolStripSeparator())
            Dim deleteAll As New System.Windows.Forms.ToolStripMenuItem("Delete all Word chats…") With {.Enabled = copies.Count > 0}
            AddHandler deleteAll.Click, Sub() DeleteWordChats(copies.ToArray(), True)
            menu.Items.Add(deleteAll)
            menu.Items.Add(New System.Windows.Forms.ToolStripSeparator())
            Dim append As New System.Windows.Forms.ToolStripMenuItem("Import chat…")
            AddHandler append.Click, AddressOf ImportPreviousChat
            menu.Items.Add(append)
            Dim retain As New System.Windows.Forms.ToolStripMenuItem("Keep for " & HistoryPeriod() & "…")
            AddHandler retain.Click, Sub() EditHistoryPeriod()
            menu.Items.Add(retain)
            ' A submenu click can be dispatched after the parent has closed.
            AddHandler menu.Closed, Sub() ReleaseHistoryMenu(menu)
            Using scope As System.IDisposable = ChatDialogScope()
                menu.Show(_chatFrame, New System.Drawing.Point(4, _chatFrame.Font.Height * 3),
                          System.Windows.Forms.ToolStripDropDownDirection.BelowRight)
            End Using
        Catch ex As System.Exception
            menu.Dispose()
            TraceWordPlan("Recent chats: " & ex.GetType().Name)
            ChatMessage("Word could not open recent chats. Please try again.")
        End Try
    End Sub

    Private Shared Function SameWordCopy(left As ChatCopy, right As ChatCopy) As System.Boolean
        Return left.Key = right.Key AndAlso left.Legacy = right.Legacy AndAlso left.IsOpen = right.IsOpen AndAlso
            left.Modified = right.Modified AndAlso SameHistoryText(left.Transcript, right.Transcript) AndAlso
            SameHistoryText(left.Prompt, right.Prompt) AndAlso SameHistoryText(left.Html, right.Html)
    End Function

    Private Sub DeleteWordChats(targets As ChatCopy(), all As System.Boolean)
        If targets.Length = 0 OrElse Not ReadyForHistory() Then Return
        Try
            Dim question = If(all, "Delete all listed Word conversations (" & targets.Length.ToString() & "), including open chats?",
                              "Delete this Word chat?" & System.Environment.NewLine & targets(0).Description())
            If ChatConfirmation(question & System.Environment.NewLine &
                "This permanently removes the history and its saved context copies. Original files and unsent drafts are kept.",
                If(all, "Delete all", "Delete"), "Cancel") <> 1 Then Return
            If Not ReadyForHistory() Then Return

            ' A modal confirmation pumps Office events. Recheck identities after it,
            ' including Save As, recently opened documents and in-flight requests.
            Dim fresh = AvailableWordChats(includeCurrent:=True)
            Dim sessions = Globals.ThisAddIn.DocumentChatSessions()
            For Each target In targets
                Dim expected = target
                If Not fresh.Exists(Function(item) SameWordCopy(expected, item)) Then
                    ChatMessage("The chat list changed. Open Recent chats again before deleting.")
                    Return
                End If
                For Each chat In sessions
                    If chat.ChatLifetimeEnded OrElse chat._storageKey <> target.Key Then Continue For
                    If Not target.IsOpen OrElse Not chat.ReadyForHistory() OrElse Not chat._hasConversation Then
                        ChatMessage("A Word chat is busy or has changed. Please try again when it is ready.")
                        Return
                    End If
                Next
            Next

            Dim failures As System.Int32 = 0
            For Each target In targets
                Try
                    If target.IsOpen Then
                        For Each chat In sessions
                            If chat.ChatLifetimeEnded OrElse chat._storageKey <> target.Key Then Continue For
                            ClearWordStorage(chat._chatSettings, False, chat._temporaryStorage)
                            chat.ResetWordTranscript()
                            chat.ClearLoadedContextOnly()
                            chat.ClearLoadedIndexOnly()
                            chat._contextRestoreFailed = False
                            chat.UpdateLoadContextButtonText()
                            chat.UpdatePersistContextTooltip()
                        Next
                    Else
                        Dim settings = If(target.Legacy, My.Settings,
                            New Global.Red_Ink_for_Word.My.MySettings() With {.SettingsKey = target.Key})
                        ClearWordStorage(settings, target.Legacy, False)
                    End If
                Catch ex As System.Exception
                    failures += 1
                    TraceWordPlan("Word chat deletion: " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
                End Try
            Next
            If failures > 0 Then ChatMessage("Word could not fully delete " & failures.ToString() &
                " chat(s) and their saved context. Check Recent chats and try again.")
        Catch ex As System.Exception
            TraceWordPlan("Word chat selection: " & ex.GetType().Name)
            ChatMessage("Word could not verify the chat list. Please reopen Recent chats.")
        End Try
    End Sub

    Private Function HasEarlierText(key As System.String) As System.Boolean
        ' Avoid opening every protected text file to populate a menu.
        Return System.IO.File.Exists(SnapshotPath(key))
    End Function

    Private Sub ReleaseHistoryMenu(menu As System.Windows.Forms.ContextMenuStrip)
        If _chatFrame.IsHandleCreated AndAlso Not _chatFrame.IsDisposed Then
            Try
                _chatFrame.BeginInvoke(New System.Action(Sub() menu.Dispose()))
                Return
            Catch ex As System.InvalidOperationException
                TraceWordPlan("Chat menu closing: " & ex.GetType().Name)
            End Try
        End If
        menu.Dispose()
    End Sub

    Private Sub EditHistoryPeriod()
        If Not ReadyForHistory() Then Return
        Try
            ChangeRetentionDays()
        Catch ex As System.Exception
            TraceWordPlan("Chat retention: " & ex.GetType().Name)
            ChatMessage("Word could not update the retention period.")
        End Try
    End Sub

    ' Settings can normalise XML line endings. Preserve other whitespace exactly.
    Private Shared Function SameHistoryText(a As System.String, b As System.String) As System.Boolean
        Return System.String.Equals(If(a, "").Replace(Microsoft.VisualBasic.vbCrLf, Microsoft.VisualBasic.vbLf),
                                    If(b, "").Replace(Microsoft.VisualBasic.vbCrLf, Microsoft.VisualBasic.vbLf), System.StringComparison.Ordinal)
    End Function

    ' The active document's key will be reused, so flushing it alone would lose
    ' the previous conversation. Publish a separate key before touching the UI.
    Private Function SaveCurrentWordChat() As System.Boolean
        If Not _hasConversation Then Return True
        Try
            Dim stamp = _chatSettings.WordChatModifiedUtc
            Dim now = System.DateTime.UtcNow
            If stamp <= 0 OrElse stamp > now.Ticks OrElse IsExpired(stamp, now, RetentionDays) Then stamp = now.Ticks
            Dim transcript = txtChatHistory.Text
            Dim html = If(_modernTranscript AndAlso _htmlQueue.Count > 0, System.String.Concat(_htmlQueue), _chatSettings.LastChatHistoryHtml)
            Dim prompt = _chatSettings.LastPromptChat
            If System.String.IsNullOrWhiteSpace(transcript) AndAlso System.String.IsNullOrWhiteSpace(html) Then Return True
            If _contextRestoreFailed Then
                _snapshot = ReadChatText(_storageKey)
                _contextRestoreFailed = False
            End If
            If _continuedKey IsNot Nothing AndAlso stamp = _continuedStamp AndAlso _continuedKey <> _storageKey Then
                Dim prior As New Global.Red_Ink_for_Word.My.MySettings() With {.SettingsKey = _continuedKey}
                If prior.WordChatModifiedUtc = stamp AndAlso SameHistoryText(prior.LastChatHistory, transcript) AndAlso
                   SameHistoryText(prior.LastPromptChat, prompt) AndAlso SameHistoryText(prior.LastChatHistoryHtml, html) Then
                    If _snapshot.Sources().Count = 0 OrElse SameTextSources(ReadChatText(_continuedKey), _snapshot) Then Return True
                End If
            End If
            Dim key = "Draft_" & System.Guid.NewGuid().ToString("N")
            Dim saved As New Global.Red_Ink_for_Word.My.MySettings() With {
                .SettingsKey = key, .WordChatCaption = _documentName, .WordChatModifiedUtc = stamp,
                .LastChatHistory = transcript, .LastChatHistoryHtml = html, .LastPromptChat = prompt}
            WriteChatText(key, _snapshot)
            saved.Save()
            Dim check As New Global.Red_Ink_for_Word.My.MySettings() With {.SettingsKey = key}
            If check.WordChatModifiedUtc <> stamp OrElse Not SameHistoryText(check.LastChatHistory, transcript) OrElse
               Not SameHistoryText(check.LastChatHistoryHtml, html) OrElse Not SameHistoryText(check.LastPromptChat, prompt) OrElse
               Not SameTextSources(ReadChatText(key), _snapshot) Then Throw New System.IO.InvalidDataException("Chat save verification.")
            _continuedKey = key
            _continuedStamp = stamp
            Return True
        Catch ex As System.Exception
            TraceWordPlan("Word chat switch save: " & ex.GetType().Name)
            ChatMessage("Word could not save the current chat and its text context. This chat is still open. Please try again.")
            Return False
        End Try
    End Function

    Private Shared Function SameTextSources(a As ChatText, b As ChatText) As System.Boolean
        Dim first = a.Sources()
        Dim second = b.Sources()
        If first.Count <> second.Count Then Return False
        For i As System.Int32 = 0 To first.Count - 1
            If Not System.String.Equals(first(i).Name, second(i).Name, System.StringComparison.Ordinal) OrElse
               Not System.String.Equals(first(i).Body, second(i).Body, System.StringComparison.Ordinal) Then Return False
        Next
        Return True
    End Function

    Private Sub ContinueWordChat(source As ChatCopy, includeContext As System.Boolean)
        If Not ReadyForHistory() OrElse source Is Nothing OrElse source.Legacy Then Return
        btnSend.Enabled = False
        btnClear.Enabled = False
        btnLoadContext.Enabled = False
        Try
            If IsExpired(source.Modified, System.DateTime.UtcNow, RetentionDays) OrElse Not SourceStillAvailable(source) Then
                ChatMessage("This conversation has changed or expired. Open Recent chats again.")
                Return
            End If
            Dim attached As New System.Collections.Generic.List(Of TextSource)()
            If includeContext Then
                attached = If(source.LiveContext, ReadChatText(source.Key)).Sources()
                If attached.Count = 0 Then
                    ChatMessage("The saved text is no longer available. You can still choose Continue with chat only.")
                    Return
                End If
            End If
            If Not SaveCurrentWordChat() OrElse ChatLifetimeEnded Then Return

            ' Only copy historical text. Document identity, permission switches,
            ' agent files and the unsent input stay local. Never delete a persisted index.
            Dim text = source.Transcript
            Dim fragment = source.Html
            If System.String.IsNullOrWhiteSpace(fragment) Then
                fragment = "<div class='msg system'><span class='content' style='white-space:pre-wrap'>" & HtmlEncode(text) & "</span></div>"
            End If
            Dim nextContext As New ChatText With {.OwnSources = True, .Files = attached.ToArray()}
            Dim previous As New ChatCopy(_chatSettings, "Open", _documentName, False)
            Try
                WriteChatText(_storageKey, nextContext)
                _chatSettings.WordChatModifiedUtc = source.Modified
                _chatSettings.WordChatCaption = _documentName
                _chatSettings.LastChatHistory = text
                _chatSettings.LastChatHistoryHtml = fragment
                _chatSettings.LastPromptChat = source.Prompt
                If Not _temporaryStorage Then _chatSettings.Save()
            Catch ex As System.Exception
                _chatSettings.WordChatModifiedUtc = previous.Modified
                _chatSettings.LastChatHistory = previous.Transcript
                _chatSettings.LastChatHistoryHtml = previous.Html
                _chatSettings.LastPromptChat = previous.Prompt
                Try
                    WriteChatText(_storageKey, _snapshot)
                    If Not _temporaryStorage Then _chatSettings.Save()
                Catch rollback As System.Exception
                    TraceWordPlan("Chat storage rollback: " & rollback.GetType().Name)
                End Try
                Throw
            End Try
            _chatHistory.Clear()
            _chatHistory.Add(("history", text))
            txtChatHistory.Text = text
            _lastFailureText = Nothing
            _missedOccurrences = Nothing
            ClearRecentWordChangeHistory()
            _lastActionStart = -1
            _lastActionEnd = -1
            PreceedingNewline = System.Environment.NewLine
            _hasConversation = True
            _continuedKey = If(source.IsOpen, Nothing, source.Key)
            _continuedStamp = source.Modified
            If _modernTranscript AndAlso _chatView.Active Then
                _htmlQueue.Clear()
                _htmlQueue.Add(fragment)
                _chatView.Post(New With {.wordTranscript = fragment})
            Else
                ClearChatHtml()
                AppendHtml(fragment)
            End If
            If _loadedContextDocuments.Count > 0 OrElse Not System.String.IsNullOrEmpty(_loadedContextContent) Then
                _loadedContextDocuments.Clear()
                RebuildLoadedContextContent()
                _loadedContextPath = Nothing
                _cachedLoadedContextPath = Nothing
            End If
            _loadedIndexSourcePath = Nothing
            _loadedIndexDisplayName = Nothing
            _cachedLoadedIndexPath = Nothing
            _cachedLoadedIndexDisplayName = Nothing
            _snapshot = nextContext
            _contextRestoreFailed = False
            If attached.Count > 0 Then AttachChatSources(attached)
            UpdateLoadContextButtonText()
        Catch ex As System.Exception
            TraceWordPlan("Word chat switch: " & ex.GetType().Name)
            ChatMessage("Word could not finish restoring this conversation and its text context. Check Recent chats before continuing.")
        Finally
            If Not ChatLifetimeEnded Then
                btnSend.Enabled = True
                btnClear.Enabled = True
                btnLoadContext.Enabled = True
            End If
        End Try
    End Sub

    Private Function SourceStillAvailable(source As ChatCopy) As System.Boolean
        If source.IsOpen Then
            For Each chat In Globals.ThisAddIn.DocumentChatSessions()
                If chat IsNot Me AndAlso Not chat.ChatLifetimeEnded AndAlso chat._storageKey = source.Key AndAlso
                   chat._hasConversation AndAlso chat._chatSettings.WordChatModifiedUtc = source.Modified AndAlso
                   SameHistoryText(chat.txtChatHistory.Text, source.Transcript) Then Return True
            Next
            Return False
        End If
        If source.Legacy Then Return My.Settings.WordChatModifiedUtc = source.Modified
        Dim stored As New Global.Red_Ink_for_Word.My.MySettings() With {.SettingsKey = source.Key}
        Return stored.WordChatModifiedUtc = source.Modified AndAlso HasChatData(stored)
    End Function

    Private Function ChooseChat() As ChatCopy
        Do
            Dim copies = AvailableWordChats()
            Dim items As New System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.SelectionItem)()
            For i As System.Int32 = 0 To copies.Count - 1
                items.Add(New Global.SharedLibrary.SharedLibrary.SharedMethods.SelectionItem(copies(i).Description(), i + 1))
            Next
            If items.Count = 0 Then items.Add(New Global.SharedLibrary.SharedLibrary.SharedMethods.SelectionItem("No other chats available.", 0))
            Dim selected As System.Int32 = Global.SharedLibrary.SharedLibrary.SharedMethods.SelectValueWithButtons(
                items, 0, "Choose a chat to append to " & _documentName & ". You can include its saved text context. The original stays unchanged.", "Import chat…",
                ChatDialogOwner(),
                "Keep for " & RetentionDays.ToString() & If(RetentionDays = 1, " day…", " days…"), -1, "Select")
            If ChatLifetimeEnded Then Return Nothing
            If selected = -1 Then
                ChangeRetentionDays()
            ElseIf selected > 0 AndAlso selected <= copies.Count Then
                Return copies(selected - 1)
            Else
                Return Nothing
            End If
        Loop While Not ChatLifetimeEnded
        Return Nothing
    End Function

    Private Function CanImportLegacyContext() As System.Boolean
        If Not My.Settings.ChatPersistContext AndAlso System.String.IsNullOrEmpty(My.Settings.ChatContextPath) Then Return False
        Return Not HasLoadedIndex() AndAlso System.String.IsNullOrEmpty(_loadedContextContent) AndAlso
            System.String.IsNullOrEmpty(_chatSettings.ChatContextPath) AndAlso
            Not System.IO.File.Exists(ChatStorageFile(PersistedContextFileName)) AndAlso
            Not System.IO.File.Exists(ChatStorageFile(PersistedIndexFileName))
    End Function

    Private Async Function ImportLegacyContextAsync() As System.Threading.Tasks.Task
        If Not CanImportLegacyContext() Then Return
        Dim copied As New System.Collections.Generic.List(Of System.String)()
        Try
            If My.Settings.ChatPersistContext Then
                For Each fileName As System.String In {PersistedContextFileName, PersistedIndexFileName}
                    Dim source As System.String = System.IO.Path.Combine(GetRedInkStorageDirectoryPath(), fileName)
                    If Not System.IO.File.Exists(source) Then Continue For
                    Dim destination As System.String = ChatStorageFile(fileName)
                    System.IO.File.Copy(source, destination, False)
                    copied.Add(destination)
                Next
            End If
        Catch ex As System.Exception
            For Each destination As System.String In copied
                System.IO.File.Delete(destination)
            Next
            Throw
        End Try
        _chatSettings.ChatContextPath = My.Settings.ChatContextPath
        _chatSettings.ChatPersistContext = My.Settings.ChatPersistContext
        SaveDocumentChat()
        _isUpdatingPersistContextCheckbox = True
        chkPersistContext.Checked = _chatSettings.ChatPersistContext
        _isUpdatingPersistContextCheckbox = False
        Await RestoreLoadedContextAsync()
        If Not ChatLifetimeEnded Then
            UpdateLoadContextButtonText()
            UpdatePersistContextTooltip()
        End If
    End Function

    Private Async Sub ImportPreviousChat(sender As System.Object, e As System.EventArgs)
        If ChatLifetimeEnded OrElse Not btnSend.Enabled OrElse Not btnLoadContext.Enabled OrElse _changingContext Then Return
        btnSend.Enabled = False
        btnClear.Enabled = False
        btnLoadContext.Enabled = False
        Try
            Dim source As ChatCopy
            Dim wasTopMost As System.Boolean = Me.TopMost
            Try
                Me.TopMost = False
                source = ChooseChat()
            Finally
                If Not ChatLifetimeEnded Then Me.TopMost = wasTopMost
            End Try
            If source Is Nothing OrElse ChatLifetimeEnded Then Return
            Dim action As System.String = If(_hasConversation, "Append", "Import")
            If ChatConfirmation(
                action & " the conversation and its last prompt from " & source.Title & " into " & _documentName &
                "? Future messages can use this history. Your draft, permissions and Word target stay unchanged.",
                action, "Cancel") <> 1 Then Return
            Dim includeContext As System.Boolean = source.Legacy AndAlso CanImportLegacyContext() AndAlso
                ChatConfirmation(
                    "Also attach the previous shared chat's context to this document?", "Include context", "Chat only") = 1
            If ChatLifetimeEnded Then Return
            If Not source.IsOpen AndAlso IsExpired(source.Modified, System.DateTime.UtcNow, RetentionDays) Then
                ChatMessage("The selected chat has expired.")
                Return
            End If
            Dim attached As New System.Collections.Generic.List(Of TextSource)()
            If Not source.Legacy Then
                Try
                    attached = If(source.LiveContext, ReadChatText(source.Key)).Sources()
                Catch ex As System.Exception
                    TraceWordPlan("Cannot import chat context: " & ex.GetType().Name)
                    If ChatConfirmation("Text context is unavailable. Import only the chat?", "Chat only", "Cancel") <> 1 Then Return
                End Try
                If attached.Count > 0 AndAlso ChatConfirmation(
                    "Also include the saved text as read-only context for future messages? The active document remains the editing target.",
                    "Include text context", "Chat only") <> 1 Then attached.Clear()
                If ChatLifetimeEnded Then Return
            End If
            If Not SourceStillAvailable(source) Then
                ChatMessage("This conversation has changed or is no longer available. Open Import chat again.")
                Return
            End If
            If source.Transcript.Length = 0 AndAlso source.Html.Length = 0 AndAlso source.Prompt.Length = 0 AndAlso Not includeContext Then
                ChatMessage("This entry contains only context. No conversation was copied.")
                Return
            End If
            If Not SaveCurrentWordChat() OrElse ChatLifetimeEnded Then Return
            If source.Transcript.Length > 0 OrElse source.Html.Length > 0 Then
                Dim previousHtml As System.String = If(_hasConversation, _chatSettings.LastChatHistoryHtml, "")
                If Not _hasConversation Then
                    _chatHistory.Clear()
                    txtChatHistory.Clear()
                    ClearChatHtml()
                End If
                Dim heading As System.String = "[Imported · " & source.Title & "]"
                Dim quoted As System.String = heading & System.Environment.NewLine & source.Transcript
                _chatHistory.Add(("history", quoted))
                AppendToChatHistory(System.Environment.NewLine & quoted & System.Environment.NewLine)
                PreceedingNewline = System.Environment.NewLine
                Dim fragment As System.String = "<div class='msg system'>" & HtmlEncode(heading) & "</div>" &
                    If(source.Html.Length > 0, source.Html, "<div style='white-space:pre-wrap'>" & HtmlEncode(source.Transcript) & "</div>")
                _chatSettings.LastChatHistoryHtml = previousHtml & fragment
                AppendHtml(fragment)
            End If
            If source.Prompt.Length > 0 Then _chatSettings.LastPromptChat = source.Prompt
            MarkChatModified()
            If _hasConversation Then _chatSettings.LastChatHistory = BoundedTranscript()
            SaveDocumentChat()
            PersistChatHtml()
            If attached.Count > 0 Then
                AttachChatSources(attached)
                CaptureChatText()
            End If
            If includeContext Then Await ImportLegacyContextAsync()
        Catch ex As System.Exception
            If Not ChatLifetimeEnded Then ShowWordChatOperationError("Import", ex, "Could not finish the import. Check the conversation and attached context.")
        Finally
            _isUpdatingPersistContextCheckbox = False
            If Not ChatLifetimeEnded Then
                btnSend.Enabled = True
                btnClear.Enabled = True
                btnLoadContext.Enabled = True
            End If
        End Try
    End Sub
End Class
