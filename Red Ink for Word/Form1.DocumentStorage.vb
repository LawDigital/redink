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
            If nextSettings.WordChatModifiedUtc <= 0 Then nextSettings.WordChatModifiedUtc = System.DateTime.UtcNow.Ticks
            nextSettings.Save()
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
        Friend ReadOnly Title As System.String
        Friend ReadOnly Transcript As System.String
        Friend ReadOnly Html As System.String
        Friend ReadOnly Prompt As System.String
        Friend ReadOnly Modified As System.Int64
        Friend ReadOnly Legacy As System.Boolean
        Friend ReadOnly IsOpen As System.Boolean

        Friend Sub New(settings As Global.Red_Ink_for_Word.My.MySettings, origin As System.String,
                       caption As System.String, previousVersion As System.Boolean,
                       Optional liveText As System.String = Nothing)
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
        Dim importButton As New System.Windows.Forms.Button() With {.Text = "Import chat ...", .AutoSize = True, .Enabled = btnSend.Enabled}
        AddHandler importButton.Click, AddressOf ImportPreviousChat
        AddHandler btnSend.EnabledChanged, Sub() importButton.Enabled = btnSend.Enabled
        _contextToolTip.SetToolTip(importButton, "Copy an open or earlier conversation, or change how long Word keeps chats.")
        _contextToolTip.SetToolTip(btnExit, "Hide this view. Open Chat in this document to resume. Pending requests continue.")
        _contextToolTip.SetToolTip(btnClear, "Clear this document's conversation.")
        pnlButtons.Controls.Add(importButton)
    End Sub

    Private Shared Sub ChangeRetentionDays()
        Dim current As System.Int32 = RetentionDays
        Dim answer As System.String = Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomInputBox(
            "Keep inactive Word chats for how many days after the last change? This applies to all documents, including the previous shared chat. Default 3.",
            "Word chat history", True, current.ToString(System.Globalization.CultureInfo.InvariantCulture))
        If System.String.IsNullOrWhiteSpace(answer) Then Return
        Dim days As System.Int32
        If Not System.Int32.TryParse(answer.Trim(), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, days) OrElse days < 1 Then
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Enter a positive whole number of days.")
            Return
        End If
        If days = current Then Return
        If days < current AndAlso Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomYesNoBox(
            "Delete inactive chats and their saved context copies that have not changed in " & days.ToString() & " days or more?",
            "Shorten and delete", "Cancel") <> 1 Then Return
        Try
            My.Settings.WordChatRetentionDays = days
            My.Settings.Save()
        Catch ex As System.Exception
            My.Settings.WordChatRetentionDays = current
            Throw
        End Try
    End Sub

    Private Function ChooseChat() As ChatCopy
        Do
            Dim sessions As frmAIChat() = Globals.ThisAddIn.DocumentChatSessions()
            Dim earlier As New System.Collections.Generic.List(Of ChatCopy)()
            If Not CollectChatHistory(sessions, earlier) Then
                Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Word could not read or maintain all chat history. Please try again.")
                Return Nothing
            End If
            Dim copies As New System.Collections.Generic.List(Of ChatCopy)()
            For Each chat As frmAIChat In sessions
                If chat Is Me OrElse chat.ChatLifetimeEnded OrElse Not chat._hasConversation Then Continue For
                copies.Add(New ChatCopy(chat._chatSettings, "Open", chat._documentName, False, chat.txtChatHistory.Text))
            Next
            copies.Sort(Function(a, b) b.Modified.CompareTo(a.Modified))
            earlier.Sort(Function(a, b) b.Modified.CompareTo(a.Modified))
            copies.AddRange(earlier)
            Dim items As New System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.SelectionItem)()
            For i As System.Int32 = 0 To copies.Count - 1
                items.Add(New Global.SharedLibrary.SharedLibrary.SharedMethods.SelectionItem(copies(i).Description(), i + 1))
            Next
            If items.Count = 0 Then items.Add(New Global.SharedLibrary.SharedLibrary.SharedMethods.SelectionItem("No other chats available.", 0))
            Dim selected As System.Int32 = Global.SharedLibrary.SharedLibrary.SharedMethods.SelectValue(
                items, 0, "Copy a conversation into " & _documentName & ". The original stays unchanged.", "Import chat ...",
                Global.SharedLibrary.SharedLibrary.SharedMethods.ResolveSameThreadDialogOwner(),
                "Keep for " & RetentionDays.ToString() & If(RetentionDays = 1, " day…", " days…"), -1)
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
        Dim wasTopMost As System.Boolean = Me.TopMost
        btnSend.Enabled = False
        btnClear.Enabled = False
        btnLoadContext.Enabled = False
        Try
            Me.TopMost = False
            Dim source As ChatCopy = ChooseChat()
            If source Is Nothing OrElse ChatLifetimeEnded Then Return
            Dim action As System.String = If(_hasConversation, "Append", "Import")
            If Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomYesNoBox(
                action & " the conversation and its last prompt from " & source.Title & " into " & _documentName &
                "? Future messages can use this history. Your draft, permissions and Word target stay unchanged.",
                action, "Cancel") <> 1 Then Return
            Dim includeContext As System.Boolean = source.Legacy AndAlso CanImportLegacyContext() AndAlso
                Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomYesNoBox(
                    "Also attach the previous shared chat's context to this document?", "Include context", "Chat only") = 1
            If ChatLifetimeEnded Then Return
            If Not source.IsOpen AndAlso IsExpired(source.Modified, System.DateTime.UtcNow, RetentionDays) Then
                Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("The selected chat has expired.")
                Return
            End If
            If source.Transcript.Length = 0 AndAlso source.Html.Length = 0 AndAlso source.Prompt.Length = 0 AndAlso Not includeContext Then
                Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("This entry contains only context. No conversation was copied.")
                Return
            End If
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
            If includeContext Then Await ImportLegacyContextAsync()
        Catch ex As System.Exception
            If Not ChatLifetimeEnded Then ShowWordChatOperationError("Import", ex, "Could not finish the import. Check the conversation and attached context.")
        Finally
            _isUpdatingPersistContextCheckbox = False
            If Not ChatLifetimeEnded Then
                Me.TopMost = wasTopMost
                btnSend.Enabled = True
                btnClear.Enabled = True
                btnLoadContext.Enabled = True
            End If
        End Try
    End Sub
End Class
