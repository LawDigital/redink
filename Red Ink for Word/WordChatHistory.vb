' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: WordChatHistory.vb
' Purpose:
'   Find earlier Word conversations and expire inactive history by content age.
' Architecture:
'   Extend the existing user settings in a separate partial. Use one settings
'   key per saved document or unsaved session. Never use an archive key to edit Word.
' =============================================================================

Option Strict On
Option Explicit On
Option Infer On

Namespace My
    Partial Friend NotInheritable Class MySettings
        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("3")>
        Public Property WordChatRetentionDays As System.Int32
            Get
                Return CInt(Me(NameOf(WordChatRetentionDays)))
            End Get
            Set(value As System.Int32)
                Me(NameOf(WordChatRetentionDays)) = value
            End Set
        End Property

        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("0")>
        Public Property WordChatModifiedUtc As System.Int64
            Get
                Return CLng(Me(NameOf(WordChatModifiedUtc)))
            End Get
            Set(value As System.Int64)
                Me(NameOf(WordChatModifiedUtc)) = value
            End Set
        End Property

        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("")>
        Public Property WordChatCaption As System.String
            Get
                Return CStr(Me(NameOf(WordChatCaption)))
            End Get
            Set(value As System.String)
                Me(NameOf(WordChatCaption)) = value
            End Set
        End Property
    End Class
End Namespace

Partial Public Class ThisAddIn
    Private WithEvents _chatCleanup As System.Windows.Forms.Timer

    Private Sub StartChatCleanup() Handles Me.Startup
        _chatCleanup = New System.Windows.Forms.Timer() With {.Interval = 15000}
        _chatCleanup.Start()
    End Sub

    Private Sub StopChatCleanup() Handles Me.Shutdown, Application.Quit
        If _chatCleanup Is Nothing Then Return
        _chatCleanup.Stop()
        _chatCleanup.Dispose()
        _chatCleanup = Nothing
    End Sub

    Private Sub ChatCleanupTick(sender As System.Object, e As System.EventArgs) Handles _chatCleanup.Tick
        _chatCleanup.Interval = 900000
        If Not IsHostModelessClosing AndAlso Not _wordHostShuttingDown Then
            WordHintStore.Cleanup(frmAIChat.AutoHistoryDays)
            frmAIChat.CollectChatHistory(_wordChats.ToArray(), Nothing)
        End If
    End Sub

    Friend Function DocumentChatSessions() As frmAIChat()
        Return _wordChats.ToArray()
    End Function
End Class

Partial Public Class frmAIChat
    Private _hasConversation As System.Boolean
    Private _endingDocumentChat As System.Boolean
    Private _changingContext As System.Boolean
    Private Shared _collectingHistory As System.Boolean
    Private Shared ReadOnly ChatKeyPattern As New System.Text.RegularExpressions.Regex(
        "\A(?:Chat_[0-9A-F]{64}|Draft_[0-9a-f]{32})\z", System.Text.RegularExpressions.RegexOptions.CultureInvariant)

    ' The transcript and the active editing scope stay separate. A snapshot never supplies a Word range.
    Private Const SnapshotFile As System.String = "redink-wordchat-text.bin"
    Private Shared ReadOnly SnapshotEntropy As System.Byte() = System.Text.Encoding.UTF8.GetBytes("RedInk.WordChat.Text.1")
    Private _snapshot As New ChatText()

    Friend NotInheritable Class TextSource
        Public Property Name As System.String
        Public Property Body As System.String
    End Class

    Friend NotInheritable Class ChatText
        ' A restored conversation has explicitly chosen its own text sources.
        ' An empty choice must also survive a restart with persisted files.
        Public Property OwnSources As System.Boolean
        Public Property Scope As System.String = ""
        Public Property Excerpts As System.String = ""
        Public Property Files As TextSource() = New TextSource() {}

        Friend Function Sources() As System.Collections.Generic.List(Of TextSource)
            Dim result As New System.Collections.Generic.List(Of TextSource)()
            If Not System.String.IsNullOrWhiteSpace(Scope) Then result.Add(New TextSource With {.Name = "Previous Word document or selection (read-only)", .Body = Scope})
            If Not System.String.IsNullOrWhiteSpace(Excerpts) Then result.Add(New TextSource With {.Name = "Earlier excerpts (read-only)", .Body = Excerpts})
            result.AddRange(Files)
            Return result
        End Function
    End Class

    Private Shared Function SnapshotPath(key As System.String) As System.String
        If Not ChatKeyPattern.IsMatch(key) Then Throw New System.ArgumentException()
        Return System.IO.Path.Combine(GetRedInkStorageDirectoryPath(), key & "_" & SnapshotFile)
    End Function

    Private Shared Function ReadChatText(key As System.String) As ChatText
        Dim path = SnapshotPath(key)
        If Not System.IO.File.Exists(path) Then Return New ChatText()
        Dim raw = System.Security.Cryptography.ProtectedData.Unprotect(System.IO.File.ReadAllBytes(path), SnapshotEntropy,
            System.Security.Cryptography.DataProtectionScope.CurrentUser)
        Dim value = Newtonsoft.Json.JsonConvert.DeserializeObject(Of ChatText)(System.Text.Encoding.UTF8.GetString(raw),
            New Newtonsoft.Json.JsonSerializerSettings With {.MaxDepth = 6, .TypeNameHandling = Newtonsoft.Json.TypeNameHandling.None})
        If value Is Nothing OrElse value.Files Is Nothing Then Throw New System.IO.InvalidDataException()
        For Each entry In value.Files
            If entry Is Nothing OrElse entry.Body Is Nothing OrElse entry.Name Is Nothing Then Throw New System.IO.InvalidDataException()
        Next
        Return value
    End Function

    Private Shared Sub WriteChatText(key As System.String, value As ChatText)
        Dim path = SnapshotPath(key)
        Dim temp = path & ".tmp"
        Try
            If Not value.OwnSources AndAlso value.Sources().Count = 0 Then
                System.IO.File.Delete(path)
                Return
            End If
            Dim raw = System.Text.Encoding.UTF8.GetBytes(Newtonsoft.Json.JsonConvert.SerializeObject(value))
            Dim data = System.Security.Cryptography.ProtectedData.Protect(raw, SnapshotEntropy, System.Security.Cryptography.DataProtectionScope.CurrentUser)
            System.IO.File.WriteAllBytes(temp, data)
            If System.IO.File.Exists(path) Then
                System.IO.File.Replace(temp, path, Nothing)
            Else
                System.IO.File.Move(temp, path)
            End If
        Catch
            ' Do not let a previous selection or removed document appear as the current saved scope.
            If System.IO.File.Exists(path) Then System.IO.File.Delete(path)
            Throw
        Finally
            If System.IO.File.Exists(temp) Then System.IO.File.Delete(temp)
        End Try
    End Sub

    Private Sub CaptureChatText(Optional scope As System.String = Nothing, Optional excerpts As System.String = Nothing,
                                Optional clear As System.Boolean = False)
        If _chatSettings Is Nothing Then Return
        Try
            If clear Then
                _snapshot = New ChatText()
            Else
                If scope IsNot Nothing Then _snapshot.Scope = scope
                If excerpts IsNot Nothing Then _snapshot.Excerpts = excerpts
                Dim sources As New System.Collections.Generic.List(Of TextSource)()
                For Each doc In _loadedContextDocuments
                    sources.Add(New TextSource With {.Name = If(doc.FileName, "Context"), .Body = If(doc.Content, "")})
                Next
                If sources.Count = 0 AndAlso Not System.String.IsNullOrWhiteSpace(_loadedContextContent) Then
                    sources.Add(New TextSource With {.Name = "Context", .Body = _loadedContextContent})
                End If
                _snapshot.Files = sources.ToArray()
            End If
            If _changingContext Then _snapshot.OwnSources = False
            WriteChatText(_storageKey, _snapshot)
            _contextRestoreFailed = False
        Catch ex As System.Exception
            TraceWordPlan("Chat text context save failed: " & ex.GetType().Name)
            If Not ChatLifetimeEnded Then AppendSystemError("The text context could not be saved. Check your storage before closing this chat.")
        End Try
    End Sub

    Private Sub AttachChatSources(sources As System.Collections.Generic.IEnumerable(Of TextSource))
        For Each entry In sources
            If System.String.IsNullOrWhiteSpace(entry.Body) Then Continue For
            Dim duplicate As System.Boolean = False
            For Each doc In _loadedContextDocuments
                If System.String.Equals(doc.Content, entry.Body, System.StringComparison.Ordinal) Then
                    duplicate = True
                    Exit For
                End If
            Next
            If Not duplicate Then _loadedContextDocuments.Add(New ContextDocument(entry.Name, entry.Body))
        Next
        RebuildLoadedContextContent()
        _loadedContextPath = "(Saved chat text)"
        _cachedLoadedContextPath = _loadedContextPath
        UpdateLoadContextButtonText()
    End Sub

    Private Function RestoreChatSources() As System.Boolean
        If Not _hasConversation OrElse _snapshot.Files.Length = 0 OrElse HasLoadedIndex() OrElse
            Not System.String.IsNullOrWhiteSpace(_loadedContextContent) Then Return False
        AttachChatSources(_snapshot.Files)
        Return True
    End Function

    Private Shared ReadOnly Property RetentionDays As System.Int32
        Get
            Dim days As System.Int32 = My.Settings.WordChatRetentionDays
            Return If(days > 0, days, 3)
        End Get
    End Property

    Private Shared Function IsExpired(ticks As System.Int64, now As System.DateTime, days As System.Int32) As System.Boolean
        Return ticks > 0 AndAlso ticks <= now.Ticks AndAlso (now.Ticks - ticks) \ System.TimeSpan.TicksPerDay >= days
    End Function

    Private Sub ConversationChanged()
        _hasConversation = True
        MarkChatModified()
    End Sub

    Private Sub MarkChatModified()
        _chatSettings.WordChatModifiedUtc = System.DateTime.UtcNow.Ticks
        _chatSettings.WordChatCaption = _documentName
    End Sub

    ' A draft never reattaches by name. Only publish its conversation once Word
    ' actually closes the document, without temporary files, ranges or permissions.
    Private Sub ArchiveClosedDraft()
        If Not _temporaryStorage OrElse Not _hasConversation OrElse
           IsExpired(_chatSettings.WordChatModifiedUtc, System.DateTime.UtcNow, RetentionDays) Then Return
        Try
            Dim saved As New Global.Red_Ink_for_Word.My.MySettings() With {
                .SettingsKey = _storageKey, .WordChatCaption = _documentName,
                .WordChatModifiedUtc = _chatSettings.WordChatModifiedUtc,
                .LastChatHistory = txtChatHistory.Text, .LastChatHistoryHtml = _chatSettings.LastChatHistoryHtml,
                .LastPromptChat = _chatSettings.LastPromptChat}
            saved.Save()
        Catch ex As System.Exception
            TraceWordPlan("Cannot archive the unsaved document chat: " & ex.ToString())
        End Try
    End Sub

    Private Shared Function HasChatData(settings As Global.Red_Ink_for_Word.My.MySettings) As System.Boolean
        Return Not System.String.IsNullOrWhiteSpace(settings.LastChatHistory) OrElse
            Not System.String.IsNullOrWhiteSpace(settings.LastChatHistoryHtml)
    End Function

    Private Shared Function RecordFirstSeen(settings As Global.Red_Ink_for_Word.My.MySettings, now As System.DateTime) As System.Int64
        ' Earlier releases did not record a per-chat time. Stamp them once, not
        ' on every read and not from the modification date of all user settings.
        If settings.WordChatModifiedUtc <= 0 OrElse settings.WordChatModifiedUtc > now.Ticks Then
            settings.WordChatModifiedUtc = now.Ticks
            settings.Save()
        End If
        Return settings.WordChatModifiedUtc
    End Function

    Private Shared Function ScopedSectionPrefix() As System.String
        Dim group As System.String = TryCast(My.Settings.Context("GroupName"), System.String)
        If System.String.IsNullOrWhiteSpace(group) Then group = My.Settings.GetType().FullName
        Return System.Xml.XmlConvert.EncodeLocalName(group & ".")
    End Function

    ' The Word settings use the local, non-roaming provider. Only consider
    ' sections whose entire suffix matches a key this chat creates.
    Private Shared Function ChatKeys() As System.Collections.Generic.Dictionary(Of System.String, System.Int64)
        Dim keys As New System.Collections.Generic.Dictionary(Of System.String, System.Int64)(System.StringComparer.Ordinal)
        Dim config As System.Configuration.Configuration = System.Configuration.ConfigurationManager.OpenExeConfiguration(
            System.Configuration.ConfigurationUserLevel.PerUserRoamingAndLocal)
        Dim group As System.Configuration.ConfigurationSectionGroup = config.GetSectionGroup("userSettings")
        If group Is Nothing Then Return keys
        Dim prefix As System.String = ScopedSectionPrefix()
        For Each name As System.String In group.Sections.Keys
            If Not name.StartsWith(prefix, System.StringComparison.Ordinal) Then Continue For
            Dim key As System.String = name.Substring(prefix.Length)
            If Not ChatKeyPattern.IsMatch(key) Then Continue For
            Dim section As System.Configuration.ClientSettingsSection = TryCast(group.Sections(name), System.Configuration.ClientSettingsSection)
            If section Is Nothing OrElse Not System.String.Equals(section.ElementInformation.Source, config.FilePath, System.StringComparison.OrdinalIgnoreCase) Then Continue For
            Dim stamp As System.Configuration.SettingElement = section.Settings.Get("WordChatModifiedUtc")
            Dim ticks As System.Int64 = 0
            If stamp IsNot Nothing AndAlso stamp.Value IsNot Nothing AndAlso stamp.Value.ValueXml IsNot Nothing Then
                System.Int64.TryParse(stamp.Value.ValueXml.InnerText, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, ticks)
            End If
            keys.Add(key, ticks)
        Next
        Return keys
    End Function

    Private Shared Sub RemoveExpiredSections(expired As System.Collections.Generic.Dictionary(Of System.String, System.Int64))
        If expired.Count = 0 Then Return
        Dim config As System.Configuration.Configuration = System.Configuration.ConfigurationManager.OpenExeConfiguration(
            System.Configuration.ConfigurationUserLevel.PerUserRoamingAndLocal)
        Dim group As System.Configuration.ConfigurationSectionGroup = config.GetSectionGroup("userSettings")
        If group Is Nothing Then Return
        Dim removed As New System.Collections.Generic.List(Of System.String)()
        For Each entry In expired
            If Not ChatKeyPattern.IsMatch(entry.Key) Then Continue For
            Dim sectionName As System.String = ScopedSectionPrefix() & entry.Key
            Dim section As System.Configuration.ClientSettingsSection = TryCast(group.Sections(sectionName), System.Configuration.ClientSettingsSection)
            If section Is Nothing OrElse Not System.String.Equals(section.ElementInformation.Source, config.FilePath, System.StringComparison.OrdinalIgnoreCase) Then Continue For
            Dim stamp As System.Configuration.SettingElement = section.Settings.Get("WordChatModifiedUtc")
            If stamp Is Nothing OrElse stamp.Value.ValueXml.InnerText <> entry.Value.ToString(System.Globalization.CultureInfo.InvariantCulture) Then Continue For
            group.Sections.Remove(sectionName)
            removed.Add(entry.Key)
        Next
        If removed.Count = 0 Then Return
        config.Save(System.Configuration.ConfigurationSaveMode.Modified)
        For Each key As System.String In removed
            System.Configuration.ConfigurationManager.RefreshSection("userSettings/" & ScopedSectionPrefix() & key)
            DeleteChatCopies(key & "_")
        Next
    End Sub

    ' Keep the settings section and its model, permissions and other preferences.
    ' Only ever address our fixed cache names, never a source in ChatContextPath.
    Private Shared Sub ClearWordStorage(settings As Global.Red_Ink_for_Word.My.MySettings,
                                        legacy As System.Boolean, temporary As System.Boolean)
        Dim key = If(settings.SettingsKey, "")
        If If(legacy, key.Length <> 0, Not ChatKeyPattern.IsMatch(key)) Then Throw New System.ArgumentException()
        DeleteChatCopies(If(legacy, "", key & "_"), strict:=True)
        Dim caption = settings.WordChatCaption
        Dim text = settings.LastChatHistory
        Dim html = settings.LastChatHistoryHtml
        Dim prompt = settings.LastPromptChat
        Dim path = settings.ChatContextPath
        Dim persist = settings.ChatPersistContext
        Dim stamp = settings.WordChatModifiedUtc
        Try
            settings.LastChatHistory = ""
            settings.LastChatHistoryHtml = ""
            settings.LastPromptChat = ""
            settings.ChatContextPath = ""
            If legacy Then
                settings.ChatPersistContext = False
            Else
                settings.WordChatCaption = ""
            End If
            settings.WordChatModifiedUtc = If(legacy, 0L, System.DateTime.UtcNow.Ticks)
            If Not temporary Then settings.Save()
        Catch
            settings.WordChatCaption = caption
            settings.LastChatHistory = text
            settings.LastChatHistoryHtml = html
            settings.LastPromptChat = prompt
            settings.ChatContextPath = path
            settings.ChatPersistContext = persist
            settings.WordChatModifiedUtc = stamp
            Throw
        End Try
    End Sub

    Private Shared Sub DeleteChatCopies(prefix As System.String, Optional strict As System.Boolean = False)
        For Each fileName As System.String In {PersistedContextFileName, PersistedIndexFileName, SnapshotFile, SnapshotFile & ".tmp"}
            Try
                System.IO.File.Delete(System.IO.Path.Combine(GetRedInkStorageDirectoryPath(), prefix & fileName))
            Catch ex As System.Exception
                If strict Then Throw
                TraceWordPlan("Cannot remove an expired Word chat copy: " & ex.ToString())
            End Try
        Next
    End Sub

    ' A crash can leave draft copies without a settings section. Never follow
    ' manifest paths. Only match our cache filenames and complete key format.
    Private Shared Sub RemoveOrphanCopies(known As System.Collections.Generic.HashSet(Of System.String),
                                          now As System.DateTime, days As System.Int32)
        Dim root As System.String = GetRedInkStorageDirectoryPath()
        If Not System.IO.Directory.Exists(root) Then Return
        For Each fileName As System.String In {PersistedContextFileName, PersistedIndexFileName, SnapshotFile, SnapshotFile & ".tmp"}
            Dim suffix As System.String = "_" & fileName
            For Each path As System.String In System.IO.Directory.EnumerateFiles(root, "*" & fileName)
                Dim name As System.String = System.IO.Path.GetFileName(path)
                If name = fileName Then
                    If My.Settings.ChatPersistContext OrElse My.Settings.WordChatModifiedUtc > 0 Then Continue For
                Else
                    If Not name.EndsWith(suffix, System.StringComparison.Ordinal) Then Continue For
                    Dim key As System.String = name.Substring(0, name.Length - suffix.Length)
                    If Not ChatKeyPattern.IsMatch(key) OrElse known.Contains(key) Then Continue For
                End If
                Try
                    If IsExpired(System.IO.File.GetLastWriteTimeUtc(path).Ticks, now, days) Then System.IO.File.Delete(path)
                Catch ex As System.Exception
                    TraceWordPlan("Cannot remove orphaned Word chat cache: " & ex.ToString())
                End Try
            Next
        Next
    End Sub

    Private Shared Sub CollectLegacyChat(now As System.DateTime, days As System.Int32, choices As System.Collections.Generic.List(Of ChatCopy))
        Dim settings As Global.Red_Ink_for_Word.My.MySettings = My.Settings
        If Not HasChatData(settings) AndAlso System.String.IsNullOrEmpty(settings.ChatContextPath) AndAlso
            System.String.IsNullOrEmpty(settings.LastPromptChat) AndAlso Not settings.ChatPersistContext Then Return
        Dim stamp As System.Int64 = RecordFirstSeen(settings, now)
        If IsExpired(stamp, now, days) Then
            ' The unkeyed section also holds unrelated preferences. Never remove it.
            settings.LastChatHistory = ""
            settings.LastChatHistoryHtml = ""
            settings.LastPromptChat = ""
            settings.ChatContextPath = ""
            settings.ChatPersistContext = False
            settings.WordChatModifiedUtc = 0
            settings.Save()
            DeleteChatCopies("")
        ElseIf choices IsNot Nothing Then
            choices.Add(New ChatCopy(settings, "Previous version", "Shared Word chat", True))
        End If
    End Sub

    ' Call on the Office UI thread. The same pass filters the picker and reclaims
    ' storage, even when the user never opens the import dialog.
    Friend Shared Function CollectChatHistory(sessions As frmAIChat(), choices As System.Collections.Generic.List(Of ChatCopy)) As System.Boolean
        If _collectingHistory Then Return False
        _collectingHistory = True
        Try
            Dim now As System.DateTime = System.DateTime.UtcNow
            Dim days As System.Int32 = RetentionDays
            Dim active As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.Ordinal)
            For Each chat As frmAIChat In sessions
                If chat.IsDisposed OrElse chat._chatSettings Is Nothing Then Continue For
                If choices IsNot Nothing Then chat.RefreshDocumentIdentity()
                If Not chat.ChatVisible AndAlso chat.btnSend.Enabled AndAlso Not chat._changingHost AndAlso
                    Not chat._changingContext AndAlso
                    Not chat._endingDocumentChat AndAlso System.String.IsNullOrEmpty(chat.txtUserInput.Text) AndAlso
                    IsExpired(chat._chatSettings.WordChatModifiedUtc, now, days) Then
                    chat.EndDocumentChat()
                End If
                If Not chat.IsDisposed Then active.Add(chat._storageKey)
            Next
            CollectLegacyChat(now, days, choices)
            Dim expired As New System.Collections.Generic.Dictionary(Of System.String, System.Int64)(System.StringComparer.Ordinal)
            Dim keys As System.Collections.Generic.Dictionary(Of System.String, System.Int64) = ChatKeys()
            For Each key As System.String In keys.Keys
                If active.Contains(key) Then Continue For
                Dim modified As System.Int64 = keys(key)
                If IsExpired(modified, now, days) Then
                    expired.Add(key, modified)
                    Continue For
                End If
                ' Timer passes need no transcript or settings object for dated chats.
                If choices Is Nothing AndAlso modified > 0 AndAlso modified <= now.Ticks Then Continue For
                Dim settings As New Global.Red_Ink_for_Word.My.MySettings() With {.SettingsKey = key}
                RecordFirstSeen(settings, now)
                If choices IsNot Nothing AndAlso HasChatData(settings) Then
                    Dim title As System.String = settings.WordChatCaption
                    If System.String.IsNullOrWhiteSpace(title) Then title = "Word chat " & key.Substring(5, 8)
                    choices.Add(New ChatCopy(settings, "Earlier", title, False))
                End If
            Next
            RemoveExpiredSections(expired)
            active.UnionWith(keys.Keys)
            RemoveOrphanCopies(active, now, days)
            Return True
        Catch ex As System.Exception
            TraceWordPlan("Cannot finish Word chat history maintenance: " & ex.ToString())
            Return False
        Finally
            _collectingHistory = False
        End Try
    End Function
End Class
