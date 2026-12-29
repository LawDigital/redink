' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: WordInkyChat.vb
' Purpose: Connect Word chat to its classic and modern views.
' Architecture: Share turn lifetime and the temporary agent model with Discuss this.
' =============================================================================
Option Strict On
Option Explicit On
Option Infer On

' One per chat window. Only the Office UI thread changes the active turn.
' Keep Send disabled as the busy signal for Enter, import and queued reviews.
Friend NotInheritable Class InkyChatTurn
    Friend ReadOnly StopButton As New System.Windows.Forms.Button With {
        .AutoSize = True, .Text = "Cancel", .Visible = False}
    Private _source As System.Threading.CancellationTokenSource
    Private _send As System.Windows.Forms.Button
    Private _view As WordInkySurface
    Private _id As System.String = System.String.Empty

    Friend Sub New()
        AddHandler StopButton.Click, Sub(sender As System.Object, e As System.EventArgs) Cancel(_id)
    End Sub

    Friend ReadOnly Property RequestId As System.String
        Get
            Return _id
        End Get
    End Property

    Friend ReadOnly Property Token As System.Threading.CancellationToken
        Get
            Return _source.Token
        End Get
    End Property

    Friend ReadOnly Property Cancelling As System.Boolean
        Get
            Return _source IsNot Nothing AndAlso _source.IsCancellationRequested
        End Get
    End Property

    Friend Sub Start(lifetime As System.Threading.CancellationToken, send As System.Windows.Forms.Button, view As WordInkySurface)
        _source = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(lifetime)
        _send = send
        _view = view
        _id = System.Guid.NewGuid().ToString("N")
        _send.Visible = False
        StopButton.Text = "Cancel"
        StopButton.Enabled = True
        StopButton.Visible = True
        _view?.RefreshView()
    End Sub

    Friend Sub Cancel(requestId As System.String)
        ' A delayed WebView click from the previous turn must never stop the next one.
        If _id.Length = 0 OrElse Not System.String.Equals(requestId, _id, System.StringComparison.Ordinal) OrElse Cancelling Then Return
        StopButton.Enabled = False
        StopButton.Text = "Cancelling…"
        Try
            _source.Cancel()
        Catch ex As System.AggregateException
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("CHAT_CANCEL", ex.ToString())
        End Try
        _view?.RefreshView()
    End Sub

    ' Enter the synchronous commit on the UI thread. Never interrupt a Word batch mid-write.
    Friend Sub BeginCommit()
        Token.ThrowIfCancellationRequested()
        _id = System.String.Empty
        StopButton.Visible = False
        _send.Visible = True
        _view?.RefreshView()
    End Sub

    Friend Sub Finish(closing As System.Boolean)
        _id = System.String.Empty
        If _source IsNot Nothing Then _source.Dispose()
        _source = Nothing
        If Not closing AndAlso _send IsNot Nothing Then
            StopButton.Visible = False
            _send.Visible = True
            _view?.RefreshView()
        End If
        _send = Nothing
        _view = Nothing
    End Sub
End Class

' This temporary overlay leaves the window's model, checkbox preferences,
' archive settings and Word permissions untouched. Resolve the allowed tools
' again on every turn so changing the selection cannot retain a revoked tool.
Friend NotInheritable Class WordAgentMode
    Friend ReadOnly ToggleButton As New System.Windows.Forms.Button With {
        .Text = "Agent", .AccessibleName = "Agentic Mode", .AutoSize = True}
    Private _model As Global.SharedLibrary.SharedLibrary.ModelConfig

    Friend ReadOnly Property Active As System.Boolean
        Get
            Return _model IsNot Nothing
        End Get
    End Property

    Friend ReadOnly Property CurrentModel As Global.SharedLibrary.SharedLibrary.ModelConfig
        Get
            Return _model
        End Get
    End Property

    Friend ReadOnly Property Caption As System.String
        Get
            Return If(_model?.ModelDescription, System.String.Empty)
        End Get
    End Property

    Friend Sub Attach(context As Global.SharedLibrary.SharedLibrary.SharedContext.ISharedContext,
                      panel As System.Windows.Forms.Control, handler As System.EventHandler)
        Dim candidate As Global.SharedLibrary.SharedLibrary.ModelConfig = Nothing
        If Not Global.SharedLibrary.SharedLibrary.SharedMethods.TryGetSpecialTaskModelConfig(
            context, context.INI_AlternateModelPath, "AgentDefaultModel", candidate) Then Return
        panel.Controls.Add(ToggleButton)
        AddHandler ToggleButton.Click, handler
    End Sub

    Friend Function Resolve(context As Global.SharedLibrary.SharedLibrary.SharedContext.ISharedContext,
            ByRef tools As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.ModelConfig),
            Optional modelOnly As System.Boolean = False) As Global.SharedLibrary.SharedLibrary.ModelConfig
        Dim candidate As Global.SharedLibrary.SharedLibrary.ModelConfig = Nothing
        If Not Global.SharedLibrary.SharedLibrary.SharedMethods.TryGetSpecialTaskModelConfig(
            context, context.INI_AlternateModelPath, "AgentDefaultModel", candidate) OrElse candidate.Tool OrElse
            Not Global.SharedLibrary.SharedLibrary.SharedMethods.ModelSupportsTooling(candidate) Then
            Throw New System.InvalidOperationException("Choose a model that supports tools as AgentDefaultModel or turn off Agentic Mode.")
        End If
        If modelOnly Then Return candidate
        tools = Globals.ThisAddIn.GetDiscussInkyEffectiveTools(includeImplicitWorkspaceTools:=True, advancedOverride:=True)
        If tools Is Nothing OrElse tools.Count = 0 Then
            Throw New System.InvalidOperationException("Choose at least one tool under Settings or turn off Agentic Mode.")
        End If
        If Active Then _model = candidate
        Return candidate
    End Function

    Friend Function Toggle(context As Global.SharedLibrary.SharedLibrary.SharedContext.ISharedContext,
                           report As System.Action(Of System.String)) As System.Boolean
        If ToggleButton.Parent Is Nothing Then Return False
        If Active Then
            _model = Nothing
        Else
            Try
                Dim tools As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.ModelConfig) = Nothing
                _model = Resolve(context, tools, modelOnly:=True)
            Catch ex As System.Exception
                Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("WORD_AGENT_MODE", ex.ToString())
                report(If(TypeOf ex Is System.InvalidOperationException, ex.Message, "Check the agent model and selected tools."))
                Return False
            End Try
        End If
        ToggleButton.Text = If(Active, "Agent ✓", "Agent")
        ToggleButton.BackColor = If(Active, System.Drawing.Color.FromArgb(212, 230, 241), System.Drawing.SystemColors.Control)
        Return True
    End Function
End Class

Partial Public Class frmAIChat
    Private _chatStarting As System.Boolean
    Private ReadOnly _agentMode As New WordAgentMode()

    Private Sub ToggleAgentMode(sender As System.Object, e As System.EventArgs)
        If ChatLifetimeEnded OrElse (Not btnSend.Enabled AndAlso Not _chatStarting) OrElse _turn.RequestId.Length > 0 Then Return
        If Not _agentMode.Toggle(_context, AddressOf ChatMessage) Then Return
        _selectedToolsForChat = Nothing
        btnSwitchModel.Enabled = Not _chatStarting AndAlso Not _agentMode.Active
        UpdateTitle()
        UpdateToolingControlsState()
        _chatView?.RefreshView()
    End Sub

    Private ReadOnly _turn As New InkyChatTurn()
    Private ReadOnly _chatFrame As New System.Windows.Forms.Panel With {.Dock = System.Windows.Forms.DockStyle.Fill}
    Private _modernTranscript As System.Boolean
    Private _chatView As WordInkySurface
    Private _dictateButton As System.Windows.Forms.Button
    Private _currentChatModel As System.String
    Private _readingDraft As System.Boolean
    Private _draftVersion As System.Int64

    ' A docked chat has a hidden Form. Its dialogs belong to the root of
    ' the actual Word pane, never the WebView child or a different active chat.
    Private Function ChatDialogOwner() As System.Windows.Forms.IWin32Window
        If ChatLifetimeEnded OrElse Not Me.IsHandleCreated OrElse Me.InvokeRequired Then Return Nothing
        If _taskPane Is Nothing AndAlso Me.Visible AndAlso Me.WindowState <> System.Windows.Forms.FormWindowState.Minimized Then
            Return Global.SharedLibrary.SharedLibrary.SharedMethods.IfOwnerOnCurrentThread(Me)
        End If
        Try
            Dim hwnd As System.IntPtr = System.IntPtr.Zero
            If _paneHost IsNot Nothing AndAlso Not _paneHost.IsDisposed AndAlso _paneHost.IsHandleCreated Then
                hwnd = _paneHost.Handle
            ElseIf _targetWindow IsNot Nothing AndAlso _targetWindow.Document Is _document Then
                hwnd = New System.IntPtr(_targetWindow.Hwnd)
            End If
            If hwnd = System.IntPtr.Zero Then Return Nothing
            Dim root = Global.SharedLibrary.SharedLibrary.NativeMethods.GetAncestor(hwnd, 2UI)
            If root = System.IntPtr.Zero OrElse Not Global.SharedLibrary.SharedLibrary.NativeMethods.IsWindowVisible(root) Then Return Nothing
            Return Global.SharedLibrary.SharedLibrary.SharedMethods.IfOwnerOnCurrentThread(
                New Global.SharedLibrary.SharedLibrary.WindowWrapper(root))
        Catch ex As System.Exception
            TraceWordPlan("Dialog owner unavailable: " & ex.ToString())
            Return Nothing
        End Try
    End Function

    ' The ambient stack is thread-local. Resolve afresh for each synchronous
    ' interaction, including confirmations after an asynchronous context load.
    Private Function ChatDialogScope() As System.IDisposable
        Return Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(ChatDialogOwner())
    End Function

    Private Sub ChatMessage(message As System.String)
        If ChatLifetimeEnded Then Return
        Using scope As System.IDisposable = ChatDialogScope()
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox(message)
        End Using
    End Sub

    Private Function ChatConfirmation(message As System.String, accept As System.String, cancel As System.String) As System.Int32
        If ChatLifetimeEnded Then Return 0
        Using scope As System.IDisposable = ChatDialogScope()
            Return Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomYesNoBox(message, accept, cancel)
        End Using
    End Function

    Private Sub StartChatSurface()
        If _chatView IsNot Nothing AndAlso _modernTranscript Then _chatView.Start()
    End Sub

    Private Sub PrepareChatSurface()
        pnlCheckboxes.Controls.Add(PaneLayoutOption)
        AddHandler PaneLayoutOption.Click, AddressOf ChangeChatLayout
        Try
            _chatView = New WordInkySurface(_chatFrame, mainLayout, AddressOf ChatPresentation, AddressOf ChatAction, "Word.Chat", "Loading Inky Chat…")
            AddHandler _chatView.DisplayChanged, AddressOf ChatDisplayChanged
            AddHandler _chatView.Connected, AddressOf BeginTranscript
            AddHandler txtUserInput.TextChanged, AddressOf DraftChanged
            For Each item As System.Windows.Forms.Control In txtUserInput.Parent.Controls
                If TypeOf item Is System.Windows.Forms.Button Then _dictateButton = DirectCast(item, System.Windows.Forms.Button)
            Next
            With _chatView
                .Bind("selection", chkIncludeselection, AddressOf chkIncludeselection_Click)
                .Bind("document", chkIncludeDocText, AddressOf chkIncludeDocText_Click)
                .Bind("write", chkPermitCommands, AddressOf chkPermitCommands_Click)
                .Bind("others", chkIncludeOtherDocs, AddressOf chkIncludeOtherDocs_Click)
                .Bind("persist", chkPersistContext)
                .Bind("log", chkShowToolingLog)
                .Bind("format", chkConvertMarkdown, AddressOf chkConvertMarkdown_Click)
                .Bind("memory", chkInkyMemory, AddressOf chkInkyMemory_Click)
                .Bind("top", chkStayOnTop, AddressOf chkStayontop_Click)
                .Bind("sideBySide", PaneLayoutOption, AddressOf ChangeChatLayout)
                .Watch(Me, _thinkingStatus, btnSend, btnClear, btnSwitchModel, btnLoadContext, btnTools)
                ' BeginTranscript replays the canonical fragments and draft. This
                ' also permits a manual retry after a controller has reached ready.
                .CanRebuildFromNative = True
                .StartupAvailable = Function() ThisAddIn.StartupCommandsAvailable
                _modernTranscript = True
            End With
        Catch ex As System.Exception
            _modernTranscript = False
            If _chatView IsNot Nothing Then _chatView.RestoreClassic(ex)
            TraceWordPlan("Classic chat: " & ex.ToString())
        End Try
    End Sub

    Private Sub BeginTranscript(sender As System.Object, e As System.EventArgs)
        For Each fragment As System.String In _htmlQueue.ToArray()
            _chatView.Post(New With {.fragment = fragment})
        Next
        SendDraft()
    End Sub

    Private Sub ChatDisplayChanged(sender As System.Object, e As System.EventArgs)
        If ChatLifetimeEnded Then Return
        If Not _chatView.Active AndAlso _modernTranscript Then
            ' Retain the host transcript for a voluntary switch or retry.
            ' Only a non-recoverable setup failure hands over the queue.
            _modernTranscript = _chatView.KeepsTranscript
            txtChatHistory.Visible = False
            wbChat.BringToFront()
            InitializeChatHtml()
        ElseIf _chatView.Active Then
            SendDraft()
        End If
        SyncChatHost()
        ' A delayed fallback can finish after the user has moved to Find
        ' or another pane. Only transfer focus within our own active chat.
        If Not _chatView.Active AndAlso ChatHasFocus Then txtUserInput.Focus()
    End Sub

    Private Sub SyncChatHost()
        If _chatView Is Nothing OrElse ChatLifetimeEnded Then Return
        If _paneHost IsNot Nothing Then
            _paneHost.Actions.Visible = Not _chatView.Active
            _paneHost.ChatBody.AutoScrollMinSize = System.Drawing.Size.Empty
            _paneHost.ChatBody.AutoScroll = Not _chatView.Active
            mainLayout.PerformLayout()
        End If
        _chatView.RefreshView()
    End Sub

    Private Sub FocusChatInput()
        If _chatView IsNot Nothing AndAlso _chatView.Active Then
            _chatView.FocusView()
        Else
            txtUserInput.Focus()
        End If
    End Sub

    Private Function ChatPresentation() As System.Object
        Return New With {
            .mode = "chat", .wordHistoryDays = RetentionDays, .name = _documentName, .floating = _taskPane Is Nothing,
            .model = _currentChatModel, .modelAction = btnSwitchModel.Text,
            .switchable = btnSwitchModel.Parent IsNot Nothing AndAlso btnSwitchModel.Enabled,
            .agentAvailable = _agentMode.ToggleButton.Parent IsNot Nothing, .agentActive = _agentMode.Active,
            .agentName = _agentMode.Caption,
            .requestId = _turn.RequestId, .cancelling = _turn.Cancelling,
            .canSwitchAgent = _chatStarting OrElse btnSend.Enabled, .canSend = btnSend.Enabled, .canClear = btnClear.Enabled,
            .thinkingCaption = AN5 & ": Thinking...", .draftVersion = _draftVersion,
            .loaded = Not System.String.IsNullOrWhiteSpace(_loadedContextContent) OrElse HasLoadedIndex(),
            .context = btnLoadContext.Text, .canLoad = btnLoadContext.Enabled,
            .contextTip = _contextToolTip.GetToolTip(chkPersistContext),
            .tools = btnTools.Text, .canChoose = btnTools.Enabled,
            .dictate = _dictateButton IsNot Nothing, .library = _context.INI_PromptLib,
            .help = lblInstructions.Text, .status = If(_thinkingStatus.Visible, _thinkingStatus.Text, "")}
    End Function

    ' Send only host-originated edits back. An older reply must never overwrite
    ' keystrokes which have already been entered in the browser.
    Private Sub DraftChanged(sender As System.Object, e As System.EventArgs)
        If _readingDraft OrElse Not _chatView.Active OrElse ChatLifetimeEnded Then Return
        SendDraft()
    End Sub

    Private Sub SendDraft()
        _chatView.Post(New With {.draft = txtUserInput.Text, .version = _draftVersion,
                                  .caret = txtUserInput.SelectionStart, .length = txtUserInput.SelectionLength})
    End Sub

    Private Sub ReadDraft(data As Newtonsoft.Json.Linq.JObject)
        Dim version As System.Int64 = CLng(data("version"))
        If version < _draftVersion Then Return
        _draftVersion = version
        _readingDraft = True
        Try
            Dim value As System.String = CStr(data("text"))
            If Not System.String.Equals(value, txtUserInput.Text, System.StringComparison.Ordinal) Then txtUserInput.Text = value
            txtUserInput.Select(CInt(data("caret")), CInt(data("length")))
        Finally
            _readingDraft = False
        End Try
    End Sub

    ' Dispatch returns at the first Await. Keep the preview bound to this submission
    ' until validation fails or its canonical fragment has been sent to the browser.
    Private Async Sub SendSurfaceDraft(data As Newtonsoft.Json.Linq.JObject)
        Dim version As System.Int64 = CLng(data("version"))
        Try
            If ChatLifetimeEnded OrElse _changingHost OrElse _endingDocumentChat OrElse
               Not btnSend.Enabled OrElse version <= _draftVersion Then Return
            ReadDraft(data)
            Await SendEditorDraftAsync(version)
        Catch ex As System.Exception
            If Not ChatLifetimeEnded Then ShowWordChatOperationError("Send", ex, "Word could not prepare this message. Check the chat before trying again.")
        Finally
            If Not ChatLifetimeEnded Then _chatView.Post(New With {.wordSendFinished = version})
        End Try
    End Sub

    Private Sub ChatAction(key As System.String, data As Newtonsoft.Json.Linq.JObject)
        If key = "send" Then
            SendSurfaceDraft(data)
            Return
        End If
        If ChatLifetimeEnded OrElse _changingHost OrElse _endingDocumentChat Then Return
        Select Case key
            Case "cancelRequest"
                _turn.Cancel(CStr(data("requestId")))
            Case "draft", "previous", "slash", "mic"
                ReadDraft(data)
                Select Case key
                    Case "previous", "slash", "mic"
                        If key = "previous" Then
                            UserInput_KeyDown(txtUserInput, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.Control Or System.Windows.Forms.Keys.P))
                        ElseIf key = "slash" Then
                            Dim press As New System.Windows.Forms.KeyPressEventArgs("/"c)
                            UserInput_KeyPress(txtUserInput, press)
                            If Not press.Handled Then txtUserInput.SelectedText = "/"
                        ElseIf _dictateButton IsNot Nothing Then
                            Using scope As System.IDisposable = ChatDialogScope()
                                _dictateButton.PerformClick()
                            End Using
                        End If
                        If Not ChatLifetimeEnded Then
                            SendDraft()
                            FocusChatInput()
                        End If
                End Select
            Case "detach"
                ToggleChatHost(_switchHost, System.EventArgs.Empty)
            Case "hide"
                HideChatView()
            Case "auto"
                If ActivateChatTarget() Then Globals.ThisAddIn.ShowAutoReview(_targetWindow)
            Case "context"
                If btnLoadContext.Enabled Then btnLoadContext_Click(btnLoadContext, System.EventArgs.Empty)
            Case "agentModel"
                ToggleAgentMode(sender:=Nothing, e:=System.EventArgs.Empty)
            Case "model"
                If btnSwitchModel.Parent IsNot Nothing AndAlso btnSwitchModel.Enabled Then btnSwitchModel_Click(btnSwitchModel, System.EventArgs.Empty)
            Case "tools"
                If btnTools.Enabled Then btnTools_Click(btnTools, System.EventArgs.Empty)
            Case "editmem"
                If chkInkyMemory.Checked Then lnkEditMemory_LinkClicked(lnkEditMemory, Nothing)
            Case "recentChats"
                ShowRecentWordChats()
            Case "historyPeriod"
                EditHistoryPeriod()
            Case "importChat"
                ImportPreviousChat(Me, System.EventArgs.Empty)
            Case "copyall"
                btnCopy_Click(btnCopy, System.EventArgs.Empty)
            Case "copylast"
                btnCopyLastAnswer_Click(btnCopyLastAnswer, System.EventArgs.Empty)
            Case "clearNow", "clear"
                ' Both the toolbar and the menu use the document-scoped native reset.
                If btnClear.Enabled Then btnClear_Click(btnClear, System.EventArgs.Empty)
            Case "link"
                If Not Global.SharedLibrary.SharedLibrary.SharedMethods.SafeOpenExternalLink(CStr(data("url"))) Then
                    _chatView.Post(New With {.toast = "Could not open this link."})
                End If
            Case "copy"
                Dim value As System.String = CStr(data("text"))
                Try
                    If Not System.String.IsNullOrEmpty(value) Then System.Windows.Forms.Clipboard.SetText(value)
                    _chatView.Post(New With {.toast = "Copied"})
                Catch ex As System.Exception
                    TraceWordPlan("Copy answer: " & ex.ToString())
                    _chatView.Post(New With {.toast = "Could not copy this answer."})
                End Try
        End Select
        If Not ChatLifetimeEnded AndAlso ChatHasFocus Then
            Select Case key
                Case "context", "model", "tools", "editmem", "importChat", "clear", "clearNow"
                    _chatView.Post(New With {.focus = True})
            End Select
        End If
    End Sub
End Class
