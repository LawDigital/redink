' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: HelpMeInky.vb
' Purpose: Provides a WinForms chat window ("Help me, AN8!") that lets the user ask questions and
'          forwards them to the configured LLM, enriched with a product manual and optional
'          configuration file content.
'
' Architecture:
'  - UI: A `WebBrowser` displays chat HTML; a multiline `TextBox` collects user input; buttons for
'    send/clear/close; checkboxes for "stay on top" and "include configuration files".
'  - Chat Rendering: A small HTML+CSS+JS document is injected into `WebBrowser`. Messages are appended
'    as HTML fragments; "Thinking..." is added/removed by DOM id.
'  - Conversation State: `_history` stores (role, content) tuples; transcript/HTML is persisted in
'    `My.Settings` and restored on next load.
'  - Welcome: On first open (or after clearing), a welcome message is generated via the LLM; a guard
'    (`_welcomeInProgress`) prevents concurrent welcomes.
'  - Manual Loading: Loads the manual text once per configured path/URL (`INI_HelpMeInkyPath`) with a
'    simple cache; supports local text formats and remote HTTP(S) with basic PDF detection.
'  - LLM Invocation: Uses `_context.SP_HelpMe` as a system prompt; optionally applies an alternate
'    model config via `GetSpecialTaskModel` and serializes requests via `_modelSemaphore`.
'  - Optional Config Enrichment: When enabled, reads known config files and redacts API keys before
'    appending them to the LLM prompt.
'
' Persistence:
'  - Window bounds, top-most preference, include-config preference, last transcript and last HTML are
'    stored in `My.Settings`.
'
' External Dependencies:
'  - Markdig: Markdown -> HTML rendering.
'  - HtmlAgilityPack: HTML -> plain text extraction for manual loading.
'  - SharedLibrary.SharedMethods: LLM invocation, PDF/RTF reading, config discovery, model switching.
'  - External links are opened only through SharedMethods.SafeOpenExternalLink (HTTP/HTTPS/MAILTO).
' =============================================================================

Option Strict On
Option Explicit On

Imports System.Text
Imports System.Text.RegularExpressions
Imports SharedLibrary.SharedLibrary.SharedContext
Imports System.Net
Imports System.Threading
Imports Markdig
Imports SharedLibrary.SharedLibrary.SharedMethods
Imports System.ComponentModel
Imports System.Drawing
Imports System.IO
Imports System.Net.Http
Imports System.Windows.Forms

Namespace SharedLibrary

    ''' <summary>
    ''' WinForms chat window that collects user questions, renders the conversation as HTML, and
    ''' invokes the configured LLM with manual/config context.
    ''' </summary>
    Public Class HelpMeInky
        Inherits System.Windows.Forms.Form

        ''' <summary>Window title template for this form.</summary>
        Private WindowTitle As String = $"Help me, {AN8}!"

        ''' <summary>Name shown in the chat UI for assistant messages.</summary>
        Private Const AssistantName As String = AN8

        ''' <summary>Refresh interval for cached remote manuals and indexed sources.</summary>
        Private Const RemoteManualCacheRefreshHours As Integer = 72

        ''' <summary>Shared configuration/context provider (prompts, INI paths, model settings, etc.).</summary>
        Private ReadOnly _context As ISharedContext

        ''' <summary>Host application name/version used for prompt enrichment (if provided).</summary>
        Private ReadOnly _hostAppName As String

        ''' <summary>Host application UI language used for the initial welcome (if provided).</summary>
        Private ReadOnly _hostLanguage As String

        ''' <summary>Markdown pipeline used to render assistant responses into HTML.</summary>
        Private ReadOnly _mdPipeline As Markdig.MarkdownPipeline

        ''' <summary>
        ''' Browser control used to display the conversation. Hosts injected HTML with small JS helpers.
        ''' </summary>
        Private ReadOnly _chat As WebBrowser = New WebBrowser() With {
        .Dock = DockStyle.Fill,
        .AllowWebBrowserDrop = False,
        .IsWebBrowserContextMenuEnabled = True,
        .WebBrowserShortcutsEnabled = True,
        .ScriptErrorsSuppressed = True
    }

        ''' <summary>Text input for user messages.</summary>
        Private ReadOnly _txtInput As TextBox = New TextBox() With {
        .Dock = DockStyle.Fill,
        .Multiline = True,
        .AcceptsReturn = True,
        .WordWrap = True
    }

        ''' <summary>Clears conversation state and persisted chat.</summary>
        Private ReadOnly _btnClear As Button = New Button() With {.Text = "Clear", .AutoSize = True}

        ''' <summary>Closes the form.</summary>
        Private ReadOnly _btnClose As Button = New Button() With {.Text = "Close", .AutoSize = True}

        ''' <summary>Sends the current text input to the LLM.</summary>
        Private ReadOnly _btnSend As Button = New Button() With {.Text = $"Ask {AssistantName}", .AutoSize = True}

        ''' <summary>
        ''' When checked, disables TopMost behavior ("Do not stay on top").
        ''' </summary>
        Private ReadOnly _chkNoTopMost As System.Windows.Forms.CheckBox = New System.Windows.Forms.CheckBox() With {.Text = "Do not stay on top", .AutoSize = True}

        ''' <summary>
        ''' When checked, appends configuration files (with API key redaction) to the LLM prompt.
        ''' </summary>
        Private ReadOnly _chkIncludeConfig As System.Windows.Forms.CheckBox = New System.Windows.Forms.CheckBox() With {.Text = "Include configuration files", .AutoSize = True}

        ''' <summary>Indicates whether the chat HTML document finished loading and can be appended to.</summary>
        Private _htmlReady As Boolean = False

        ''' <summary>Queue for HTML fragments appended before the browser document is ready.</summary>
        Private ReadOnly _htmlQueue As New List(Of String)()

        ''' <summary>DOM id of the latest "Thinking..." placeholder message, if any.</summary>
        Private _lastThinkingId As String = Nothing

        ''' <summary>Conversation history used to build transcript and LLM context.</summary>
        Private ReadOnly _history As New List(Of (Role As String, Content As String))()

        ''' <summary>
        ''' Wiederverwendbarer Status für Quellen-IDs, Quellenbereiche, Thema und Suchintention.
        ''' </summary>
        Private ReadOnly _semanticConversationState As New SharedMethods.SemanticSearchConversationState()


        ''' <summary>Cached manual text for the currently configured manual path/URL.</summary>
        Private _manualCache As String = Nothing

        ''' <summary>Path/URL that `_manualCache` was loaded from.</summary>
        Private _manualCachePath As String = Nothing

        ''' <summary>Serializes refreshes of local cache files for remote manuals and semantic-search indexes.</summary>
        Private Shared ReadOnly _remoteManualCacheSemaphore As New Threading.SemaphoreSlim(1, 1)

        ''' <summary>Welcome generation state flag (0 = none, 1 = running).</summary>
        Private _welcomeInProgress As Integer = 0 ' 0 = none, 1 = running

        ''' <summary>Indicates whether alternate HelpMe model availability has been evaluated.</summary>
        Private _helpMeAltResolved As Boolean = False

        ''' <summary>Indicates whether an alternate HelpMe model is available and will be used.</summary>
        Private _helpMeAltAvailable As Boolean = False

        ''' <summary>Serializes LLM calls to avoid concurrent model switching/use.</summary>
        Private ReadOnly _modelSemaphore As New Threading.SemaphoreSlim(1, 1)
        Private ReadOnly _formLifetimeCts As New System.Threading.CancellationTokenSource()
        Private _dialogOwnerScope As System.IDisposable = Nothing

        ''' <summary>
        ''' Creates the chat form and wires UI event handlers.
        ''' </summary>
        ''' <param name="context">Shared application context holding prompts and configuration.</param>
        ''' <param name="hostAppName">Host application name/version used for prompt enrichment.</param>
        ''' <param name="hostLanguage">Host application UI language used for the initial welcome.</param>
        Public Sub New(context As ISharedContext, Optional hostAppName As String = "", Optional hostLanguage As String = "")
            MyBase.New()
            _context = context
            _hostAppName = hostAppName
            _hostLanguage = hostLanguage

            Me.Text = WindowTitle
            Me.FormBorderStyle = FormBorderStyle.Sizable
            Me.StartPosition = FormStartPosition.Manual
            Me.MinimumSize = New System.Drawing.Size(720, 420)
            Me.Font = New System.Drawing.Font("Segoe UI", 9.0F)
            Try
                Global.SharedLibrary.SharedLibrary.SharedMethods.ApplyStandardDialogIcon(Me)
            Catch
            End Try

            Dim table As New TableLayoutPanel() With {
            .Dock = DockStyle.Fill,
            .ColumnCount = 1,
            .RowCount = 3,
            .Padding = New Padding(10)
        }
            table.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            table.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))
            table.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            table.RowStyles.Add(New RowStyle(SizeType.AutoSize))

            _txtInput.Margin = New Padding(0, 10, 0, 6)
            Dim threeLines = (_txtInput.Font.Height * 3) + 10
            _txtInput.MinimumSize = New System.Drawing.Size(0, threeLines)
            _txtInput.Height = threeLines

            Dim pnlButtons As New FlowLayoutPanel() With {
            .Dock = DockStyle.Fill,
            .FlowDirection = FlowDirection.LeftToRight,
            .AutoSize = True,
            .AutoSizeMode = AutoSizeMode.GrowAndShrink,
            .Padding = New Padding(0, 0, 0, 4)
        }
            pnlButtons.Controls.Add(_btnSend)
            pnlButtons.Controls.Add(_btnClear)
            pnlButtons.Controls.Add(_btnClose)
            pnlButtons.Controls.Add(_chkNoTopMost)
            pnlButtons.Controls.Add(_chkIncludeConfig)

            table.Controls.Add(_chat, 0, 0)
            table.Controls.Add(Global.SharedLibrary.SharedLibrary.SharedMethods.CreateChatDictationInput(_txtInput, _context, smallIcon:=True), 0, 1)
            table.Controls.Add(pnlButtons, 0, 2)
            Me.Controls.Add(table)
            _helpTable = table
            AddHandler Me.VisibleChanged, AddressOf HelpOwnerChanged
            AddHandler _txtInput.KeyPress, AddressOf HelpPromptLibrary

            _mdPipeline = Global.SharedLibrary.SharedLibrary.SharedMethods.CreateMarkdownHtmlPipeline(useSoftlineBreakAsHardlineBreak:=True)

            AddHandler Me.Load, AddressOf OnLoadForm
            AddHandler Me.FormClosing, AddressOf OnFormClosing
            AddHandler Me.Activated, AddressOf OnActivated ' ensure top-most behavior reapplied
            AddHandler _btnSend.Click, AddressOf OnSend
            AddHandler _btnClear.Click, AddressOf OnClear
            AddHandler _btnClose.Click, AddressOf OnClose
            AddHandler _txtInput.KeyDown, AddressOf OnInputKeyDown
            AddHandler _chat.DocumentCompleted, AddressOf Chat_DocumentCompleted
            AddHandler _chat.Navigating, AddressOf Chat_Navigating
            AddHandler _chat.NewWindow, AddressOf Chat_NewWindow
            AddHandler _chkNoTopMost.CheckedChanged, AddressOf OnTopMostChanged
            AddHandler _chkIncludeConfig.CheckedChanged, AddressOf OnIncludeConfigChanged
            AddHandler Microsoft.Win32.SystemEvents.DisplaySettingsChanged, AddressOf OnDisplaySettingsChanged
        End Sub

        Protected Overrides Sub OnHandleCreated(e As EventArgs)
            MyBase.OnHandleCreated(e)

            If Me.Visible AndAlso _dialogOwnerScope Is Nothing Then
                _dialogOwnerScope = SharedMethods.PushDialogOwner(Me)
            End If
        End Sub

        Protected Overrides Sub OnHandleDestroyed(e As EventArgs)
            Dim scope As System.IDisposable = _dialogOwnerScope
            _dialogOwnerScope = Nothing

            If scope IsNot Nothing Then
                Try
                    scope.Dispose()
                Catch
                End Try
            End If

            MyBase.OnHandleDestroyed(e)
        End Sub

        ''' <summary>Writes a diagnostic message to the debug output.</summary>
        Private Sub Dbg(msg As String)
            Debug.WriteLine($"[HelpMeInky {DateTime.Now:HH:mm:ss.fff}] {msg}")
        End Sub

        ''' <summary>
        ''' Removes a trailing internal Sources line from an answer and returns it for diagnostics.
        ''' </summary>
        Private Shared Function RemoveTrailingSourcesLine(answer As String, ByRef sourcesLine As String) As String
            Dim value As String = If(answer, "").TrimEnd()
            sourcesLine = ""

            If value.Length = 0 Then
                Return value
            End If

            Dim match As Match = Regex.Match(
                value,
                "(?is)^(.*?)(?:\r\n|\r|\n){0,2}(Sources:\s*[^\r\n]+)\s*$",
                RegexOptions.IgnoreCase)

            If Not match.Success Then
                Return value
            End If

            sourcesLine = match.Groups(2).Value.Trim()
            Return match.Groups(1).Value.TrimEnd()
        End Function

        ''' <summary>
        ''' Executes an action on the UI thread (no-op if the form is disposed).
        ''' </summary>
        Private Sub Ui(action As Action)
            If Me.IsDisposed Then Return
            If Me.InvokeRequired Then
                Try : Me.BeginInvoke(action) : Catch : End Try
            Else
                action()
            End If
        End Sub

        ''' <summary>
        ''' Shows or raises the window, restores from minimized state, and focuses the input box.
        ''' </summary>
        Public Sub ShowRaised(Optional owner As IWin32Window = Nothing)
            Dbg("ShowRaised")
            If Me.WindowState = FormWindowState.Minimized Then Me.WindowState = FormWindowState.Normal

            SharedMethods.EnsureVisibleOnScreen(Me)

            If Not Me.Visible Then
                Dim safeOwner As System.Windows.Forms.IWin32Window = SharedMethods.IfOwnerOnCurrentThread(owner)
                If safeOwner IsNot Nothing Then Me.Show(safeOwner) Else Me.Show()
            End If
            Me.Activate()
            ApplyTopMostBehavior()
            FocusHelpInput()
            _txtInput.SelectAll()
            _conversation?.PublishInput()
        End Sub

        ''' <summary>Re-applies TopMost behavior when the form becomes active.</summary>
        Private Sub OnActivated(sender As Object, e As EventArgs)
            ApplyTopMostBehavior()
        End Sub

        ''' <summary>Persists the TopMost preference and applies the behavior immediately.</summary>
        Private Sub OnTopMostChanged(sender As Object, e As EventArgs)
            Try
                My.Settings.HelpMeNoTopMost = _chkNoTopMost.Checked
                My.Settings.Save()
            Catch
            End Try
            ApplyTopMostBehavior()
        End Sub

        ''' <summary>
        ''' Repositions the form after monitor/resolution changes.
        ''' </summary>
        Private Sub OnDisplaySettingsChanged(sender As Object, e As EventArgs)
            If Me.IsDisposed Then Return

            Try
                If Me.InvokeRequired Then
                    Me.BeginInvoke(New MethodInvoker(
                        Sub()
                            If Not Me.IsDisposed Then SharedMethods.EnsureVisibleOnScreen(Me)
                        End Sub))
                Else
                    SharedMethods.EnsureVisibleOnScreen(Me)
                End If
            Catch
            End Try
        End Sub

        ''' <summary>Persists the include-config preference.</summary>
        Private Sub OnIncludeConfigChanged(sender As Object, e As EventArgs)
            Try
                My.Settings.HelpMeIncludeConfig = _chkIncludeConfig.Checked
                My.Settings.Save()
            Catch
            End Try
        End Sub

        ''' <summary>
        ''' Applies TopMost based on `_chkNoTopMost`.
        ''' </summary>
        Private Sub ApplyTopMostBehavior()
            ' If unchecked => stay always on top
            If Not Me.Visible OrElse (_conversation IsNot Nothing AndAlso _conversation.Docked) OrElse (_chkNoTopMost IsNot Nothing AndAlso _chkNoTopMost.Checked) Then
                Me.TopMost = False
            Else
                Me.TopMost = True
            End If
        End Sub

        ''' <summary>
        ''' Loads persisted window settings, initializes the chat HTML document, restores persisted chat
        ''' content, and generates a welcome message when needed.
        ''' </summary>
        Private Async Sub OnLoadForm(sender As Object, e As EventArgs)
            If _helpLoaded Then Return
            _helpLoaded = True
            Dbg("OnLoadForm start")
            Try
                If My.Settings.HelpMeFormLocation <> System.Drawing.Point.Empty AndAlso My.Settings.HelpMeFormSize <> System.Drawing.Size.Empty Then
                    Me.Location = My.Settings.HelpMeFormLocation
                    Me.Size = My.Settings.HelpMeFormSize
                Else
                    Dim area = Screen.PrimaryScreen.WorkingArea
                    Dim w = System.Math.Max(Me.MinimumSize.Width, System.Math.Min(1020, area.Width * 9 \ 10))
                    Dim h = System.Math.Max(Me.MinimumSize.Height, System.Math.Min(720, area.Height * 9 \ 10))
                    Me.Location = New System.Drawing.Point(area.Left + (area.Width - w) \ 2, area.Top + (area.Height - h) \ 2)
                    Me.Size = New System.Drawing.Size(w, h)
                End If
                SharedMethods.EnsureVisibleOnScreen(Me)
            Catch ex As Exception
                Dbg("Restore bounds error: " & ex.Message)
            End Try

            ' Load persisted TopMost choice (default False => window stays on top)
            Try
                _chkNoTopMost.Checked = My.Settings.HelpMeNoTopMost
            Catch
                _chkNoTopMost.Checked = False
            End Try

            ' Load persisted IncludeConfig choice
            Try
                _chkIncludeConfig.Checked = My.Settings.HelpMeIncludeConfig
            Catch
                _chkIncludeConfig.Checked = False
            End Try

            ApplyTopMostBehavior()

            InitializeChatHtml()

            If Not String.IsNullOrEmpty(My.Settings.LastHelpMeChatHtml) Then
                AppendHtml(My.Settings.LastHelpMeChatHtml)
            ElseIf Not String.IsNullOrEmpty(My.Settings.LastHelpMeChat) Then
                AppendTranscriptToHtml(My.Settings.LastHelpMeChat)
            Else
                Await SafeGenerateWelcomeAsync()
            End If
        End Sub

        ''' <summary>
        ''' Persists transcript/HTML and window settings when the form closes.
        ''' </summary>
        Private Sub OnFormClosing(sender As Object, e As FormClosingEventArgs)
            Try
            If Not _formLifetimeCts.IsCancellationRequested Then _formLifetimeCts.Cancel()
            Catch ex As System.Exception
                System.Diagnostics.Debug.WriteLine("Form lifetime cancellation failed: " & ex.Message)
            End Try
            Dbg("OnFormClosing")
            Try
                PersistTranscriptLimited()
                PersistChatHtml()
                Try
                    RemoveHandler Microsoft.Win32.SystemEvents.DisplaySettingsChanged, AddressOf OnDisplaySettingsChanged
                Catch
                End Try
                If Me.WindowState = FormWindowState.Normal Then
                    My.Settings.HelpMeFormLocation = Me.Location
                    My.Settings.HelpMeFormSize = Me.Size
                Else
                    My.Settings.HelpMeFormLocation = Me.RestoreBounds.Location
                    My.Settings.HelpMeFormSize = Me.RestoreBounds.Size
                End If
                My.Settings.HelpMeNoTopMost = _chkNoTopMost.Checked
                My.Settings.HelpMeIncludeConfig = _chkIncludeConfig.Checked
                My.Settings.Save()
            Catch ex As Exception
                Dbg("OnFormClosing error: " & ex.Message)
            End Try
        End Sub

        ''' <summary>
        ''' Sends the current input text: renders user text, appends it to history, shows "Thinking...",
        ''' and starts LLM invocation asynchronously.
        ''' </summary>
        Private Async Sub OnSend(sender As System.Object, e As System.EventArgs)
            If Not _btnSend.Enabled OrElse _formLifetimeCts.IsCancellationRequested Then Return
            Dim userText = _txtInput.Text.Trim()
            Dbg($"OnSend len={userText.Length}")
            If userText.Length = 0 Then Return

            _previousQuestion = userText
            AppendUserHtml(userText)
            _history.Add(("user", userText))
            _txtInput.Clear()
            ShowAssistantThinking()
            _conversation?.SetBusy(True)
            Try
                Await SendAsync(userText)
            Finally
                Ui(Sub()
                       If Not _formLifetimeCts.IsCancellationRequested Then _conversation?.SetBusy(False)
                   End Sub)
            End Try
        End Sub

        ''' <summary>
        ''' Clears the conversation state, resets persisted chat, and then generates a new welcome.
        ''' </summary>
        Private Async Sub OnClear(sender As Object, e As EventArgs)
            If Not _btnClear.Enabled Then Return
            _previousQuestion = ""
            Dbg("OnClear start")
            Try
                _history.Clear()
                SharedMethods.ResetSemanticSearchConversationState(_semanticConversationState)
                InitializeChatHtml()

                My.Settings.LastHelpMeChat = ""
                My.Settings.LastHelpMeChatHtml = ""
                My.Settings.Save()
                Dbg("State cleared & saved")
                Await SafeGenerateWelcomeAsync().ConfigureAwait(False)
            Catch ex As Exception
                Dbg("OnClear error: " & ex.Message)
            Finally
                If Not _formLifetimeCts.IsCancellationRequested AndAlso Not Me.IsDisposed Then
                    If _txtInput.InvokeRequired Then
                        Try
                            _txtInput.BeginInvoke(New System.Windows.Forms.MethodInvoker(
                                Sub()
                                    If Not Me.IsDisposed AndAlso Not _formLifetimeCts.IsCancellationRequested Then FocusHelpInput()
                                End Sub))
                        Catch ex As System.Exception
                            ' Host handle was already destroyed.
                        End Try
                    Else
                        FocusHelpInput()
                    End If
                End If
            End Try
        End Sub

        ''' <summary>Closes the form.</summary>
        Private Sub OnClose(sender As Object, e As EventArgs)
            Dbg("OnClose")
            Me.Close()
        End Sub

        ''' <summary>
        ''' Handles keyboard shortcuts in the input box (Enter sends; Escape closes).
        ''' </summary>
        Private Sub OnInputKeyDown(sender As Object, e As KeyEventArgs)
            If e.Control AndAlso e.KeyCode = System.Windows.Forms.Keys.P Then
                e.SuppressKeyPress = True
                HelpAction("previous")
            ElseIf e.KeyCode = System.Windows.Forms.Keys.Enter AndAlso Not e.Shift Then
                e.SuppressKeyPress = True
                OnSend(Me, EventArgs.Empty)
            ElseIf e.KeyCode = Keys.Escape Then
                Me.Close()
            End If
        End Sub

        ''' <summary>
        ''' Generates the welcome message, ensuring only one welcome is generated concurrently.
        ''' </summary>
        Private Async Function SafeGenerateWelcomeAsync() As Task
            If _formLifetimeCts.IsCancellationRequested Then Return
            If Interlocked.CompareExchange(_welcomeInProgress, 1, 0) <> 0 Then
                Dbg("SafeGenerateWelcomeAsync skipped: already running")
                Exit Function
            End If
            Try
                _conversation?.SetBusy(True)
                Await GenerateWelcomeAsync()
            Catch ex As Exception
                Dbg("SafeGenerateWelcomeAsync fatal: " & ex.Message)
                If _formLifetimeCts.IsCancellationRequested Then Return
                RemoveAssistantThinking()
                AppendAssistantMarkdown("*(Welcome failed: " & System.Security.SecurityElement.Escape(ex.Message) & ")*")
            Finally
                Interlocked.Exchange(_welcomeInProgress, 0)
                Ui(Sub()
                       If Not _formLifetimeCts.IsCancellationRequested Then _conversation?.SetBusy(False)
                   End Sub)
            End Try
        End Function

        ''' <summary>
        ''' Builds the welcome prompt, invokes the LLM, appends the response, and persists chat HTML.
        ''' </summary>
        Private Async Function GenerateWelcomeAsync() As Task
            Dbg("GenerateWelcomeAsync start")
            Dim langName As String = If(String.IsNullOrWhiteSpace(_hostLanguage),
                                        System.Globalization.CultureInfo.CurrentUICulture.DisplayName,
                                        _hostLanguage)
            Dim partOfDay As String = GetPartOfDay()
            Dim manualText As String = Await GetManualAvailabilityTextAsync().ConfigureAwait(False)
            If _formLifetimeCts.IsCancellationRequested Then Return
            Dim systemPrompt As String
            Dim userPrompt As String = ""

            manualText = manualText.Trim()
            If IsManualLoadError(manualText) Then
                systemPrompt = $"Generate a brief, friendly {langName} welcome that naturally references it is {partOfDay} now, but explain that you cannot work because the configured manual could not be loaded. Start the reply with exactly 'Manual access error:'. Include the provided error details and advise checking the configured file path or URL."
                userPrompt = manualText
            ElseIf manualText = "" Then
                systemPrompt = $"Generate a brief, friendly {langName} welcome that naturally references it is {partOfDay} now, but tell the user that you can't work because you have no access to the manual (which needs to be configured and is retrieved either via an URL or file path; most likely, the path/URL is wrong or not working). Advise that the configured source should be checked or configured as per the manual."
            Else
                systemPrompt = $"Generate a brief, friendly {langName} welcome that naturally references it is {partOfDay} now and asks what you can do. Do NOT state your name. One short short sentence, not talkative."
            End If

            Dim answer As String = ""
            Try
                Dim sw = Stopwatch.StartNew()
                answer = Await CallHelpMeLlmAsync(systemPrompt, userPrompt).ConfigureAwait(False)
                sw.Stop()
                Dbg($"Welcome LLM ms={sw.ElapsedMilliseconds} rawLen={If(answer, "").Length}")
            Catch ex As Exception
                Dbg("Welcome LLM error: " & ex.Message)
                answer = "Hello! How can I help?"
            End Try

            If _formLifetimeCts.IsCancellationRequested Then Return
            answer = If(answer, "").Trim()
            If IsManualLoadError(manualText) Then
                answer = EnsureManualAccessErrorPrefix(answer, manualText)
            End If

            AppendAssistantMarkdown(answer)
            _history.Add(("assistant", answer))
            PersistChatHtml()
            Dbg("GenerateWelcomeAsync done")
        End Function

        Private Function BuildHelpMeUserPrompt(
            userText As String,
            sourceText As String,
            conversation As String,
            Optional previousDraft As String = "",
            Optional verificationNotes As String = ""
        ) As String

            Dim builder As New System.Text.StringBuilder()
            builder.AppendLine("User question:")
            builder.AppendLine(userText)
            builder.AppendLine()
            builder.AppendLine("Manual:")
            builder.AppendLine(sourceText)
            builder.AppendLine()
            builder.AppendLine("Conversation so far:")
            builder.AppendLine(conversation)

            If Not String.IsNullOrWhiteSpace(previousDraft) Then
                builder.AppendLine()
                builder.AppendLine("Previous draft; rewrite it completely from the supplied original sources:")
                builder.AppendLine(previousDraft)
            End If

            If Not String.IsNullOrWhiteSpace(verificationNotes) Then
                builder.AppendLine()
                builder.AppendLine("Verifier findings that must be corrected:")
                builder.AppendLine(verificationNotes)
            End If

            If _chkIncludeConfig.Checked Then
                Dim configContent As String = GetConfigurationContent()
                If Not String.IsNullOrEmpty(configContent) Then
                    builder.AppendLine()
                    builder.AppendLine(configContent)
                End If
            End If

            Return builder.ToString()
        End Function

        Private Shared Function ShouldForceFullSemanticScan(userText As String) As Boolean
            Dim value As String = If(userText, "")
            Dim indicators As String() = {
                "gründlich",
                "vollständig durchsuchen",
                "alles durchsuchen",
                "komplette suche",
                "exhaustive",
                "search everything",
                "thorough search"
            }

            For Each indicator As String In indicators
                If value.IndexOf(indicator, System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                    Return True
                End If
            Next

            Return False
        End Function

        Private Shared Function BuildVerificationNotes(
            verification As SharedMethods.SemanticSearchResponseVerificationResult
        ) As String

            If verification Is Nothing Then
                Return ""
            End If

            Dim builder As New System.Text.StringBuilder()

            If verification.UnsupportedClaims IsNot Nothing AndAlso
               verification.UnsupportedClaims.Count > 0 Then
                builder.AppendLine("Unsupported claims:")
                For Each value As String In verification.UnsupportedClaims
                    builder.AppendLine("- " & value)
                Next
            End If

            If verification.MissingDetails IsNot Nothing AndAlso
               verification.MissingDetails.Count > 0 Then
                builder.AppendLine("Missing details:")
                For Each value As String In verification.MissingDetails
                    builder.AppendLine("- " & value)
                Next
            End If

            If Not String.IsNullOrWhiteSpace(verification.RevisedSearchIntent) Then
                builder.AppendLine("Revised search intent: " & verification.RevisedSearchIntent)
            End If

            Return builder.ToString().Trim()
        End Function

        ''' <summary>
        ''' Builds the user prompt, retrieves only relevant original source segments when possible,
        ''' invokes the LLM and verifies the generated response.
        ''' </summary>
        Private Async Function SendAsync(userText As String) As System.Threading.Tasks.Task
            If _formLifetimeCts.IsCancellationRequested Then Return
            Dbg("SendAsync start")

            Try
                Dim stopwatch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
                Dim hostInfo As String = If(
                    String.IsNullOrEmpty(_hostAppName),
                    "",
                    $" (Host application (and version of {AN} add-in): Microsoft {_hostAppName})")
                Dim systemPrompt As String = _context.SP_HelpMe & hostInfo
                Dim conversation As String = BuildConversationForLlm()
                Dim configuredPath As String = If(
                    _context IsNot Nothing,
                    ExpandEnvironmentVariables(_context.INI_HelpMeInkyPath),
                    "")
                Dim sourceText As String = ""
                Dim retrieval As SharedMethods.SemanticSearchRetrievalResult = Nothing

                Dim isRemote As Boolean =
                    configuredPath.StartsWith("http://", System.StringComparison.OrdinalIgnoreCase) OrElse
                    configuredPath.StartsWith("https://", System.StringComparison.OrdinalIgnoreCase)
                Dim retrievalPath As String = configuredPath

                If isRemote Then
                    retrievalPath = Await EnsureLocalSemanticSearchIndexPathAsync(
                        configuredPath,
                        AddressOf UpdateAssistantThinking).ConfigureAwait(False)
                End If

                Dim retrievalIndexed As Boolean =
                    Not String.IsNullOrWhiteSpace(retrievalPath) AndAlso
                    SharedMethods.IsPotentiallySemanticSearchIndexedTextFile(retrievalPath)

                Dim retrievalOptions As New SharedMethods.SemanticSearchRetrievalOptions() With {
                    .MinimumSelectedSegments = 1,
                    .MaximumSelectedSegments = 8,
                    .MaximumTotalSegments = 24,
                    .ContextBytesBefore = 2048,
                    .ContextBytesAfter = 2048,
                    .MergeGapBytes = 0,
                    .SpecialTaskName = "HelpMe",
                    .IncludePreviouslyUsedIds = True,
                    .MaximumPreviouslyUsedIds = 4,
                    .IncludeAdjacentToPreviouslyUsedIds = True,
                    .EnableFullScanFallback = True,
                    .ForceFullScan = ShouldForceFullSemanticScan(userText),
                    .FallbackWhenPotentiallyMissing = True,
                    .MinimumSelectionRelevance = 0.35R,
                    .FullScanMinimumRelevance = 0.5R,
                    .MaximumFullScanSegments = 8,
                    .MaximumReloadRounds = 2,
                    .MaximumLlmAttempts = 2,
                    .MaximumConversationCharacters = 12000
                }

                If retrievalIndexed Then
                    UpdateAssistantThinking("Searching indexed manual...")

                    retrieval = Await SharedMethods.RetrieveSemanticSearchAsync(
                        retrievalPath,
                        _context,
                        userText,
                        conversation,
                        _semanticConversationState,
                        retrievalOptions).ConfigureAwait(False)

                    If retrieval IsNot Nothing AndAlso retrieval.IsIndexed Then
                        sourceText = retrieval.ReducedSourceText

                        systemPrompt &=
                            " Answer exclusively from the supplied original SOURCE excerpts. " &
                            "Do not invent functions, steps or UI elements. Preserve exact UI terms, " &
                            "prerequisites, restrictions and warnings. If the excerpts are insufficient, " &
                            "state that clearly. Do not expose internal SOURCE IDs or append a 'Sources:' line."

                        If String.IsNullOrWhiteSpace(sourceText) Then
                            UpdateAssistantThinking("Indexed manual — no relevant material found.")
                            sourceText =
                                "No relevant original source excerpts were found in the indexed source. " &
                                "Do not invent an answer; explain that the available source does not contain enough information."
                        Else
                            Dim matchCount As Integer =
                                If(retrieval.SelectedEntryIds IsNot Nothing, retrieval.SelectedEntryIds.Count, 0)
                            UpdateAssistantThinking($"Indexed manual — {matchCount:N0} relevant segment(s) found. Drafting answer...")
                        End If
                    Else
                        UpdateAssistantThinking("Indexed manual unavailable. Falling back to the full manual...")
                    End If
                End If

                ' Normale Dateien, URLs und ungültige Indizes verwenden unverändert den bisherigen Pfad.
                If retrieval Is Nothing OrElse Not retrieval.IsIndexed Then
                    Dbg($"Semantic retrieval skipped (isRemote={isRemote}, indexed={retrievalIndexed}, retrievalPath='{retrievalPath}') - sending full manual")
                    sourceText = Await GetManualOnceAsync().ConfigureAwait(False)
                End If

                sourceText = If(sourceText, "").Trim()

                If IsManualLoadError(sourceText) Then
                    systemPrompt &=
                        " If the manual section contains an 'Error loading HelpMeInky manual...' entry, " &
                        "treat it as a hard failure to access the manual. Return a concise error response " &
                        "that includes the failure details. Start with exactly 'Manual access error:'. " &
                        "Do not invent manual content."
                ElseIf sourceText.Length = 0 Then
                    sourceText = "No manual configured."
                End If

                Dim answer As String = Await CallHelpMeLlmAsync(
                    systemPrompt,
                    BuildHelpMeUserPrompt(userText, sourceText, conversation)).ConfigureAwait(False)
                If _formLifetimeCts.IsCancellationRequested Then Return
                answer = If(answer, "").Trim()

                If IsManualLoadError(sourceText) Then
                    answer = EnsureManualAccessErrorPrefix(answer, sourceText)
                End If

                Dim lastVerification As SharedMethods.SemanticSearchResponseVerificationResult = Nothing

                If retrieval IsNot Nothing AndAlso
                   retrieval.IsIndexed AndAlso
                   Not String.IsNullOrWhiteSpace(retrieval.ReducedSourceText) Then

                    For reloadRound As Integer = 0 To retrievalOptions.MaximumReloadRounds
                        lastVerification = Await SharedMethods.VerifySemanticSearchResponseAsync(
                            retrievalPath,
                            _context,
                            "HelpMe",
                            userText,
                            conversation,
                            retrieval,
                            answer,
                            maximumLlmAttempts:=retrievalOptions.MaximumLlmAttempts,
                            maximumConversationCharacters:=retrievalOptions.MaximumConversationCharacters).ConfigureAwait(False)

                        If lastVerification Is Nothing OrElse
                           (lastVerification.Supported AndAlso Not lastVerification.RequiresMoreSources) Then
                            Exit For
                        End If

                        If reloadRound >= retrievalOptions.MaximumReloadRounds Then
                            Exit For
                        End If

                        UpdateAssistantThinking("Indexed manual — loading additional relevant segments...")

                        Dim additional As SharedMethods.SemanticSearchRetrievalResult =
                            Await SharedMethods.RetrieveAdditionalSemanticSearchSourcesAsync(
                                retrievalPath,
                                _context,
                                userText,
                                conversation,
                                retrieval,
                                lastVerification,
                                retrievalOptions).ConfigureAwait(False)

                        If additional Is Nothing OrElse
                           String.IsNullOrWhiteSpace(additional.ReducedSourceText) Then
                            Exit For
                        End If

                        Dim knownIds As New System.Collections.Generic.HashSet(Of String)(
                            retrieval.SelectedEntryIds,
                            System.StringComparer.OrdinalIgnoreCase)

                        For Each id As String In additional.SelectedEntryIds
                            If knownIds.Add(id) Then
                                retrieval.SelectedEntryIds.Add(id)
                            End If
                        Next

                        Dim combinedRetrieval As SharedMethods.SemanticSearchRetrievalResult =
                            Await SharedMethods.LoadAdditionalSemanticSearchSourcesAsync(
                                retrievalPath,
                                retrieval.SelectedEntryIds,
                                retrievalOptions).ConfigureAwait(False)

                        retrieval.LoadedSources = combinedRetrieval.LoadedSources
                        retrieval.ReducedSourceText = combinedRetrieval.ReducedSourceText
                        sourceText = retrieval.ReducedSourceText

                        Dim expandedMatchCount As Integer =
                            If(retrieval.SelectedEntryIds IsNot Nothing, retrieval.SelectedEntryIds.Count, 0)
                        UpdateAssistantThinking($"Indexed manual — {expandedMatchCount:N0} relevant segment(s) loaded. Revising answer...")

                        answer = Await CallHelpMeLlmAsync(
                            systemPrompt,
                            BuildHelpMeUserPrompt(
                                userText,
                                sourceText,
                                conversation,
                                answer,
                                BuildVerificationNotes(lastVerification))).ConfigureAwait(False)
                        answer = If(answer, "").Trim()
                    Next

                    ' Falls nach allen Nachladerunden noch ungestützte Aussagen vorhanden sind,
                    ' wird ein letzter strikt quellengebundener Korrekturdurchlauf ausgeführt.
                    If lastVerification IsNot Nothing AndAlso
                       (Not lastVerification.Supported OrElse lastVerification.RequiresMoreSources) Then
                        answer = Await CallHelpMeLlmAsync(
                            systemPrompt &
                                " Remove every unsupported claim identified by the verifier. " &
                                "Where the sources are insufficient, explicitly say so instead of guessing.",
                            BuildHelpMeUserPrompt(
                                userText,
                                sourceText,
                                conversation,
                                answer,
                                BuildVerificationNotes(lastVerification))).ConfigureAwait(False)
                        answer = If(answer, "").Trim()

                        Dim finalVerification As SharedMethods.SemanticSearchResponseVerificationResult =
                            Await SharedMethods.VerifySemanticSearchResponseAsync(
                                retrievalPath,
                                _context,
                                "HelpMe",
                                userText,
                                conversation,
                                retrieval,
                                answer,
                                maximumLlmAttempts:=retrievalOptions.MaximumLlmAttempts,
                                maximumConversationCharacters:=retrievalOptions.MaximumConversationCharacters).ConfigureAwait(False)

                        If finalVerification IsNot Nothing AndAlso
                           (Not finalVerification.Supported OrElse finalVerification.RequiresMoreSources) Then
                            answer &= vbCrLf & vbCrLf &
                                "*The available source excerpts do not support a more complete answer.*"
                        End If
                    End If

                    SharedMethods.UpdateSemanticSearchConversationState(
                        _semanticConversationState,
                        retrieval)
                End If

                Dim semanticSourceIdsForDebug As String = ""
                If retrieval IsNot Nothing AndAlso
                   retrieval.IsIndexed AndAlso
                   retrieval.SelectedEntryIds IsNot Nothing Then

                    semanticSourceIdsForDebug = String.Join(
                        ", ",
                        retrieval.SelectedEntryIds.
                            Where(Function(id As String) Not String.IsNullOrWhiteSpace(id)).
                            Distinct(System.StringComparer.OrdinalIgnoreCase))
                End If

                Dim sourcesLine As String = ""
                answer = RemoveTrailingSourcesLine(answer, sourcesLine)

                If Not String.IsNullOrWhiteSpace(sourcesLine) Then
                    Dbg("SemanticSearch LLM output " & sourcesLine)
                End If

                If Not String.IsNullOrWhiteSpace(semanticSourceIdsForDebug) Then
                    Dbg("SemanticSearch selected IDs: " & semanticSourceIdsForDebug)
                End If

                stopwatch.Stop()
                Dbg($"SendAsync ms={stopwatch.ElapsedMilliseconds} ansLen={answer.Length}")

                RemoveAssistantThinking()
                AppendAssistantMarkdown(answer)
                _history.Add(("assistant", answer))
                PersistChatHtml()
            Catch ex As System.Exception
                Dbg("SendAsync error: " & ex.Message)
                RemoveAssistantThinking()
                AppendAssistantMarkdown("*(Error: " & System.Security.SecurityElement.Escape(ex.Message) & ")*")
            End Try
        End Function


        ''' <summary>
        ''' Reads known configuration files and returns a single string block to be appended to the LLM prompt.
        ''' API keys are redacted by `SanitizeConfigContent`.
        ''' </summary>
        Private Function GetConfigurationContent() As String
            Try
                Dim sb As New StringBuilder()
                sb.AppendLine("<Configuration Files>")

                Dim mainSource As String = ""
                Dim mainReadPath As String = ""
                Try
                    mainSource = GetActiveConfigSource(_context)
                    mainReadPath = ConfigurationResourceLoader.ResolveForRead(mainSource, "redink.ini")
                Catch ex As System.Exception
                    sb.AppendLine("<Main Configuration>")
                    sb.AppendLine("Source: " & ConfigurationResourceLoader.GetSafeSourceIdentifier(mainSource))
                    sb.AppendLine("Error reading configuration: " & ex.Message)
                    sb.AppendLine("</Main Configuration>")
                End Try

                If Not String.IsNullOrWhiteSpace(mainReadPath) AndAlso File.Exists(mainReadPath) Then
                    sb.AppendLine($"<Main Configuration ({AN2}.ini)>")
                    sb.AppendLine("Source: " & ConfigurationResourceLoader.GetSafeSourceIdentifier(mainSource))
                    Try
                        sb.AppendLine(SanitizeConfigContent(File.ReadAllText(mainReadPath)))
                    Catch ex As System.Exception
                        sb.AppendLine($"Error reading file: {ex.Message}")
                    End Try
                    sb.AppendLine("</Main Configuration>")
                End If

                Try
                    Dim defaultPaths = SharedMethods.DefaultINIPaths
                    For Each kvp In defaultPaths
                        Dim p = ExpandEnvironmentVariables(kvp.Value)
                        If File.Exists(p) AndAlso Not String.Equals(p, mainReadPath, StringComparison.OrdinalIgnoreCase) Then
                            sb.AppendLine($"<{kvp.Key} Configuration>")
                            sb.AppendLine($"Source: {p}")
                            Try
                                sb.AppendLine(SanitizeConfigContent(File.ReadAllText(p)))
                            Catch ex As System.Exception
                                sb.AppendLine($"Error reading file: {ex.Message}")
                            End Try
                            sb.AppendLine($"</{kvp.Key} Configuration>")
                        End If
                    Next
                Catch
                End Try

                AppendConfigurationResource(sb, "Alternate Model Configuration", _context.INI_AlternateModelPath, mainReadPath)
                AppendConfigurationResource(sb, "Special Service Configuration", _context.INI_SpecialServicePath, mainReadPath)

                sb.AppendLine("</Configuration Files>")
                Return sb.ToString()
            Catch ex As System.Exception
                Dbg($"GetConfigurationContent error: {ex.Message}")
                Return $"<Configuration Files>Error retrieving configuration: {ex.Message}</Configuration Files>"
            End Try
        End Function

        Private Sub AppendConfigurationResource(ByVal sb As StringBuilder,
                                                ByVal label As String,
                                                ByVal source As String,
                                                ByVal mainReadPath As String)
            If String.IsNullOrWhiteSpace(source) Then Return

            sb.AppendLine("<" & label & ">")
            sb.AppendLine("Source: " & ConfigurationResourceLoader.GetSafeSourceIdentifier(source))
            Try
                Dim readPath As String = ConfigurationResourceLoader.ResolveForRead(source, label)
                If Not String.Equals(readPath, mainReadPath, StringComparison.OrdinalIgnoreCase) Then
                    sb.AppendLine(SanitizeConfigContent(File.ReadAllText(readPath)))
                End If
            Catch ex As System.Exception
                sb.AppendLine("Error reading configuration: " & ex.Message)
            End Try
            sb.AppendLine("</" & label & ">")
        End Sub

        ''' <summary>
        ''' Redacts API keys and removes comment lines from INI-like configuration text before sending it to the LLM.
        ''' </summary>
        Private Function SanitizeConfigContent(content As String) As String
            If String.IsNullOrEmpty(content) Then Return content

            Dim lines = content.Split({vbCrLf, vbLf, vbCr}, StringSplitOptions.None)
            Dim result As New StringBuilder()

            For Each line In lines
                Dim trimmedLine = line.TrimStart()

                ' Skip comment lines (starting with ;)
                If trimmedLine.StartsWith(";") Then
                    Continue For
                End If

                ' Check if this line contains an API key
                Dim apiKeyMatch = Regex.Match(line, "^(\s*APIKey(?:_2)?)\s*=\s*(.*)$", RegexOptions.IgnoreCase)
                If apiKeyMatch.Success Then
                    Dim key = apiKeyMatch.Groups(1).Value
                    Dim value = apiKeyMatch.Groups(2).Value.Trim()
                    If String.IsNullOrWhiteSpace(value) Then
                        ' Keep blank API keys as is
                        result.AppendLine(line)
                    Else
                        ' Replace non-blank API keys with placeholder
                        result.AppendLine($"{key}=[for security reasons, you are not provided with the real API key contained in this file]")
                    End If
                Else
                    ' Keep non-API key lines as is
                    result.AppendLine(line)
                End If
            Next

            Return result.ToString().TrimEnd()
        End Function

        ''' <summary>
        ''' Invokes the LLM for HelpMe. Optionally switches to a special model configuration for this task.
        ''' Serialized via `_modelSemaphore` to avoid concurrent model switching/restores.
        ''' </summary>
        Private Async Function CallHelpMeLlmAsync(systemPrompt As String, userPrompt As String) As Task(Of String)
            _formLifetimeCts.Token.ThrowIfCancellationRequested()
            If _context Is Nothing Then Return ""
            If Not String.IsNullOrEmpty(_hostAppName) AndAlso systemPrompt.IndexOf(_hostAppName, StringComparison.OrdinalIgnoreCase) < 0 Then
                systemPrompt &= $" (This chat runs inside Microsoft {_hostAppName}.)"
            End If

            If Not _helpMeAltResolved Then
                _helpMeAltAvailable = False
                If Not String.IsNullOrWhiteSpace(_context.INI_AlternateModelPath) Then
                    If SharedMethods.GetSpecialTaskModel(_context, _context.INI_AlternateModelPath, "HelpMe") Then
                        _helpMeAltAvailable = True
                    End If
                End If
                _helpMeAltResolved = True
                Dbg($"Alternate HelpMe model available={_helpMeAltAvailable}")
            End If

            Await _modelSemaphore.WaitAsync(_formLifetimeCts.Token).ConfigureAwait(False)
            Dim backupConfig As ModelConfig = Nothing
            Dim appliedAlternate As Boolean = False
            Dim useSecondApi As Boolean = False
            Dim timeout As Long = 0

            Try
                If _helpMeAltAvailable Then
                    backupConfig = SharedMethods.GetCurrentConfig(_context)
                    useSecondApi = True
                    appliedAlternate = True
                    timeout = If(_context.INI_Timeout_2 > 0, _context.INI_Timeout_2, _context.INI_Timeout)
                Else
                    timeout = _context.INI_Timeout
                End If

                Return Await SharedMethods.LLM(_context,
                                           systemPrompt,
                                           userPrompt,
                                           "",
                                           "",
                                           timeout,
                                           useSecondApi,
                                           True,
                                           cancellationToken:=_formLifetimeCts.Token).ConfigureAwait(False)
            Finally
                If appliedAlternate AndAlso backupConfig IsNot Nothing Then
                    SharedMethods.RestoreDefaults(_context, backupConfig)
                End If
                _modelSemaphore.Release()
            End Try
        End Function

        ''' <summary>
        ''' Checks whether the configured manual is available without loading the full manual text when
        ''' a semantic-search index can be used.
        ''' </summary>
        Private Async Function GetManualAvailabilityTextAsync() As System.Threading.Tasks.Task(Of String)
            Dim configuredPath As String = If(
                _context IsNot Nothing,
                ExpandEnvironmentVariables(_context.INI_HelpMeInkyPath),
                "")

            If String.IsNullOrWhiteSpace(configuredPath) Then
                Return ""
            End If

            Dim retrievalPath As String = Await EnsureLocalSemanticSearchIndexPathAsync(
                configuredPath,
                AddressOf UpdateAssistantThinking).ConfigureAwait(False)

            If Not String.IsNullOrWhiteSpace(retrievalPath) AndAlso
               SharedMethods.IsPotentiallySemanticSearchIndexedTextFile(retrievalPath) Then

                Dim cacheItem As SharedMethods.SemanticSearchIndexCacheItem =
                    Await SharedMethods.TryGetSemanticSearchIndexAsync(retrievalPath).ConfigureAwait(False)

                If cacheItem IsNot Nothing Then
                    Return "The configured indexed source is available."
                End If
            End If

            Return Await GetManualOnceAsync().ConfigureAwait(False)
        End Function

        ''' <summary>
        ''' Returns a local file path for semantic-search retrieval. Remote indexed manuals are cached to
        ''' a deterministic temp file and refreshed at least every 72 hours.
        ''' </summary>
        Private Async Function EnsureLocalSemanticSearchIndexPathAsync(
            pathOrUrl As String,
            Optional statusReporter As System.Action(Of String) = Nothing) As System.Threading.Tasks.Task(Of String)

            Return Await ResolveSemanticSearchIndexPathAsync(pathOrUrl, statusReporter).ConfigureAwait(False)
        End Function

        ''' <summary>
        ''' Resolves a local semantic-search index path for a local or remote HelpMeInky
        ''' manual source. Remote sources use the same deterministic cache/refresh path as
        ''' the HelpMeInky UI, so other hosts (for example AutoPilot inability handling) do
        ''' not silently fall back to loading a remote indexed manual as one large text blob.
        ''' </summary>
        Public Shared Async Function ResolveSemanticSearchIndexPathAsync(
            pathOrUrl As String,
            Optional statusReporter As System.Action(Of String) = Nothing) As System.Threading.Tasks.Task(Of String)

            Dim localPath As String = Await EnsureLocalManualFileCopyAsync(
                pathOrUrl,
                "Indexed manual — downloading refreshed source...",
                statusReporter).ConfigureAwait(False)
            If String.IsNullOrWhiteSpace(localPath) Then
                Return ""
            End If

            If SharedMethods.IsPotentiallySemanticSearchIndexedTextFile(localPath) Then
                Return localPath
            End If

            Return ""
        End Function

        ''' <summary>
        ''' Returns a local file path for a manual source. Remote URLs are cached to a deterministic temp
        ''' file and refreshed at least every 72 hours.
        ''' </summary>
        Private Shared Async Function EnsureLocalManualFileCopyAsync(
            pathOrUrl As String,
            Optional downloadStatusText As String = "",
            Optional statusReporter As System.Action(Of String) = Nothing) As System.Threading.Tasks.Task(Of String)

            Dim source As String = If(pathOrUrl, "").Trim()
            If String.IsNullOrWhiteSpace(source) Then
                Return ""
            End If

            Dim isRemote As Boolean =
                source.StartsWith("http://", System.StringComparison.OrdinalIgnoreCase) OrElse
                source.StartsWith("https://", System.StringComparison.OrdinalIgnoreCase)

            If Not isRemote Then
                Return source
            End If

            Dim freshCachePath As String = GetFreshRemoteManualCachePath(source)
            If Not String.IsNullOrWhiteSpace(freshCachePath) Then
                Return freshCachePath
            End If

            If statusReporter IsNot Nothing AndAlso
               Not String.IsNullOrWhiteSpace(downloadStatusText) Then
                statusReporter(downloadStatusText)
            End If

            Await _remoteManualCacheSemaphore.WaitAsync().ConfigureAwait(False)

            Try
                freshCachePath = GetFreshRemoteManualCachePath(source)
                If Not String.IsNullOrWhiteSpace(freshCachePath) Then
                    Return freshCachePath
                End If

                Dim candidateUrls As List(Of String) = BuildRemoteManualCandidateUrls(source)
                Dim lastFailure As String = ""

                For Each candidateUrl As String In candidateUrls
                    Try
                        Dim response = Await SharedMethods.SendHttpRequestAsync(
                            New SharedMethods.SharedHttpRequest() With {
                                .Url = candidateUrl,
                                .Method = "GET",
                                .TimeoutMs = 30000,
                                .UserAgent = "RedInk/1.0 (+https://redink.ai)",
                                .Accept = "application/pdf, application/vnd.openxmlformats-officedocument.wordprocessingml.document, application/rtf, text/*, application/octet-stream, */*",
                                .StackPreference = SharedMethods.HttpStackPreference.PreferConfiguredDefault
                            }).ConfigureAwait(False)

                        If response Is Nothing Then
                            lastFailure = "The HTTP request returned no response."
                            Continue For
                        End If

                        If response.StatusCode < 200 OrElse response.StatusCode >= 300 Then
                            lastFailure = $"The server returned HTTP status {response.StatusCode}."
                            Continue For
                        End If

                        Dim data As Byte() = If(response.BodyBytes, New Byte() {})
                        If data.Length = 0 Then
                            lastFailure = "The download succeeded, but the response body was empty."
                            Continue For
                        End If

                        Dim mediaType As String = ""
                        If Not String.IsNullOrEmpty(response.ContentType) Then
                            mediaType = response.ContentType.ToLowerInvariant()
                        End If

                        Dim cachedText As String = Nothing
                        Dim extension As String = DetectRemoteManualExtension(candidateUrl, mediaType, data)

                        If String.IsNullOrWhiteSpace(extension) Then
                            cachedText = DecodeRemoteManualText(data, response.CharSet)
                            If String.IsNullOrWhiteSpace(cachedText) Then
                                lastFailure = "The downloaded content is not a supported manual file format."
                                Continue For
                            End If

                            If LooksLikeHtml(cachedText) Then
                                extension = ".html"
                            Else
                                extension = ".txt"
                            End If
                        End If

                        Dim cachePath As String = GetRemoteManualCacheFilePath(source, extension)
                        Dim cacheDirectory As String = Path.GetDirectoryName(cachePath)
                        If Not String.IsNullOrWhiteSpace(cacheDirectory) Then
                            Directory.CreateDirectory(cacheDirectory)
                        End If

                        Dim stagingPath As String = cachePath & ".download"

                        Try
                            If String.Equals(extension, ".txt", StringComparison.OrdinalIgnoreCase) OrElse
                               String.Equals(extension, ".html", StringComparison.OrdinalIgnoreCase) OrElse
                               String.Equals(extension, ".htm", StringComparison.OrdinalIgnoreCase) Then

                                If cachedText Is Nothing Then
                                    cachedText = DecodeRemoteManualText(data, response.CharSet)
                                End If

                                File.WriteAllText(stagingPath, cachedText, New System.Text.UTF8Encoding(True))
                            Else
                                File.WriteAllBytes(stagingPath, data)
                            End If

                            File.Copy(stagingPath, cachePath, True)
                            DeleteRemoteManualCacheVariants(source, cachePath)
                            Debug.WriteLine($"[HelpMeInky {DateTime.Now:HH:mm:ss.fff}] Refreshed local manual cache: {cachePath}")
                            Return cachePath
                        Finally
                            Try
                                If File.Exists(stagingPath) Then
                                    File.Delete(stagingPath)
                                End If
                            Catch
                            End Try
                        End Try
                    Catch ex As Exception
                        lastFailure = GetExceptionSummary(ex)
                    End Try
                Next

                Dim staleCachePath As String = GetAnyRemoteManualCachePath(source)
                If Not String.IsNullOrWhiteSpace(staleCachePath) Then
                    Debug.WriteLine($"[HelpMeInky {DateTime.Now:HH:mm:ss.fff}] Remote manual cache refresh failed; using stale local cache. {lastFailure}")
                    Return staleCachePath
                End If

                If Not String.IsNullOrWhiteSpace(lastFailure) Then
                    Debug.WriteLine($"[HelpMeInky {DateTime.Now:HH:mm:ss.fff}] Remote manual cache refresh failed: {lastFailure}")
                End If

                Return ""
            Finally
                _remoteManualCacheSemaphore.Release()
            End Try
        End Function

        Private Shared Function DecodeRemoteManualText(data As Byte(), charSet As String) As String
            If data Is Nothing OrElse data.Length = 0 Then
                Return ""
            End If

            Dim enc As Encoding = Encoding.UTF8
            If Not String.IsNullOrEmpty(charSet) Then
                Try
                    enc = Encoding.GetEncoding(charSet)
                Catch
                    enc = Encoding.UTF8
                End Try
            End If

            Return enc.GetString(data)
        End Function

        Private Shared Function GetFreshRemoteManualCachePath(pathOrUrl As String) As String
            Dim cachePath As String = GetAnyRemoteManualCachePath(pathOrUrl)
            If String.IsNullOrWhiteSpace(cachePath) Then
                Return ""
            End If

            If IsFreshRemoteManualCacheFile(cachePath) Then
                Return cachePath
            End If

            Return ""
        End Function

        Private Shared Function GetAnyRemoteManualCachePath(pathOrUrl As String) As String
            Try
                Dim cachePrefix As String = GetRemoteManualCacheFilePathPrefix(pathOrUrl)
                Dim cacheDirectory As String = Path.GetDirectoryName(cachePrefix)
                If String.IsNullOrWhiteSpace(cacheDirectory) OrElse Not Directory.Exists(cacheDirectory) Then
                    Return ""
                End If

                Dim cacheBaseName As String = Path.GetFileName(cachePrefix)
                Dim latestPath As String = ""
                Dim latestWriteTimeUtc As DateTime = DateTime.MinValue

                For Each candidatePath As String In Directory.GetFiles(cacheDirectory, cacheBaseName & ".*")
                    If candidatePath.EndsWith(".download", StringComparison.OrdinalIgnoreCase) Then
                        Continue For
                    End If

                    Dim writeTimeUtc As DateTime = File.GetLastWriteTimeUtc(candidatePath)
                    If writeTimeUtc > latestWriteTimeUtc Then
                        latestWriteTimeUtc = writeTimeUtc
                        latestPath = candidatePath
                    End If
                Next

                Return latestPath
            Catch
                Return ""
            End Try
        End Function

        Private Shared Function IsFreshRemoteManualCacheFile(cachePath As String) As Boolean
            If String.IsNullOrWhiteSpace(cachePath) OrElse Not File.Exists(cachePath) Then
                Return False
            End If

            Try
                Dim cacheAge As TimeSpan = DateTime.UtcNow - File.GetLastWriteTimeUtc(cachePath)
                Return cacheAge < TimeSpan.FromHours(RemoteManualCacheRefreshHours)
            Catch
                Return False
            End Try
        End Function

        Private Shared Function GetRemoteManualCacheFilePath(pathOrUrl As String, extension As String) As String
            Dim cachePrefix As String = GetRemoteManualCacheFilePathPrefix(pathOrUrl)
            Dim normalizedExtension As String = If(extension, "").Trim()

            If normalizedExtension.Length = 0 Then
                normalizedExtension = ".txt"
            ElseIf Not normalizedExtension.StartsWith(".", StringComparison.Ordinal) Then
                normalizedExtension = "." & normalizedExtension
            End If

            Return cachePrefix & normalizedExtension.ToLowerInvariant()
        End Function

        Private Shared Function GetRemoteManualCacheFilePathPrefix(pathOrUrl As String) As String
            Dim normalizedPathOrUrl As String = If(pathOrUrl, "").Trim()

            Dim hashBytes As Byte()
            Using sha256 As System.Security.Cryptography.SHA256 = System.Security.Cryptography.SHA256.Create()
                hashBytes = sha256.ComputeHash(Encoding.UTF8.GetBytes(normalizedPathOrUrl))
            End Using

            Dim keyBuilder As New StringBuilder(hashBytes.Length * 2)
            For Each value As Byte In hashBytes
                keyBuilder.Append(value.ToString("x2", System.Globalization.CultureInfo.InvariantCulture))
            Next

            Dim cacheDirectory As String = Path.Combine(Path.GetTempPath(), "RedInk", "HelpMeInkyRemoteManualCache")
            Return Path.Combine(cacheDirectory, "manual-" & keyBuilder.ToString())
        End Function

        Private Shared Sub DeleteRemoteManualCacheVariants(pathOrUrl As String, keepPath As String)
            Try
                Dim cachePrefix As String = GetRemoteManualCacheFilePathPrefix(pathOrUrl)
                Dim cacheDirectory As String = Path.GetDirectoryName(cachePrefix)
                If String.IsNullOrWhiteSpace(cacheDirectory) OrElse Not Directory.Exists(cacheDirectory) Then
                    Return
                End If

                Dim cacheBaseName As String = Path.GetFileName(cachePrefix)

                For Each candidatePath As String In Directory.GetFiles(cacheDirectory, cacheBaseName & ".*")
                    If String.Equals(candidatePath, keepPath, StringComparison.OrdinalIgnoreCase) Then
                        Continue For
                    End If

                    Try
                        File.Delete(candidatePath)
                    Catch
                    End Try
                Next
            Catch
            End Try
        End Sub

        ''' <summary>
        ''' Returns manual text from cache when possible; otherwise loads it from the configured path/URL.
        ''' </summary>
        Private Async Function GetManualOnceAsync() As Task(Of String)

            Dim path = If(_context IsNot Nothing, ExpandEnvironmentVariables(_context.INI_HelpMeInkyPath), "")
            If String.IsNullOrWhiteSpace(path) Then Return ""
            If _manualCache IsNot Nothing AndAlso String.Equals(_manualCachePath, path, StringComparison.OrdinalIgnoreCase) Then
                Return _manualCache
            End If

            Dbg("Loading manual fresh: " & path)
            Dim loaded = Await GetManualTextFreshAsync(path, _context).ConfigureAwait(False)
            If loaded IsNot Nothing Then
                _manualCache = loaded
                _manualCachePath = path
            End If

            Return If(loaded, "")
        End Function

        Private Shared Function IsManualLoadError(text As String) As Boolean
            Return Not String.IsNullOrWhiteSpace(text) AndAlso
                   text.StartsWith("Error loading HelpMeInky manual", StringComparison.OrdinalIgnoreCase)
        End Function

        Private Shared Function CreateManualLoadError(pathOrUrl As String, detail As String) As String
            Dim source As String = If(String.IsNullOrWhiteSpace(pathOrUrl), "the configured source", pathOrUrl.Trim())
            Dim message As String = If(String.IsNullOrWhiteSpace(detail), "Unknown error.", detail.Trim())

            Return $"Error loading HelpMeInky manual from '{source}': {message}"
        End Function

        Private Shared Function GetExceptionSummary(ex As Exception) As String
            If ex Is Nothing Then Return "Unknown error."

            Dim parts As New List(Of String)()
            Dim current As Exception = ex
            Dim depth As Integer = 0

            While current IsNot Nothing AndAlso depth < 5
                Dim part As String = current.Message
                If String.IsNullOrWhiteSpace(part) Then
                    part = current.GetType().Name
                End If

                If parts.Count = 0 OrElse Not String.Equals(parts(parts.Count - 1), part, StringComparison.Ordinal) Then
                    parts.Add(part)
                End If

                current = current.InnerException
                depth += 1
            End While

            Return String.Join(" --> ", parts)
        End Function

        Private Shared Function EnsureManualAccessErrorPrefix(answer As String, detail As String) As String
            Dim prefix As String = "Manual access error:"
            Dim normalizedAnswer As String = If(answer, "").Trim()
            Dim normalizedDetail As String = If(detail, "").Trim()

            If String.IsNullOrWhiteSpace(normalizedAnswer) Then
                If normalizedDetail.Length > 0 Then
                    Return $"{prefix} {normalizedDetail}"
                End If

                Return prefix
            End If

            If normalizedAnswer.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) Then
                If normalizedDetail.Length > 0 AndAlso
                   normalizedAnswer.IndexOf(normalizedDetail, StringComparison.OrdinalIgnoreCase) < 0 Then
                    Return normalizedAnswer & " Details: " & normalizedDetail
                End If

                Return normalizedAnswer
            End If

            If normalizedDetail.Length > 0 AndAlso
               normalizedAnswer.IndexOf(normalizedDetail, StringComparison.OrdinalIgnoreCase) < 0 Then
                Return $"{prefix} {normalizedAnswer} Details: {normalizedDetail}"
            End If

            Return $"{prefix} {normalizedAnswer}"
        End Function

        ''' <summary>
        ''' Loads manual text from an HTTP(S) URL or a local file path.
        ''' Supports remote PDF/DOCX/RTF downloads and a conservative SharePoint download fallback.
        ''' </summary>
        Private Shared Async Function GetManualTextFreshAsync(pathOrUrl As String, Optional context As ISharedContext = Nothing) As Task(Of String)
            If String.IsNullOrWhiteSpace(pathOrUrl) Then Return ""
            Dim s As String = pathOrUrl.Trim()

            ' Ensure modern TLS (harmless if already enabled)
            Try
                '#If NETFRAMEWORK Then
                ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12 Or CType(&HC00, SecurityProtocolType) ' include TLS 1.3 if supported
                '#End If
            Catch
            End Try

            ' Remote URL
            If s.StartsWith("http://", StringComparison.OrdinalIgnoreCase) OrElse s.StartsWith("https://", StringComparison.OrdinalIgnoreCase) Then
                Try
                    Dim localCopyPath As String = Await EnsureLocalManualFileCopyAsync(s).ConfigureAwait(False)
                    If Not String.IsNullOrWhiteSpace(localCopyPath) AndAlso
                       Not String.Equals(localCopyPath, s, StringComparison.OrdinalIgnoreCase) Then
                        Return Await GetManualTextFreshAsync(localCopyPath, context).ConfigureAwait(False)
                    End If

                    Dim candidateUrls As List(Of String) = BuildRemoteManualCandidateUrls(s)
                    Dim firstError As String = ""

                    For Each candidateUrl As String In candidateUrls
                        Dim remoteText As String = Await TryGetRemoteManualTextAsync(candidateUrl, context).ConfigureAwait(False)

                        If IsManualLoadError(remoteText) Then
                            If String.IsNullOrWhiteSpace(firstError) Then
                                firstError = remoteText
                            End If

                            Continue For
                        End If

                        If Not String.IsNullOrWhiteSpace(remoteText) Then
                            Return remoteText
                        End If
                    Next

                    If Not String.IsNullOrWhiteSpace(firstError) Then
                        Return firstError
                    End If

                    Return CreateManualLoadError(s, "The URL was reached, but no readable manual text could be extracted.")
                Catch ex As Exception
                    Return CreateManualLoadError(s, GetExceptionSummary(ex))
                End Try
            End If

            ' Local file path (includes UNC paths)
            Try
                If Not File.Exists(s) Then
                    Return CreateManualLoadError(s, "The file does not exist or is not reachable.")
                End If

                Select Case Path.GetExtension(s).ToLowerInvariant()
                    Case ".txt", ".md", ".log"
                        Return File.ReadAllText(s, Encoding.UTF8)

                    Case ".htm", ".html"
                        Dim htmlText As String = File.ReadAllText(s, Encoding.UTF8)
                        If String.IsNullOrWhiteSpace(htmlText) Then
                            Return CreateManualLoadError(s, "The HTML file was opened, but no readable text was extracted.")
                        End If

                        Return HtmlToPlain(htmlText)

                    Case ".docx"
                        Dim docxText As String = SharedMethods.ReadDocxSandboxed(s)
                        If String.IsNullOrWhiteSpace(docxText) Then
                            Return CreateManualLoadError(s, "The DOCX file was opened, but no readable text was extracted.")
                        End If

                        Return docxText

                    Case ".rtf"
                        Dim rtfText As String = SharedMethods.ReadRtfAsText(s)
                        If String.IsNullOrWhiteSpace(rtfText) Then
                            Return CreateManualLoadError(s, "The RTF file was opened, but no readable text was extracted.")
                        End If

                        Return rtfText

                    Case ".pdf"
                        Dim pdfText As String = Await SharedMethods.ReadPdfAsText(s, True, False, False, context).ConfigureAwait(False)
                        If String.IsNullOrWhiteSpace(pdfText) Then
                            Return CreateManualLoadError(s, "The PDF file was opened, but no readable text was extracted.")
                        End If

                        Return pdfText

                    Case Else
                        Return File.ReadAllText(s, Encoding.UTF8)
                End Select
            Catch ex As Exception
                Return CreateManualLoadError(s, GetExceptionSummary(ex))
            End Try
        End Function

        Private Shared Async Function TryGetRemoteManualTextAsync(requestUrl As String, Optional context As ISharedContext = Nothing) As Task(Of String)
            Try
                Dim response = Await SharedMethods.SendHttpRequestAsync(
                    New SharedMethods.SharedHttpRequest() With {
                        .Url = requestUrl,
                        .Method = "GET",
                        .TimeoutMs = 30000,
                        .UserAgent = "RedInk/1.0 (+https://redink.ai)",
                        .Accept = "application/pdf, application/vnd.openxmlformats-officedocument.wordprocessingml.document, application/rtf, text/*, */*",
                        .StackPreference = SharedMethods.HttpStackPreference.PreferConfiguredDefault
                    }).ConfigureAwait(False)

                If response Is Nothing Then
                    Return CreateManualLoadError(requestUrl, "The HTTP request returned no response.")
                End If

                If response.StatusCode < 200 OrElse response.StatusCode >= 300 Then
                    Return CreateManualLoadError(requestUrl, $"The server returned HTTP status {response.StatusCode}.")
                End If

                Debug.WriteLine("Manual HTTP stack: " & response.UsedStack)

                Dim data As Byte() = If(response.BodyBytes, New Byte() {})
                Dim mediaType As String = ""

                If Not String.IsNullOrEmpty(response.ContentType) Then
                    mediaType = response.ContentType.ToLowerInvariant()
                End If

                Dim detectedExtension As String = DetectRemoteManualExtension(requestUrl, mediaType, data)
                Select Case detectedExtension
                    Case ".pdf", ".docx", ".rtf"
                        Return Await TryReadRemoteBinaryDocumentAsync(data, detectedExtension, requestUrl, context).ConfigureAwait(False)
                End Select

                Dim enc As Encoding = Encoding.UTF8
                If Not String.IsNullOrEmpty(response.CharSet) Then
                    Try
                        enc = Encoding.GetEncoding(response.CharSet)
                    Catch
                        enc = Encoding.UTF8
                    End Try
                End If

                Dim text As String = enc.GetString(data)

                If String.IsNullOrWhiteSpace(text) Then
                    Return CreateManualLoadError(requestUrl, "The request succeeded, but the response body was empty.")
                End If

                If LooksLikeHtml(text) Then
                    If IsSharePointLikeUrl(requestUrl) AndAlso LooksLikeSharePointSignInOrViewerPage(text) Then
                        Return CreateManualLoadError(requestUrl, "The URL returned a SharePoint sign-in or viewer page instead of the document content.")
                    End If

                    Return HtmlToPlain(text)
                End If

                Return text
            Catch ex As Exception
                Return CreateManualLoadError(requestUrl, GetExceptionSummary(ex))
            End Try
        End Function

        Private Shared Async Function TryReadRemoteBinaryDocumentAsync(data As Byte(), extension As String, sourceDescription As String, Optional context As ISharedContext = Nothing) As Task(Of String)
            If data Is Nothing OrElse data.Length = 0 Then
                Return CreateManualLoadError(sourceDescription, "The download succeeded, but the document content was empty.")
            End If

            Dim tempPath As String = Path.Combine(Path.GetTempPath(), "manual_" & Guid.NewGuid().ToString("N") & extension)

            Try
                File.WriteAllBytes(tempPath, data)

                Select Case extension
                    Case ".pdf"
                        Dim pdfText As String = Await SharedMethods.ReadPdfAsText(tempPath, True, False, False, context).ConfigureAwait(False)
                        If String.IsNullOrWhiteSpace(pdfText) Then
                            Return CreateManualLoadError(sourceDescription, "The PDF download succeeded, but no readable text was extracted.")
                        End If

                        Return pdfText

                    Case ".docx"
                        Dim docxText As String = SharedMethods.ReadDocxSandboxed(tempPath)
                        If String.IsNullOrWhiteSpace(docxText) Then
                            Return CreateManualLoadError(sourceDescription, "The DOCX download succeeded, but no readable text was extracted.")
                        End If

                        Return docxText

                    Case ".rtf"
                        Dim rtfText As String = SharedMethods.ReadRtfAsText(tempPath)
                        If String.IsNullOrWhiteSpace(rtfText) Then
                            Return CreateManualLoadError(sourceDescription, "The RTF download succeeded, but no readable text was extracted.")
                        End If

                        Return rtfText

                    Case Else
                        Return CreateManualLoadError(sourceDescription, $"Unsupported manual document type '{extension}'.")
                End Select
            Catch ex As Exception
                Return CreateManualLoadError(sourceDescription, GetExceptionSummary(ex))
            Finally
                Try
                    If File.Exists(tempPath) Then
                        File.Delete(tempPath)
                    End If
                Catch
                End Try
            End Try
        End Function

        Private Shared Function BuildRemoteManualCandidateUrls(url As String) As List(Of String)
            Dim result As New List(Of String)()

            AddRemoteManualCandidateUrl(result, url)

            If IsSharePointLikeUrl(url) Then
                AddRemoteManualCandidateUrl(result, TryBuildSharePointDownloadUrl(url))
            End If

            Return result
        End Function

        Private Shared Sub AddRemoteManualCandidateUrl(urls As List(Of String), candidateUrl As String)
            If urls Is Nothing OrElse String.IsNullOrWhiteSpace(candidateUrl) Then Return

            For Each existingUrl As String In urls
                If String.Equals(existingUrl, candidateUrl, StringComparison.OrdinalIgnoreCase) Then
                    Return
                End If
            Next

            urls.Add(candidateUrl)
        End Sub

        Private Shared Function TryBuildSharePointDownloadUrl(url As String) As String
            If String.IsNullOrWhiteSpace(url) Then Return ""

            Try
                Dim builder As New UriBuilder(url)
                Dim query As String = builder.Query

                If query.StartsWith("?", StringComparison.Ordinal) Then
                    query = query.Substring(1)
                End If

                If Regex.IsMatch(query, "(^|&)web=1($|&)", RegexOptions.IgnoreCase) Then
                    query = Regex.Replace(query, "(^|&)web=1($|&)", "$1web=0$2", RegexOptions.IgnoreCase)
                End If

                If Not Regex.IsMatch(query, "(^|&)download=1($|&)", RegexOptions.IgnoreCase) Then
                    If query.Length > 0 Then
                        query &= "&download=1"
                    Else
                        query = "download=1"
                    End If
                End If

                builder.Query = query

                Dim candidateUrl As String = builder.Uri.AbsoluteUri
                If String.Equals(candidateUrl, url, StringComparison.OrdinalIgnoreCase) Then
                    Return ""
                End If

                Return candidateUrl
            Catch
                Return ""
            End Try
        End Function

        Private Shared Function IsSharePointLikeUrl(url As String) As Boolean
            If String.IsNullOrWhiteSpace(url) Then Return False

            Dim uri As Uri = Nothing
            If Not Uri.TryCreate(url, UriKind.Absolute, uri) OrElse uri Is Nothing Then
                Return False
            End If

            If Not String.Equals(uri.Scheme, "http", StringComparison.OrdinalIgnoreCase) AndAlso
               Not String.Equals(uri.Scheme, "https", StringComparison.OrdinalIgnoreCase) Then
                Return False
            End If

            Dim host As String = uri.Host

            Return host.EndsWith(".sharepoint.com", StringComparison.OrdinalIgnoreCase) OrElse
                   host.EndsWith(".sharepoint-df.com", StringComparison.OrdinalIgnoreCase) OrElse
                   host.Equals("sharepoint.com", StringComparison.OrdinalIgnoreCase) OrElse
                   host.Equals("onedrive.live.com", StringComparison.OrdinalIgnoreCase) OrElse
                   host.Equals("1drv.ms", StringComparison.OrdinalIgnoreCase)
        End Function

        Private Shared Function DetectRemoteManualExtension(requestUrl As String, mediaType As String, data As Byte()) As String
            If Not String.IsNullOrEmpty(mediaType) Then
                If mediaType.IndexOf("pdf", StringComparison.OrdinalIgnoreCase) >= 0 Then
                    Return ".pdf"
                End If

                If mediaType.IndexOf("wordprocessingml.document", StringComparison.OrdinalIgnoreCase) >= 0 Then
                    Return ".docx"
                End If

                If mediaType.IndexOf("rtf", StringComparison.OrdinalIgnoreCase) >= 0 Then
                    Return ".rtf"
                End If
            End If

            Dim urlExtension As String = GetUrlPathExtension(requestUrl)
            Select Case urlExtension
                Case ".pdf", ".docx", ".rtf"
                    Return urlExtension
            End Select

            If LooksLikePdfBytes(data) Then
                Return ".pdf"
            End If

            If LooksLikeRtfBytes(data) Then
                Return ".rtf"
            End If

            Return ""
        End Function

        Private Shared Function GetUrlPathExtension(url As String) As String
            If String.IsNullOrWhiteSpace(url) Then Return ""

            Try
                Dim uri As Uri = Nothing
                If Uri.TryCreate(url, UriKind.Absolute, uri) AndAlso uri IsNot Nothing Then
                    Return Path.GetExtension(uri.AbsolutePath).ToLowerInvariant()
                End If
            Catch
            End Try

            Try
                Dim normalized As String = url
                Dim q As Integer = normalized.IndexOf("?"c)
                If q >= 0 Then
                    normalized = normalized.Substring(0, q)
                End If

                Dim h As Integer = normalized.IndexOf("#"c)
                If h >= 0 Then
                    normalized = normalized.Substring(0, h)
                End If

                Return Path.GetExtension(normalized).ToLowerInvariant()
            Catch
                Return ""
            End Try
        End Function

        Private Shared Function LooksLikePdfBytes(data As Byte()) As Boolean
            If data Is Nothing OrElse data.Length < 4 Then Return False

            Dim scanMax As Integer = Math.Min(data.Length - 4, 1024)
            Dim i As Integer = 0

            While i <= scanMax
                If data(i) = AscW("%"c) AndAlso
                   data(i + 1) = AscW("P"c) AndAlso
                   data(i + 2) = AscW("D"c) AndAlso
                   data(i + 3) = AscW("F"c) Then
                    Return True
                End If

                i += 1
            End While

            Return False
        End Function

        Private Shared Function LooksLikeRtfBytes(data As Byte()) As Boolean
            If data Is Nothing OrElse data.Length = 0 Then Return False

            Try
                Dim probeLength As Integer = Math.Min(data.Length, 32)
                Dim probe As String = Encoding.ASCII.GetString(data, 0, probeLength).TrimStart(ChrW(&HFEFF), ChrW(&HFFFE), ControlChars.NullChar)
                Return probe.StartsWith("{\rtf", StringComparison.OrdinalIgnoreCase)
            Catch
                Return False
            End Try
        End Function

        Private Shared Function LooksLikeSharePointSignInOrViewerPage(html As String) As Boolean
            If String.IsNullOrWhiteSpace(html) OrElse Not LooksLikeHtml(html) Then Return False

            Return html.IndexOf("login.microsoftonline.com", StringComparison.OrdinalIgnoreCase) >= 0 OrElse
                   html.IndexOf("Sign in to your account", StringComparison.OrdinalIgnoreCase) >= 0 OrElse
                   html.IndexOf("WopiFrame.aspx", StringComparison.OrdinalIgnoreCase) >= 0 OrElse
                   html.IndexOf("_layouts/15/", StringComparison.OrdinalIgnoreCase) >= 0 OrElse
                   html.IndexOf("Office Online", StringComparison.OrdinalIgnoreCase) >= 0 OrElse
                   (html.IndexOf("OneDrive", StringComparison.OrdinalIgnoreCase) >= 0 AndAlso
                    html.IndexOf("<script", StringComparison.OrdinalIgnoreCase) >= 0)
        End Function

        ''' <summary>
        ''' Reads DOCX text using Microsoft Word interop (opens the document read-only and returns its text).
        ''' </summary>
        Private Shared Function ReadDocxWithWordInterop(path As String) As String
            Dim app As Microsoft.Office.Interop.Word.Application = Nothing
            Dim doc As Microsoft.Office.Interop.Word.Document = Nothing
            Try
                app = New Microsoft.Office.Interop.Word.Application()
                SharedMethods.PreparePrivateWordInput(app, path, False, ".docx")
                doc = app.Documents.Open(CObj(path), [ReadOnly]:=True, Visible:=False, AddToRecentFiles:=False)
                Dim txt = doc.Content.Text
                doc.Close(SaveChanges:=False)
                Return If(txt, "")
            Catch
                Try
                    If doc IsNot Nothing Then doc.Close(SaveChanges:=False)
                Catch
                End Try
                Return ""
            Finally
                SharedMethods.ClosePrivateWord(app)
            End Try
        End Function

        ''' <summary>
        ''' Heuristic to determine whether text looks like HTML.
        ''' </summary>
        Private Shared Function LooksLikeHtml(s As String) As Boolean
            If String.IsNullOrEmpty(s) Then Return False
            Dim t = s.TrimStart()
            Return t.StartsWith("<!DOCTYPE", StringComparison.OrdinalIgnoreCase) _
            OrElse t.StartsWith("<html", StringComparison.OrdinalIgnoreCase) _
            OrElse t.IndexOf("<body", StringComparison.OrdinalIgnoreCase) >= 0
        End Function

        ''' <summary>
        ''' Converts HTML to plain text by extracting the document's inner text.
        ''' </summary>
        Private Shared Function HtmlToPlain(html As String) As String
            Try
                Dim doc As New HtmlAgilityPack.HtmlDocument()
                doc.LoadHtml(html)
                Return doc.DocumentNode.InnerText
            Catch
                Return html
            End Try
        End Function

        ''' <summary>
        ''' Initializes the HTML document used by the chat browser and resets the append queue.
        ''' </summary>
        Private Sub InitializeChatHtml()
            Ui(Sub()
                   _conversation?.Mirror(New With {.clear = True}, reset:=True)
                   _htmlQueue.Clear()
                   _htmlReady = False
                   Dbg("InitializeChatHtml")
                   Dim baseSize = If(Me.Font IsNot Nothing, Me.Font.SizeInPoints, 9.0F)
                   Dim fontPt = Math.Max(CSng(baseSize + 1.0F), 10.0F)
                   Dim css =
                    $"html,body{{height:100%;margin:0;padding:0;background:#fff;color:#000;}}
                        body{{font-family:'Segoe UI',Tahoma,Arial,sans-serif;font-size:{fontPt}pt;line-height:1.45;}}
                        #chat{{padding:8px;}}
                        .msg{{margin:6px 0;word-wrap:break-word;}}
                        .msg .who{{font-weight:600;margin-right:4px;}}
                        .msg.user .who{{color:#333;}}
                        .msg.assistant .who{{color:#003366;}}
                        .msg.thinking .content{{opacity:.75;font-style:italic;}}
                        a{{color:#0068c9;text-decoration:underline;cursor:pointer;}}
                        pre{{white-space:pre-wrap;background:#f6f8fa;border:1px solid #e1e4e8;border-radius:4px;padding:6px;}}"
                   Dim html =
                    $"<!DOCTYPE html>
                        <html>
                        <head>
                        <meta http-equiv=""X-UA-Compatible"" content=""IE=edge"" />
                        <meta charset=""utf-8"">
                        <style>{css}</style>
                        <script>
                        function appendMessage(html) {{
                          var c=document.getElementById('chat'); if(!c) return;
                          var temp=document.createElement('div'); temp.innerHTML=html;
                          while(temp.firstChild){{c.appendChild(temp.firstChild);}}
                          window.scrollTo(0, document.body.scrollHeight);
                        }}
                        function removeById(id) {{
                          var el=document.getElementById(id); if(!el||!el.parentNode) return;
                          el.parentNode.removeChild(el);
                        }}
                        function setThinking(id, html) {{
                          var el=document.getElementById(id); if(!el) return;
                          var content=el.querySelector('.content'); if(!content) return;
                          content.innerHTML=html;
                          window.scrollTo(0, document.body.scrollHeight);
                        }}
                        </script>
                        </head>
                        <body><div id=""chat""></div></body>
                        </html>"
                   _chat.DocumentText = html
               End Sub)
        End Sub

        ''' <summary>
        ''' Marks the chat HTML document as ready and flushes any queued HTML fragments.
        ''' </summary>
        Private Sub Chat_DocumentCompleted(sender As Object, e As WebBrowserDocumentCompletedEventArgs)
            _htmlReady = True
            Dbg("DocumentCompleted flushQueue=" & _htmlQueue.Count)
            If _htmlQueue.Count > 0 Then
                Try
                    For Each frag As String In _htmlQueue
                        _chat.Document.InvokeScript("appendMessage", New Object() {frag})
                    Next
                Catch ex As Exception
                    Dbg("Flush error: " & ex.Message)
                Finally
                    _htmlQueue.Clear()
                End Try
            End If
        End Sub

        ''' <summary>
        ''' Removes the last "Thinking..." placeholder from the chat DOM (if present).
        ''' </summary>
        Private Sub RemoveAssistantThinking()
            If String.IsNullOrEmpty(_lastThinkingId) Then Return
            Ui(Sub()
                   _conversation?.Mirror(New With {.indicator = _lastThinkingId, .remove = True})
                   Try
                       If _chat.Document IsNot Nothing Then
                           _chat.Document.InvokeScript("removeById", New Object() {_lastThinkingId})
                       End If
                   Catch
                   Finally
                       _lastThinkingId = Nothing
                   End Try
               End Sub)
        End Sub

        ''' <summary>
        ''' Updates the text of the current "Thinking..." placeholder to show semantic-search progress.
        ''' </summary>
        Private Sub UpdateAssistantThinking(statusText As String)
            If String.IsNullOrEmpty(_lastThinkingId) Then Return

            Ui(Sub()
                   _conversation?.Mirror(New With {.indicator = _lastThinkingId, .caption = If(statusText, "")})
                   Try
                       If _chat.Document IsNot Nothing Then
                           _chat.Document.InvokeScript(
                               "setThinking",
                               New Object() {_lastThinkingId, WebUtility.HtmlEncode(If(statusText, ""))})
                       End If
                   Catch
                   End Try
               End Sub)
        End Sub

        ''' <summary>
        ''' Intercepts navigation to external links and opens them via the OS shell.
        ''' </summary>
        Private Sub Chat_Navigating(sender As Object, e As WebBrowserNavigatingEventArgs)
            Try
                Dim scheme = e.Url?.Scheme?.ToLowerInvariant()
                If scheme = "http" OrElse scheme = "https" OrElse scheme = "mailto" Then
                    e.Cancel = True
                    Global.SharedLibrary.SharedLibrary.SharedMethods.SafeOpenExternalLink(e.Url.ToString())
                End If
            Catch ex As Exception
                Dbg("Navigating error: " & ex.Message)
            End Try
        End Sub

        ''' <summary>Prevents the WebBrowser control from opening new windows.</summary>
        Private Sub Chat_NewWindow(sender As Object, e As CancelEventArgs)
            e.Cancel = True
        End Sub

        ''' <summary>
        ''' Appends an HTML fragment to the chat document or queues it if the document is not ready.
        ''' </summary>
        Private Sub AppendHtml(fragment As String)
            If String.IsNullOrEmpty(fragment) Then Return
            Ui(Sub()
                   _conversation?.Mirror(New With {.fragment = fragment})
                   If Not _htmlReady OrElse _chat.Document Is Nothing Then
                       _htmlQueue.Add(fragment)
                       Return
                   End If
                   Try
                       _chat.Document.InvokeScript("appendMessage", New Object() {fragment})
                   Catch
                       _htmlQueue.Add(fragment)
                   End Try
               End Sub)
        End Sub

        ''' <summary>
        ''' HTML-encodes and appends a user message to the chat view, then persists chat HTML.
        ''' </summary>
        Private Sub AppendUserHtml(text As String)
            Dim encoded = WebUtility.HtmlEncode(text).Replace(vbCrLf, "<br>").Replace(vbLf, "<br>").Replace(vbCr, "<br>")
            AppendHtml($"<div class='msg user'><span class='who'>You:</span><span class='content'>{encoded}</span></div>")
            PersistChatHtml()
        End Sub

        ''' <summary>
        ''' Appends a "Thinking..." placeholder for the assistant and stores its DOM id for later removal.
        ''' </summary>
        Private Sub ShowAssistantThinking()
            _lastThinkingId = "thinking-" & Guid.NewGuid().ToString("N")
            AppendHtml($"<div id=""{_lastThinkingId}"" class='msg assistant thinking'><span class='who'>{WebUtility.HtmlEncode(AssistantName)}:</span><span class='content'>Thinking...</span></div>")
        End Sub

        ''' <summary>
        ''' Converts Markdown to HTML and appends an assistant message.
        ''' Single-paragraph replies are rendered inline; multi-block replies are split into inline first paragraph + block content.
        ''' </summary>
        Private Sub AppendAssistantMarkdown(md As String)
            md = If(md, "")
            Dim body = Markdig.Markdown.ToHtml(Global.SharedLibrary.SharedLibrary.SharedMethods.NormalizeMarkdownForHtmlDisplay(md), _mdPipeline)
            Dim t = body.Trim()
            Dim isSingle = Regex.IsMatch(t, "^\s*<p>[\s\S]*?</p>\s*$", RegexOptions.IgnoreCase) AndAlso
                       Not Regex.IsMatch(t, "<(ul|ol|pre|table|h[1-6]|blockquote|hr|div)\b", RegexOptions.IgnoreCase)

            If isSingle Then
                ' Single paragraph: keep fully inline
                Dim inlineHtml = Regex.Replace(t, "^\s*<p>|</p>\s*$", "", RegexOptions.IgnoreCase)
                AppendHtml($"<div class='msg assistant'><span class='who'>{WebUtility.HtmlEncode(AssistantName)}:</span><span class='content'>{inlineHtml}</span></div>")
            Else
                ' Multi-block: inline only the first paragraph; render the rest below
                Dim m = Regex.Match(t, "^\s*<p>([\s\S]*?)</p>\s*", RegexOptions.IgnoreCase)
                If m.Success Then
                    Dim firstInline = m.Groups(1).Value
                    Dim rest = t.Substring(m.Index + m.Length).Trim()
                    Dim sb As New StringBuilder()
                    sb.Append("<div class='msg assistant'>")
                    sb.Append("<span class='who'>").Append(WebUtility.HtmlEncode(AssistantName)).Append(":</span>")
                    sb.Append("<span class='content'>").Append(firstInline).Append("</span>")
                    If rest.Length > 0 Then
                        sb.Append("<div class='content'>").Append(rest).Append("</div>")
                    End If
                    sb.Append("</div>")
                    AppendHtml(sb.ToString())
                Else
                    ' Fallback: previous behavior
                    AppendHtml($"<div class='msg assistant'><span class='who'>{WebUtility.HtmlEncode(AssistantName)}:</span><div class='content'>{t}</div></div>")
                End If
            End If
        End Sub

        ''' <summary>
        ''' Persists the current chat DOM (`#chat` inner HTML) into `My.Settings.LastHelpMeChatHtml`.
        ''' </summary>
        Private Sub PersistChatHtml()
            Ui(Sub()
                   Try
                       If _chat.Document Is Nothing Then Return
                       Dim root = _chat.Document.GetElementById("chat")
                       If root Is Nothing Then Return
                       My.Settings.LastHelpMeChatHtml = root.InnerHtml
                       My.Settings.Save()
                   Catch ex As Exception
                       Dbg("PersistChatHtml error: " & ex.Message)
                   End Try
               End Sub)
        End Sub

        ''' <summary>
        ''' Restores a plain text transcript into the current chat HTML by parsing "You:" and "{AssistantName}:" prefixes.
        ''' </summary>
        Private Sub AppendTranscriptToHtml(transcript As String)
            If String.IsNullOrEmpty(transcript) Then Return
            Dim lines = transcript.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf).Split({vbLf}, StringSplitOptions.None)
            Dim currentRole As String = Nothing
            Dim content As New StringBuilder()

            Dim flush =
            Sub()
                If content.Length = 0 OrElse String.IsNullOrEmpty(currentRole) Then
                    content.Clear() : currentRole = Nothing : Return
                End If
                If currentRole = "user" Then
                    Dim enc = WebUtility.HtmlEncode(content.ToString()).Replace(vbLf, "<br>")
                    AppendHtml($"<div class='msg user'><span class='who'>You:</span><span class='content'>{enc}</span></div>")
                Else
                    AppendAssistantMarkdown(content.ToString())
                End If
                content.Clear()
                currentRole = Nothing
            End Sub

            For Each ln In lines
                If ln.StartsWith("You:", StringComparison.OrdinalIgnoreCase) Then
                    flush() : currentRole = "user" : content.Append(ln.Substring(4).TrimStart())
                ElseIf ln.StartsWith(AssistantName & ":", StringComparison.OrdinalIgnoreCase) Then
                    flush() : currentRole = "assistant" : content.Append(ln.Substring((AssistantName & ":").Length).TrimStart())
                Else
                    If content.Length > 0 Then content.AppendLine()
                    content.Append(ln)
                End If
            Next
            flush()
            PersistChatHtml()
        End Sub

        ''' <summary>
        ''' Persists a bounded plain transcript into `My.Settings.LastHelpMeChat` using `INI_ChatCap` (minimum 5000).
        ''' </summary>
        Private Sub PersistTranscriptLimited()
            Dim transcript = BuildTranscriptPlain()
            Dim cap As Integer = Math.Max(5000, If(_context IsNot Nothing, _context.INI_ChatCap, 0))
            If transcript.Length > cap Then
                transcript = transcript.Substring(transcript.Length - cap)
            End If
            My.Settings.LastHelpMeChat = transcript
        End Sub

        ''' <summary>
        ''' Builds a plain text transcript from `_history` using "You:" and "{AssistantName}:" prefixes.
        ''' </summary>
        Private Function BuildTranscriptPlain() As String
            Dim sb As New StringBuilder()
            For Each m In _history
                If m.Role = "user" Then
                    sb.AppendLine("You: " & m.Content)
                Else
                    sb.AppendLine(AssistantName & ": " & m.Content)
                End If
            Next
            Return sb.ToString()
        End Function

        ''' <summary>
        ''' Builds conversation text for LLM context, capped by `INI_ChatCap` (minimum 5000), taking the newest messages first.
        ''' </summary>
        Private Function BuildConversationForLlm() As String
            Dim sb As New StringBuilder()
            Dim cap As Integer = Math.Max(5000, If(_context IsNot Nothing, _context.INI_ChatCap, 0))
            Dim acc = 0
            For i = _history.Count - 1 To 0 Step -1
                Dim line = If(_history(i).Role = "user", "User: ", AssistantName & ": ") & _history(i).Content & Environment.NewLine
                If acc + line.Length > cap Then
                    Dim remain = cap - acc
                    If remain > 0 Then sb.Insert(0, line.Substring(line.Length - remain))
                    Exit For
                Else
                    sb.Insert(0, line)
                    acc += line.Length
                End If
            Next
            Return sb.ToString()
        End Function

        ''' <summary>
        ''' Removes some Markdown formatting artifacts for plain transcript usage.
        ''' </summary>
        Private Shared Function StripMarkdownForTranscript(md As String) As String
            If String.IsNullOrEmpty(md) Then Return ""
            Dim s = Regex.Replace(md, "```.*?```", "", RegexOptions.Singleline)
            s = s.Replace("**", "").Replace("__", "").Replace("*", "").Replace("_", "").Replace("`", "")
            Return s
        End Function

        ''' <summary>
        ''' Returns a simple part-of-day bucket based on the current local hour.
        ''' </summary>
        Private Shared Function GetPartOfDay() As String
            Dim h = DateTime.Now.Hour
            If h < 12 Then Return "Morning"
            If h < 18 Then Return "Afternoon"
            Return "Evening"
        End Function
    End Class

End Namespace
