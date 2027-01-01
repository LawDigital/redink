' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: Form1.vb
' Class: frmAIChat
' Part of: Red Ink for Excel
' Purpose: Provides a Windows Forms chat interface to an LLM for an Excel add-in.
'          Supports sending user prompts, including worksheet content or a cell
'          selection, persisting chat history, switching between two models,
'          and executing structured commands returned by the LLM against the
'          active Excel workbook.
'
' Architecture:
' - UI Composition: Dynamically builds a TableLayoutPanel containing an instructions
'   label, chat history textbox, user input textbox, a checkbox panel, and a button panel.
'   Two FlowLayoutPanels host action buttons and option checkboxes.
' - Stores bounded transcripts per workbook and sheet, window geometry and user options.
' - Restores conversation roles for subsequent turns. Drafts remain in this session.
' - Prompt Construction: Builds a system prompt from SharedContext plus optional worksheet
'   (entire UsedRange) or selection data. Reference sheets persist per open source tab or apply once via (addws).
' - Worksheet Access: Uses Microsoft.Office.Interop.Excel to read ActiveWorkbook / ActiveSheet,
'   UsedRange, and current Selection; verifies availability before including content.
' - Command Execution: Parses embedded command blocks in LLM responses and applies resulting
'   instructions to Excel through ChatActions with one undo step per response.
' - Model Switching: Toggles between two configured models (INI_Model / INI_Model_2) if second
'   API is enabled (INI_SecondAPI).
' - Asynchronous Flow: Uses async/await for LLM calls; inserts a temporary “Thinking...” line
'   and replaces it with the final response.
' - Formatting: Normalizes bullet points, strips Markdown emphasis, and optionally executes
'   commands if write access is granted.
' - UI Thread Safety: Marshals updates through UpdateUIAsync / Invoke checks.
' - Clipboard Support: Copy entire chat or last assistant answer to clipboard.
' - Lifecycle: Restores previous chat, saves state on close, and sends a time‑aware welcome
'   message on first load if history is empty.
' =============================================================================

Option Explicit On
Option Strict Off

Imports System.Diagnostics
Imports System.Drawing
Imports System.Globalization
Imports System.IO
Imports System.Runtime.InteropServices
Imports System.Text.RegularExpressions
Imports System.Threading.Tasks
Imports System.Windows.Forms
Imports System.Windows.Forms.VisualStyles.VisualStyleElement
Imports Microsoft.Office.Core
Imports Microsoft.Office.Interop.Excel
Imports SharedLibrary.SharedLibrary
Imports SharedLibrary.SharedLibrary.SharedContext
Imports SharedLibrary.SharedLibrary.SharedMethods

''' <summary>
''' Chat form integrating an LLM with Excel context (worksheet / selection) and optional command execution.
''' </summary>
Public Class frmAIChat

    ''' <summary>Application name.</summary>
    Const AN As String = "Red Ink"
    ''' <summary>Alias used for chatbot display.</summary>
    Const AN5 As String = "Inky"   ' for Chatbox
    ''' <summary>Trigger token to include additional worksheets.</summary>
    Private Const ExtWSTrigger As String = "(addws)"

    ''' <summary>Tracks whether a newline precedes next appended user text.</summary>
    Private PreceedingNewline As String = ""
    ''' <summary>Persisted prior chat restored once at start of session.</summary>
    ''' <summary>User interface culture display name derived from Excel UI language.</summary>
    Private UserLanguage As String = New CultureInfo(Globals.ThisAddIn.Application.LanguageSettings.LanguageID(MsoAppLanguageID.msoLanguageIDUI)).DisplayName
    ''' <summary>System (instruction) prompt sent with each LLM call.</summary>
    Private SystemPrompt As String = ""

    ''' <summary>Button: copy entire chat history.</summary>
    Private WithEvents btnCopy As New System.Windows.Forms.Button() With {.Text = "Copy All", .AutoSize = True}
    ''' <summary>Button: copy last assistant answer.</summary>
    Private WithEvents btnCopyLastAnswer As New System.Windows.Forms.Button() With {.Text = "Copy Last Answer", .AutoSize = True}
    ''' <summary>Button: clear current conversation.</summary>
    Private WithEvents btnClear As New System.Windows.Forms.Button() With {.Text = "Clear", .AutoSize = True}
    ''' <summary>Button: close form.</summary>
    Private WithEvents btnExit As New System.Windows.Forms.Button() With {.Text = "Close", .AutoSize = True}
    ''' <summary>Button: send prompt to LLM.</summary>
    Private WithEvents btnSend As New System.Windows.Forms.Button() With {.Text = "Send", .AutoSize = True}
    ''' <summary>Button: toggle between two configured models.</summary>
    Private WithEvents btnSwitchModel As New System.Windows.Forms.Button() With {.Text = "Secondary Model", .AutoSize = True}
    ''' <summary>Checkbox: include entire worksheet UsedRange.</summary>
    Private WithEvents chkIncludeDocText As New System.Windows.Forms.CheckBox() With {.Text = "Include worksheet", .AutoSize = True, .Checked = My.Settings.IncludeDocument}
    ''' <summary>Checkbox: include only current selection (if not including entire sheet).</summary>
    Private WithEvents chkIncludeselection As New System.Windows.Forms.CheckBox() With {.Text = "Include selection", .AutoSize = True, .Checked = If(My.Settings.IncludeDocument, False, My.Settings.IncludeSelection)}
    ''' <summary>Checkbox: permit execution of commands returned by LLM.</summary>
    Private WithEvents chkPermitCommands As New System.Windows.Forms.CheckBox() With {.Text = "Grant write access", .AutoSize = True, .Checked = My.Settings.DoCommands}
    ''' <summary>Checkbox: control TopMost behavior.</summary>
    Private WithEvents chkStayOnTop As New System.Windows.Forms.CheckBox() With {.Text = "Do not stay on top", .AutoSize = True, .Checked = My.Settings.NotAlwaysOnTop}

    Private WithEvents chkInkyMemory As New System.Windows.Forms.CheckBox() With {
        .Text = "Inky Memory",
        .AutoSize = True,
        .Checked = My.Settings.ChatInkyMemory
    }

    Private WithEvents lnkEditMemory As New LinkLabel() With {
        .Text = "Edit",
        .AutoSize = True,
        .Visible = My.Settings.ChatInkyMemory,
        .Margin = New Padding(0, 5, 0, 0)
    }

    ''' <summary>Panel hosting action buttons.</summary>
    Dim pnlButtons As New FlowLayoutPanel() With {
        .Dock = DockStyle.Bottom,
        .FlowDirection = FlowDirection.LeftToRight,
        .AutoSize = True,
        .AutoSizeMode = AutoSizeMode.GrowAndShrink,
        .Height = 40
    }

    ''' <summary>Panel hosting option checkboxes.</summary>
    Dim pnlCheckboxes As New FlowLayoutPanel() With {
        .Dock = DockStyle.Bottom,
        .FlowDirection = FlowDirection.LeftToRight,
        .AutoSize = True,
        .AutoSizeMode = AutoSizeMode.GrowAndShrink,
        .Height = 40
    }

    ''' <summary>
    ''' SplitContainer separating the chat history (Panel1) from the user input (Panel2).
    ''' The splitter bar allows the user to resize the input area by dragging.
    ''' </summary>
    Private WithEvents splitChat As New SplitContainer() With {
        .Dock = DockStyle.Fill,
        .Orientation = Orientation.Horizontal,
        .FixedPanel = FixedPanel.Panel2,
        .SplitterWidth = 6,
        .Panel2MinSize = 40,
        .Panel1MinSize = 100
    }

    ''' <summary>Shared context providing configuration and prompts.</summary>
    Private _context As ISharedContext = New SharedContext()

    ''' <summary>Indicates whether second model/API is active.</summary>
    Private _useSecondApi As Boolean = False

    ''' <summary>Current session chat messages (role, content).</summary>
    Private _chatHistory As New List(Of (Role As String, Content As String))

    Private Const PersistedContextFileName As String = "redink-excelchatcontext.txt"

    Private Shared ReadOnly SupportedContextExtensions As String() = {
        ".txt", ".rtf", ".doc", ".docx", ".xlsx", ".pdf", ".pptx", ".ini", ".csv", ".log",
        ".json", ".xml", ".html", ".htm", ".md", ".vb", ".cs", ".js", ".ts",
        ".py", ".java", ".cpp", ".c", ".h", ".sql", ".yaml", ".yml"
    }

    Private Shared _cachedLoadedContextContent As String = Nothing
    Private Shared _cachedLoadedContextPath As String = Nothing

    Private _loadedContextContent As String = Nothing
    Private _loadedContextPath As String = Nothing

    ''' <summary>
    ''' Individual documents currently loaded as external context. Each entry keeps its
    ''' file name and extracted content so documents can be added or removed individually.
    ''' The combined _loadedContextContent is rebuilt from this list and every document
    ''' is wrapped in numbered &lt;documentN name="…"&gt; tags.
    ''' </summary>
    Private _loadedContextDocuments As New List(Of ContextDocument)

    Private _isUpdatingPersistContextCheckbox As Boolean = False
    ' Form-lifetime cancellation prevents completed model calls from manipulating
    ' a disposed chat window or an Office host that has already exited.
    Private ReadOnly _chatLifetimeCts As New System.Threading.CancellationTokenSource()

    Private ReadOnly Property ChatLifetimeEnded As System.Boolean
        Get
            Return _chatLifetimeCts.IsCancellationRequested OrElse Me.IsDisposed OrElse Me.Disposing
        End Get
    End Property

    Private _dialogOwnerScope As System.IDisposable = Nothing
    Private ReadOnly _toolTip As New System.Windows.Forms.ToolTip()

    Private WithEvents btnLoadContext As New System.Windows.Forms.Button() With {.Text = "Load Context", .AutoSize = True}

    Private WithEvents chkPersistContext As New System.Windows.Forms.CheckBox() With {
        .Text = "Persist context temporarily",
        .AutoSize = True
    }

    ''' <summary>
    ''' Initializes the chat form, constructing dynamic layout and binding provided context.
    ''' </summary>
    ''' <param name="context">Shared context instance used for prompt and settings.</param>
    Public Sub New(context As ISharedContext)
        ' This call is required by the designer.
        InitializeComponent()

        Me.AutoSize = False

        txtChatHistory.Multiline = True
        txtUserInput.Multiline = True
        txtUserInput.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        txtUserInput.WordWrap = True

        ' 1) Create TableLayoutPanel
        Dim mainLayout As New TableLayoutPanel() With {
            .ColumnCount = 1,
            .RowCount = 4,
            .Dock = DockStyle.Fill,
            .AutoSize = False,
            .Padding = New Padding(10)
        }

        ' 2) Set column width to 100%
        mainLayout.ColumnStyles.Clear()
        mainLayout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))

        ' 3) Right inner padding 20 px
        mainLayout.Padding = New Padding(left:=10, top:=10, right:=20, bottom:=10)

        ' 4) Define rows:
        ' Row 0 (instructions): Auto-size to content
        ' Row 1 (split container with chat + input): Fill remaining space (100%)
        ' Row 2 (checkboxes): Auto-size to content
        ' Row 3 (buttons): Auto-size to content
        mainLayout.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        mainLayout.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))
        mainLayout.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        mainLayout.RowStyles.Add(New RowStyle(SizeType.AutoSize))

        ' 5) Configure controls
        lblInstructions.AutoSize = True
        lblInstructions.Dock = DockStyle.Top
        txtChatHistory.Dock = DockStyle.Fill
        txtUserInput.Dock = DockStyle.Fill

        ' 6) Configure the SplitContainer panels
        ' Panel1 = chat history (top), Panel2 = user input (bottom, resizable via splitter)
        splitChat.Panel1.Controls.Add(txtChatHistory)
        splitChat.Panel2.Controls.Add(Global.SharedLibrary.SharedLibrary.SharedMethods.CreateChatDictationInput(txtUserInput, context, smallIcon:=True))
        splitChat.SplitterDistance = 300 ' Default: generous space for chat history

        ' 7) Add controls to table
        mainLayout.Controls.Add(lblInstructions, 0, 0)
        mainLayout.Controls.Add(splitChat, 0, 1)
        mainLayout.Controls.Add(pnlCheckboxes, 0, 2)
        mainLayout.Controls.Add(pnlButtons, 0, 3)

        ' 8) Refill form
        Me.Controls.Clear()
        Me.Controls.Add(mainLayout)

        _context = context
        PrepareExcelChat(mainLayout)
    End Sub

    Protected Overrides Sub OnHandleCreated(e As System.EventArgs)
        MyBase.OnHandleCreated(e)

        If Me.Visible AndAlso _dialogOwnerScope Is Nothing Then
            _dialogOwnerScope = SharedMethods.PushDialogOwner(Me)
        End If
    End Sub

    Protected Overrides Sub OnHandleDestroyed(e As System.EventArgs)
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

    ''' <summary>
    ''' Handles form load: restores state, initializes UI, attaches handlers, sends welcome if no history.
    ''' </summary>
    Private Async Sub frmAIChat_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        If _excelChatLoaded Then Return
        _excelChatLoaded = True

        Me.StartPosition = FormStartPosition.Manual
        Me.KeyPreview = True

        EnsureSheetChat(True)

        ' Set the form's title and custom icon
        Me.Text = $"Chat (using " & If(_useSecondApi, _context.INI_Model_2, _context.INI_Model) & ")"
        Me.Font = New System.Drawing.Font("Segoe UI", 9)
        Me.FormBorderStyle = FormBorderStyle.Sizable ' Ensure border supports icons
        Global.SharedLibrary.SharedLibrary.SharedMethods.ApplyStandardDialogIcon(Me)
        Me.TopMost = Me.Visible AndAlso Not chkStayOnTop.Checked

        ' Set the initial and minimum size of the form
        Me.MinimumSize = New Size(830, 521)

        If My.Settings.FormLocation <> System.Drawing.Point.Empty AndAlso My.Settings.FormSize <> Size.Empty Then
            Me.Location = My.Settings.FormLocation
            Me.Size = My.Settings.FormSize
        Else
            Me.StartPosition = FormStartPosition.CenterScreen
        End If
        SharedMethods.EnsureVisibleOnScreen(Me)

        ' Set input panel to double the original designer height (63px × 2 = 126px)
        Try
            Dim desiredInputHeight As Integer = 126
            Dim newDistance As Integer = splitChat.Height - desiredInputHeight - splitChat.SplitterWidth
            If newDistance >= splitChat.Panel1MinSize Then
                splitChat.SplitterDistance = newDistance
            End If
        Catch
            ' Layout not ready yet; keep default SplitterDistance
        End Try

        AddHandler txtUserInput.KeyDown, AddressOf UserInput_KeyDown
        AddHandler txtUserInput.KeyPress, AddressOf UserInput_KeyPress
        AddHandler Microsoft.Win32.SystemEvents.DisplaySettingsChanged, AddressOf OnDisplaySettingsChanged

        ' Set up instructions label
        lblInstructions.Text = $"Enter your question and click 'Send' or press Enter. Worksheet uses the active sheet. Large ranges use compact data or an overview with follow-up reads. Add '{ExtWSTrigger}' to choose other open sheets as read-only context. You can allow the chatbot to perform actions on your worksheet (move blocks, fill formulas, edit and format cells, add dropdowns, resize rows and columns, merge or unmerge cells): undo one request at a time with Undo or Ctrl+Z in the empty chat box. Use 'Load Context' to attach external background material."

        If _context.INI_PromptLib Then
            lblInstructions.Text &= " Type '/' at the start of a prompt or after whitespace to insert a prompt from the prompt library."
        End If

        lblInstructions.AutoSize = True
        lblInstructions.Height = 50
        lblInstructions.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right
        lblInstructions.TextAlign = ContentAlignment.MiddleLeft

        ' FlowLayoutPanel for buttons
        pnlButtons.Controls.Add(btnSend)
        pnlButtons.Controls.Add(btnUndoChat)
        AddHandler btnUndoChat.Click, Sub() ExcelAction("undoExcel")
        AddHandler btnSend.EnabledChanged, Sub() UpdateExcelUndoButton()
        UpdateExcelUndoButton()
        pnlButtons.Controls.Add(btnLoadContext)
        pnlButtons.Controls.Add(btnCopyLastAnswer)
        pnlButtons.Controls.Add(btnCopy)
        pnlButtons.Controls.Add(btnClear)
        Dim deleteSaved As New System.Windows.Forms.Button With {.Text = "Delete saved chat…", .AutoSize = True}
        AddHandler deleteSaved.Click, Sub() DeleteSavedExcelChat()
        AddHandler btnClear.EnabledChanged, Sub() deleteSaved.Enabled = btnClear.Enabled AndAlso btnLoadContext.Enabled
        AddHandler btnLoadContext.EnabledChanged, Sub() deleteSaved.Enabled = btnClear.Enabled AndAlso btnLoadContext.Enabled
        pnlButtons.Controls.Add(deleteSaved)
        If _context.INI_SecondAPI Then pnlButtons.Controls.Add(btnSwitchModel)
        pnlButtons.Controls.Add(btnExit)

        pnlCheckboxes.Controls.Add(chkIncludeselection)
        pnlCheckboxes.Controls.Add(chkIncludeDocText)
        pnlCheckboxes.Controls.Add(_moreSheets)
        AddHandler _moreSheets.Click, Sub() ChooseChatSheets()
        AddHandler btnSend.EnabledChanged, Sub() RefreshSheetButton()
        AddHandler chkIncludeDocText.CheckedChanged, Sub() RefreshSheetButton()
        AddHandler chkIncludeselection.CheckedChanged, Sub() RefreshSheetButton()
        pnlCheckboxes.Controls.Add(chkPermitCommands)
        pnlCheckboxes.Controls.Add(chkStayOnTop)
        pnlCheckboxes.Controls.Add(chkInkyMemory)
        pnlCheckboxes.Controls.Add(lnkEditMemory)
        pnlCheckboxes.Controls.Add(chkPersistContext)


        AddHandler btnCopy.Click, AddressOf btnCopy_Click
        AddHandler btnClear.Click, AddressOf btnClear_Click
        AddHandler btnSend.Click, AddressOf btnSend_Click
        AddHandler btnCopyLastAnswer.Click, AddressOf btnCopyLastAnswer_Click
        AddHandler btnSwitchModel.Click, AddressOf btnSwitchModel_Click
        AddHandler btnExit.Click, AddressOf btnExit_Click
        AddHandler chkIncludeDocText.Click, AddressOf chkIncludeDocText_Click
        AddHandler chkPermitCommands.Click, AddressOf chkPermitCommands_Click
        AddHandler chkStayOnTop.Click, AddressOf chkStayontop_Click
        AddHandler chkInkyMemory.Click, AddressOf chkInkyMemory_Click
        AddHandler lnkEditMemory.LinkClicked, AddressOf lnkEditMemory_LinkClicked
        AddHandler btnLoadContext.Click, AddressOf btnLoadContext_Click
        AddHandler chkPersistContext.CheckedChanged, AddressOf chkPersistContext_CheckedChanged

        _isUpdatingPersistContextCheckbox = True
        Try : chkPersistContext.Checked = My.Settings.ChatPersistContext : Catch : chkPersistContext.Checked = False : End Try
        _isUpdatingPersistContextCheckbox = False
        UpdatePersistContextTooltip()
        UpdateSwitchModelButtonText()

        If Not chkPersistContext.Checked Then
            DeletePersistedContextFile(False)
        End If

        _conversation.SetBusy(True)
        Try
            Await RestoreLoadedContextAsync()
        Finally
            If Not ChatLifetimeEnded Then _conversation.SetBusy(False)
        End Try
        If ChatLifetimeEnded Then Return
        UpdateLoadContextButtonText()

        _restoringChat = False
        If Not EnsureSheetChat(True) Then Return
        If _pendingFinding IsNot Nothing Then
            DispatchExcelFinding()
            Return
        End If
        If String.IsNullOrWhiteSpace(txtChatHistory.Text) Then
            Dim result = Await WelcomeMessage()
            If ChatLifetimeEnded Then Return
        Else
            txtChatHistory.SelectionStart = txtChatHistory.Text.Length
            txtChatHistory.ScrollToCaret()
        End If

        If System.String.IsNullOrEmpty(txtUserInput.Text) Then _conversation.FocusInput()

    End Sub

    ''' <summary>
    ''' Repositions the form after monitor or resolution changes.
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

    ' A card may be the first operation that opens Chat. The callback reads
    ' the original window only after docking and context restoration are done.
    Private _pendingFinding As System.Func(Of ThisAddIn.ChatTurn, Global.SharedLibrary.SharedLibrary.InkyAutoDiscussion)
    Private _restoringChat As System.Boolean = True
    Private _finding As Global.SharedLibrary.SharedLibrary.InkyAutoDiscussion
    Private _findingOwner As ThisAddIn.ChatTurn
    Private _pendingExcelTurn As ThisAddIn.ChatTurn

    Friend Sub ObserveExcelChange(sheet As System.Object)
        _pendingExcelTurn?.SheetChanged(sheet)
    End Sub

    Private Function SameExcelGrant(whole As System.Boolean) As System.Boolean
        Return chkIncludeDocText.Checked = whole AndAlso chkIncludeselection.Checked <> whole
    End Function

    Private Async Sub DispatchExcelFinding()
        If _pendingFinding Is Nothing OrElse _restoringChat OrElse _openingWindow IsNot Nothing OrElse ChatLifetimeEnded Then Return
        If btnSend.Enabled AndAlso Not EnsureSheetChat(True) Then
            _pendingFinding = Nothing
            Return
        End If
        Dim prepare = _pendingFinding
        _pendingFinding = Nothing
        If Not btnSend.Enabled Then
            AppendSystemError("Chat is busy. Reopen the suggestion when the current request finishes.")
            Return
        End If
        Try
            _conversation.SetBusy(True)
            Dim owner As New ThisAddIn.ChatTurn(Globals.ThisAddIn.Application, ExcelRequestWindow(), captureCells:=False)
            Dim finding = prepare.Invoke(owner)
            If finding Is Nothing OrElse Not owner.Current(False) Then
                AppendSystemError("The worksheet or finding changed. Return to Inky Auto and review it again.")
                Return
            End If
            _findingOwner = owner
            _finding = finding
            AppendToChatHistory(PreceedingNewline & "You: " & finding.Caption & Environment.NewLine & Environment.NewLine, "user", PreceedingNewline.Length)
            _conversation.AppendMessage("user", finding.Caption)
            _chatHistory.Add(("user", finding.Caption))
            PreceedingNewline = Environment.NewLine
            _conversation.ShowProgress("Thinking…")
            ' This first turn is advice only. It never parses worksheet commands
            ' or consumes the user's draft, loaded context, memory or undo stack.
            Dim raw = Await SharedMethods.LLM(_context, Global.SharedLibrary.SharedLibrary.InkyAutoDiscussion.Guidance,
                finding.Request(), "", "", 0, _useSecondApi, True, cancellationToken:=_chatLifetimeCts.Token)
            If ChatLifetimeEnded Then Return
            If Not owner.FindingCurrent() Then
                _finding = Nothing
                _findingOwner = Nothing
                AppendSystemError("The worksheet or cells changed. Review the current finding in Inky Auto.")
                Return
            End If
            Dim answer = finding.Answer(raw)
            Await UpdateUIAsync(Sub()
                                    AppendToChatHistory(Environment.NewLine & AN5 & ": " & answer & Environment.NewLine, "assistant", Environment.NewLine.Length)
                                    _conversation.AppendMessage("assistant", answer)
                                    _chatHistory.Add(("assistant", answer))
                                End Sub)
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("ExcelChat.Discuss " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
            If Not ChatLifetimeEnded Then AppendSystemError("Inky could not discuss this finding. Retry from Inky Auto. No cells were changed.")
        Finally
            If Not ChatLifetimeEnded Then
                SaveExcelTranscript()
                _conversation.ShowProgress("")
                _conversation.SetBusy(False)
            End If
        End Try
    End Sub

    Private Sub UpdateSwitchModelButtonText()
        btnSwitchModel.Text = If(_useSecondApi, "Primary Model", "Secondary Model")
    End Sub

    ''' <summary>
    ''' Sends user prompt: builds context, includes worksheet/selection, calls LLM, appends response, executes commands if allowed.
    ''' </summary>
    Private Async Sub btnSend_Click(sender As Object, e As EventArgs)
        If ChatLifetimeEnded Then Return
        If Not btnSend.Enabled OrElse _restoringChat OrElse Not EnsureSheetChat(True, True) Then Return
        Dim userPrompt As String = txtUserInput.Text.Trim()
        If userPrompt = "" Then Return

        Dim originalInput As System.String = txtUserInput.Text
        Dim pending As System.Boolean = False
        Try
            _conversation.SetBusy(True)
            Dim secondApi As System.Boolean = _useSecondApi
            Dim modelName As System.String = If(secondApi, _context.INI_Model_2, _context.INI_Model)
            Dim wholeSheet As System.Boolean = chkIncludeDocText.Checked
            If wholeSheet AndAlso chkIncludeselection.Checked Then Throw New System.InvalidOperationException("Choose either Selection or Worksheet and retry.")
            Dim includeData As System.Boolean = wholeSheet OrElse chkIncludeselection.Checked
            Dim writeAllowed As System.Boolean = My.Settings.DoCommands AndAlso chkPermitCommands.Checked
            Dim vbaSession As System.Object = _vbaGrant
            Dim turn As ThisAddIn.ChatTurn = Nothing
            If writeAllowed AndAlso Not Globals.ThisAddIn.Application.EnableEvents Then
                writeAllowed = False
                AppendSystemMessage("Excel change notifications are off. Chat cannot monitor edits, so this request is read-only.")
            End If
            If includeData OrElse (writeAllowed AndAlso Globals.ThisAddIn.Application.ActiveWorkbook IsNot Nothing) Then
                turn = New ThisAddIn.ChatTurn(Globals.ThisAddIn.Application, ExcelRequestWindow(), captureCells:=includeData)
                _pendingExcelTurn = turn
                If writeAllowed AndAlso Not turn.Current(True) Then
                    writeAllowed = False
                    AppendSystemMessage("Grouped worksheets are read-only in chat. Ungroup them to enable edits.")
                End If
            Else
                writeAllowed = False
            End If
            SystemPrompt = _context.SP_ChatExcel().Replace("{UserLanguage}", UserLanguage).
                Replace("{Location}", ThisAddIn.Location) &
                $" Your name is '{AN5}'. The current date and time is: {DateTime.Now.ToString("MMMM dd, yyyy hh:mm tt")}. " &
                If(chkIncludeDocText.Checked, vbLf & "You have access to the user's document. " & vbLf, "") &
                If(includeData, vbLf & "Use only the selection or focus explicitly identified in the worksheet context. If neither is supplied, do not infer an active cell." & vbLf & " ", "") &
                If(writeAllowed, _context.SP_Add_ChatExcel_Commands & System.Environment.NewLine & ThisAddIn.ChatLayout.Guide & System.Environment.NewLine & ThisAddIn.ChatActions.ObjectGuide, _context.SP_Add_Chat_NoCommands)

            If Not includeData OrElse (Not writeAllowed AndAlso Not My.Settings.ExcelChatPrograms) Then
                SystemPrompt &= System.Environment.NewLine & "Do not run a program here. Only when a program is the practical solution, explain why and suggest " & ThisAddIn.ChatActions.RepeatActionsSetting & " with Selection or Worksheet. For changes also enable Allow edits."
            End If
            If Not includeData OrElse Not writeAllowed OrElse vbaSession Is Nothing Then
                SystemPrompt &= System.Environment.NewLine & ThisAddIn.ChatActions.VbaOff
            End If
            If chkIncludeselection.Checked OrElse chkIncludeDocText.Checked Then
                SystemPrompt &= System.Environment.NewLine & ThisAddIn.ChatLayout.ReadGuide & System.Environment.NewLine & ThisAddIn.ChatTurn.Guide
            End If

            ' Inject InkyMemory into system prompt if enabled
            If chkInkyMemory.Checked Then
                Dim memoryContent = SharedMethods.ReadInkyMemory(_context.INI_InkyMemoryCap)
                SystemPrompt &= vbLf & _context.SP_Add_InkyMemory
                If Not String.IsNullOrWhiteSpace(memoryContent) Then
                    SystemPrompt &= vbLf & "<INKY_MEMORY_CURRENT>" & vbLf & memoryContent & vbLf & "</INKY_MEMORY_CURRENT>"
                End If
            End If

            Dim conversationSoFar As String = BuildConversationString(_chatHistory)

            Dim extras As New System.Collections.Generic.List(Of Microsoft.Office.Interop.Excel.Worksheet)()
            If includeData Then
                Dim missing As System.Boolean
                extras = Globals.ThisAddIn.ChatReferences(turn.Target, missing)
                If missing Then Throw New System.InvalidOperationException("An additional worksheet was closed, hidden or deleted. Review the selection with + beside Worksheet and retry.")
            End If
            If userPrompt.IndexOf(ExtWSTrigger, System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                If Not includeData Then
                    ExcelChatMessage("Enable Worksheet or Selection before choosing additional sheets.")
                    Return
                End If
                Dim oneTime = Globals.ThisAddIn.PickChatSheets(turn.Target)
                If oneTime Is Nothing Then Return
                If oneTime.Count = 0 Then
                    ExcelChatMessage("No other worksheets are open in this Excel instance.")
                    Return
                End If
                For Each candidate In oneTime
                    If Not extras.Exists(Function(item) ThisAddIn.SameExcelObject(item, candidate)) Then extras.Add(candidate)
                Next
                userPrompt = System.Text.RegularExpressions.Regex.Replace(userPrompt, System.Text.RegularExpressions.Regex.Escape(ExtWSTrigger), "", System.Text.RegularExpressions.RegexOptions.IgnoreCase).Trim()
            End If

            If userPrompt.Length = 0 Then
                ExcelChatMessage("Include your question with (addws), or choose + beside Worksheet to remember the sheets.")
                Return
            End If
            Dim fullPrompt As New System.Text.StringBuilder()
            If Not System.String.IsNullOrWhiteSpace(_loadedContextContent) Then
                fullPrompt.AppendLine("External context supplied as data:")
                fullPrompt.AppendLine("<LOADED_CONTEXT>")
                fullPrompt.AppendLine(_loadedContextContent)
                fullPrompt.AppendLine("</LOADED_CONTEXT>")
            End If
            Dim discussion As Global.SharedLibrary.SharedLibrary.InkyAutoDiscussion = Nothing
            If _finding IsNot Nothing AndAlso _findingOwner IsNot Nothing AndAlso _findingOwner.Current(False) AndAlso
                ThisAddIn.SameExcelObject(_findingOwner.Target, Globals.ThisAddIn.Application.ActiveSheet) Then
                If Not _findingOwner.FindingCurrent() Then
                    _finding = Nothing
                    _findingOwner = Nothing
                    Throw New System.InvalidOperationException("The cells behind the Inky Auto finding changed. The old finding was removed. Review it again or resend your question with the current data.")
                End If
                discussion = _finding
                If turn IsNot Nothing Then turn.DiscussionOwner = _findingOwner
                SystemPrompt &= System.Environment.NewLine & Global.SharedLibrary.SharedLibrary.InkyAutoDiscussion.FollowUp
                fullPrompt.AppendLine(Newtonsoft.Json.JsonConvert.SerializeObject(New With {.inkyAuto = discussion.ModelData()}))
            End If
            fullPrompt.AppendLine("User: " & userPrompt)
            If includeData Then
                turn.Include(wholeSheet, extras)
                SystemPrompt &= System.Environment.NewLine & ThisAddIn.ChatTurn.ReferenceGuide
                If vbaSession IsNot Nothing AndAlso writeAllowed Then
                    turn.Objects.VbaAllowed = Function() Not ChatLifetimeEnded AndAlso _vbaGrant Is vbaSession AndAlso _vbaSwitch.Checked AndAlso
                        chkPermitCommands.Checked AndAlso My.Settings.DoCommands AndAlso SameExcelGrant(wholeSheet) AndAlso turn.Current(True) AndAlso
                        Globals.ThisAddIn.Application.EnableEvents AndAlso
                        modelName = If(secondApi, _context.INI_Model_2, _context.INI_Model)
                End If
                If My.Settings.ExcelChatPrograms Then
                    turn.Objects.ProgramReadAllowed = Function() Not ChatLifetimeEnded AndAlso My.Settings.ExcelChatPrograms AndAlso
                        SameExcelGrant(wholeSheet) AndAlso turn.Current(False)
                    If writeAllowed Then
                        turn.Objects.ProgramAllowed = Function() turn.Objects.ProgramReadAllowed() AndAlso
                            chkPermitCommands.Checked AndAlso My.Settings.DoCommands AndAlso turn.Current(True)
                    End If
                    SystemPrompt &= System.Environment.NewLine & turn.Objects.InspectionHints()
                End If
                If writeAllowed Then
                    SystemPrompt &= System.Environment.NewLine & turn.Objects.ActionHints() & " For extra command help request <excel_read>{""mode"":""help""}</excel_read>."
                End If
                Dim windowTokens = Global.SharedLibrary.SharedLibrary.PrimaryModelManager.ConfiguredContextWindowTokens(secondApi)
                Dim available = ThisAddIn.ChatTurn.InputBudget(_context.INI_TextAnalyzeMaxSourceChars, windowTokens,
                    If(secondApi, _context.INI_MaxOutputToken_2, _context.INI_MaxOutputToken),
                    If(secondApi, _context.INI_APICall_2, _context.INI_APICall),
                    If(secondApi, _context.INI_Endpoint_2, _context.INI_Endpoint), SystemPrompt)
                _conversation.ShowProgress("Reading worksheet…")
                Await turn.Prepare(available, fullPrompt.ToString(), conversationSoFar, _chatLifetimeCts.Token)
                If ChatLifetimeEnded Then Return
            Else
                fullPrompt.AppendLine("The conversation so far (without worksheet content):" & vbLf & conversationSoFar)
            End If
            _previousChatPrompt = originalInput.Trim()
            ' Update UI on the UI thread
            Await UpdateUIAsync(Sub()
                                    _conversation.AppendMessage("user", userPrompt.TrimEnd())
                                    AppendToChatHistory(PreceedingNewline & "You: " & userPrompt.TrimEnd() & Environment.NewLine & Environment.NewLine, "user", PreceedingNewline.Length)
                                    If txtUserInput.Text = originalInput Then
                                        txtUserInput.Clear()
                                        txtUserInput.ClearUndo()
                                    End If
                                    PreceedingNewline = Environment.NewLine
                                End Sub)

            _chatHistory.Add(("user", userPrompt.TrimEnd()))
            pending = True
            If includeData AndAlso turn.HistoryLimited Then AppendSystemMessage("Older conversation omitted to fit the model context.")

            ' Add a placeholder for AI response while waiting
            Await UpdateUIAsync(Sub()
                                    _thinkingOffset = txtChatHistory.TextLength
                                    _storedThinkingOffset = _storedChat.Length
                                    AppendToChatHistory($"{AN5}: Thinking...")
                                    _conversation.ShowProgress("Thinking…")
                                End Sub)

            ' The host schedules the complete traversal. Intermediate responses
            ' never enter the transcript, memory, clipboard or command parser.
            If includeData AndAlso turn.SectionCount > 0 Then
                For sectionIndex As System.Int32 = 1 To turn.SectionCount
                    Dim accepted As System.Boolean = False
                    For attempt As System.Int32 = 0 To 1
                        _chatLifetimeCts.Token.ThrowIfCancellationRequested()
                        If Not SameExcelGrant(wholeSheet) OrElse Not turn.Current(False) OrElse
                            modelName <> If(secondApi, _context.INI_Model_2, _context.INI_Model) Then
                            Throw New System.InvalidOperationException("The worksheet, scope or model changed. No edits were applied.")
                        End If
                        _conversation.ShowProgress("Reviewing worksheet part " & sectionIndex.ToString() & " of " & turn.SectionCount.ToString() & "…")
                        Dim note = Await SharedMethods.LLM(_context, ThisAddIn.ChatTurn.SectionGuide, turn.SectionPrompt(attempt > 0),
                            "", "", 0, secondApi, True, cancellationToken:=_chatLifetimeCts.Token)
                        If ChatLifetimeEnded Then Return
                        _chatLifetimeCts.Token.ThrowIfCancellationRequested()
                        discussion?.CheckReply(note)
                        If turn.AcceptSection(note) Then
                            accepted = True
                            Exit For
                        End If
                        System.Diagnostics.Trace.WriteLine("ExcelChat.IncompletePart " & sectionIndex.ToString() & "/" & turn.SectionCount.ToString())
                    Next
                    If Not accepted Then Throw New System.InvalidOperationException("Worksheet part " & sectionIndex.ToString() &
                        " of " & turn.SectionCount.ToString() & " could not be analysed completely. Narrow the range or use a larger context. No edits were applied.")
                Next
                _conversation.ShowProgress("Combining worksheet results…")
            End If

            ' Intermediate read requests never reach history, memory or edit execution.
            Dim aiResponseOriginal As System.String = Nothing
            For round As System.Int32 = 0 To ThisAddIn.ChatTurn.MaxReads
                If includeData AndAlso (Not SameExcelGrant(wholeSheet) OrElse Not turn.Current(False)) Then Throw New System.InvalidOperationException("The Excel scope changed. Please retry.")
                Dim message = If(includeData, turn.Prompt(), fullPrompt.ToString())
                If modelName <> If(secondApi, _context.INI_Model_2, _context.INI_Model) Then
                    Throw New System.InvalidOperationException("The configured model changed. Please retry.")
                End If
                aiResponseOriginal = Await SharedMethods.LLM(_context, SystemPrompt, message, "", "", 0, secondApi, True, cancellationToken:=_chatLifetimeCts.Token)
                If ChatLifetimeEnded Then Return
                discussion?.CheckReply(aiResponseOriginal)
                If includeData AndAlso (Not SameExcelGrant(wholeSheet) OrElse Not turn.Current(False) OrElse
                    modelName <> If(secondApi, _context.INI_Model_2, _context.INI_Model)) Then
                    Throw New System.InvalidOperationException("The worksheet, scope or model changed. No edits were applied.")
                End If
                If Not ThisAddIn.ChatTurn.IsRequest(aiResponseOriginal) Then
                    If includeData Then
                        turn.RequireComplete()
                        If round < ThisAddIn.ChatTurn.MaxReads AndAlso turn.RequestReferenceEvidence() Then
                            _conversation.ShowProgress("Checking large worksheet ranges…")
                            Continue For
                        End If
                    End If
                    Exit For
                End If
                If Not includeData Then Throw New System.InvalidOperationException("Enable Worksheet or Selection for range reads.")
                _conversation.ShowProgress("Reading ranges… " & (round + 1).ToString())
                If Not SameExcelGrant(wholeSheet) Then Throw New System.InvalidOperationException("The Excel scope changed. No further ranges were read.")
                turn.ValidateInputs()
                Dim earlier = turn.ProgramExplanations.Count
                Await turn.ReadMore(aiResponseOriginal, _chatLifetimeCts.Token)
                If ChatLifetimeEnded Then Return
                If turn.ProgramExplanations.Count > earlier Then _conversation.ShowProgress(turn.ProgramExplanations.Last())
            Next

            ' Guard against an empty/whitespace response so the chat does not render a
            ' bare "Inky:" line. Surface it as an error and restore the prompt so the
            ' user can resend without retyping.
            If String.IsNullOrWhiteSpace(aiResponseOriginal) Then
                Await UpdateUIAsync(Sub()
                                        RemoveLastLineFromChatHistory()
                                        AppendToChatHistory(Environment.NewLine & $"{AN5}: The model returned an empty response. Please try again." & Environment.NewLine, "responseError", Environment.NewLine.Length)
                                        _conversation.AppendMessage("error", "The model returned an empty response. Please try again.")
                                        If txtUserInput.Text.Length = 0 Then txtUserInput.Text = originalInput
                                    End Sub)

                ' Remove the user turn we optimistically added so history stays consistent.
                If _chatHistory.Count > 0 AndAlso _chatHistory(_chatHistory.Count - 1).Role = "user" Then
                    _chatHistory.RemoveAt(_chatHistory.Count - 1)
                End If

                Return
            End If

            If discussion IsNot Nothing AndAlso (_findingOwner Is Nothing OrElse Not _findingOwner.FindingCurrent()) Then
                Throw New System.InvalidOperationException("The cells behind the finding changed. Review them before retrying.")
            End If
            If turn IsNot Nothing Then turn.ValidateInputs()

            ' Decode machine data before touching whitespace, bullets or Markdown.
            Dim richReply As System.String = ""
            Dim plan As ThisAddIn.ChatActions = Nothing
            Dim actionFailure As System.String = ""
            For attempt As System.Int32 = 0 To 1
                richReply = SharedMethods.StripInkyMemoryBlock(aiResponseOriginal)
                Try
                    If richReply.IndexOf("<INKY_MEMORY>", System.StringComparison.OrdinalIgnoreCase) >= 0 OrElse
                       richReply.IndexOf("</INKY_MEMORY>", System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                        Throw New System.FormatException("Incomplete or duplicate memory block.")
                    End If
                    plan = ThisAddIn.ChatActions.Decode(Globals.ThisAddIn, richReply, If(turn Is Nothing, Nothing, turn.Objects))
                    If plan.HasChanges AndAlso includeData AndAlso turn.UnreadPrimaryIndex() Then
                        Throw New System.InvalidOperationException("Inky only saw an overview of the primary range. Select the cells to change or specify a smaller range and retry. No changes were applied.")
                    End If
                    If attempt > 0 AndAlso plan.HasChanges AndAlso plan.VbaBody Is Nothing Then
                        Throw New System.InvalidOperationException("The second proposal did not contain a standalone VBA program. No changes were made.")
                    End If
                    If turn IsNot Nothing AndAlso turn.ProgramExplanations.Count > 0 Then
                        richReply = System.String.Join(System.Environment.NewLine, turn.ProgramExplanations) &
                            System.Environment.NewLine & System.Environment.NewLine & richReply
                    End If
                    Exit For
                Catch ex As ThisAddIn.ChatActions.UnsupportedCommand When attempt = 0 AndAlso includeData AndAlso
                    turn IsNot Nothing AndAlso turn.Objects.VbaAllowed IsNot Nothing AndAlso turn.Objects.VbaAllowed()
                    ' Only a missing command can request a replacement proposal. No parsing of prose,
                    ' permission failures, invalid rules or errors during execution may trigger this path.
                    Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("EXCEL_CHAT_VBA", "unsupported command, requesting one reviewed alternative")
                    richReply = ""
                Catch ex As System.Exception
                    actionFailure = ex.Message
                    richReply = ""
                    Exit For
                End Try
                turn.ValidateInputs()
                _conversation.ShowProgress("Checking a VBA alternative for your review…")
                Dim retryGuide = SystemPrompt & System.Environment.NewLine &
                    "The proposed command is unavailable. No edits ran. For this final reply propose only one standalone VBA body with a short explanation, or explain the limitation. No other commands, reads or memory updates."
                aiResponseOriginal = Await SharedMethods.LLM(_context, retryGuide, turn.Prompt(), "", "", 0, secondApi, True, cancellationToken:=_chatLifetimeCts.Token)
                If ChatLifetimeEnded Then Return
                discussion?.CheckReply(aiResponseOriginal)
                If Not turn.Objects.VbaAllowed() Then Throw New System.InvalidOperationException("VBA or the worksheet context changed. No edits were applied.")
                turn.ValidateInputs()
                If System.String.IsNullOrWhiteSpace(aiResponseOriginal) OrElse ThisAddIn.ChatTurn.IsRequest(aiResponseOriginal) Then
                    Throw New System.InvalidOperationException("No complete VBA proposal was received. No edits were applied.")
                End If
            Next
            Dim coverage = If(includeData, turn.ReferenceNotice(), "")
            Dim hasActions As System.Boolean = plan IsNot Nothing AndAlso plan.HasChanges
            Dim aiResponse As System.String = richReply.TrimEnd()
            If aiResponse.Length > 0 Then
                aiResponse = aiResponse.Replace($"{vbCrLf}* ", vbCrLf & ChrW(8226) & " ").Replace($"{vbCr}* ", vbCr & ChrW(8226) & " ").Replace($"{vbLf}* ", vbLf & ChrW(8226) & " ")
                aiResponse = aiResponse.Replace($"  *  ", "  " & ChrW(8226) & "  ")
            End If
            aiResponse = RemoveMarkdownFormatting(aiResponse)
            If chkInkyMemory.Checked AndAlso actionFailure.Length = 0 AndAlso plan IsNot Nothing AndAlso plan.VbaBody Is Nothing Then
                SharedMethods.ProcessInkyMemoryResponse(aiResponseOriginal, _context.INI_InkyMemoryCap)
            End If

            Await UpdateUIAsync(Sub()
                                    RemoveLastLineFromChatHistory()
                                    pending = False
                                    If Not System.String.IsNullOrWhiteSpace(aiResponse) Then
                                        AppendToChatHistory(Environment.NewLine & $"{AN5}: " & aiResponse.TrimEnd().Replace(vbCrLf, Environment.NewLine).Replace(vbLf, Environment.NewLine) & Environment.NewLine, "assistant", Environment.NewLine.Length)
                                        _conversation.AppendMessage("assistant", aiResponse, richReply)
                                    End If
                                    If coverage.Length > 0 Then AppendSystemMessage(coverage)
                                    If actionFailure.Length > 0 Then
                                        AppendSystemError(actionFailure)
                                    ElseIf writeAllowed AndAlso chkPermitCommands.Checked AndAlso My.Settings.DoCommands AndAlso
                                        (hasActions) Then
                                        If turn IsNot Nothing AndAlso turn.Current(True) Then
                                            Try
                                                If includeData AndAlso (Not SameExcelGrant(wholeSheet) OrElse Not turn.Current(False)) Then Throw New System.InvalidOperationException("The Excel scope changed.")
                                                turn.ValidateInputs()
                                            Catch ex As System.Exception
                                                AppendSystemError("No changes were applied. " & ex.Message)
                                                Return
                                            End Try
                                            If plan.VbaBody IsNot Nothing Then
                                                ApplyChatVba(turn, plan.VbaBody, richReply)
                                                Return
                                            End If
                                            ' The formula and object approvals can pump Office events.
                                            ' Keep observing through preflight. Only our own edits may echo.
                                            plan.BeforeChatWrite =
                                                Sub()
                                                    If _pendingExcelTurn IsNot turn Then Throw New System.InvalidOperationException("The active Excel request changed. Please retry.")
                                                    If Not Globals.ThisAddIn.Application.EnableEvents Then Throw New System.InvalidOperationException("Excel change notifications are off. No edits were applied.")
                                                    turn.ValidateInputs()
                                                    _pendingExcelTurn = Nothing
                                                End Sub
                                            ApplyChatResponse(plan, turn.Target, Function() turn.Current(True) AndAlso
                                                chkPermitCommands.Checked AndAlso My.Settings.DoCommands AndAlso (Not includeData OrElse SameExcelGrant(wholeSheet)), turn.Objects)
                                        Else
                                            AppendSystemError("The original Excel window, workbook or sheet changed, or sheets are grouped. No commands were applied. Return to the original window and retry.")
                                        End If
                                    ElseIf hasActions Then
                                        AppendSystemError("Excel write access is unavailable. No changes were applied.")
                                    End If
                                End Sub)

            If Not System.String.IsNullOrWhiteSpace(aiResponse) Then _chatHistory.Add(("assistant", aiResponse.TrimEnd()))

        Catch ex As System.Exception
            If Not ChatLifetimeEnded Then
                If pending Then
                    RemoveLastLineFromChatHistory()
                    If _chatHistory.Count > 0 AndAlso _chatHistory.Last().Role = "user" Then _chatHistory.RemoveAt(_chatHistory.Count - 1)
                    If txtUserInput.Text.Length = 0 Then txtUserInput.Text = _previousChatPrompt
                End If
                System.Diagnostics.Trace.WriteLine("ExcelChat.Send " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
                AppendSystemError(ex.Message)
            End If
        Finally
            _pendingExcelTurn = Nothing
            If Not ChatLifetimeEnded Then
                SaveExcelTranscript()
                _conversation.ShowProgress("")
                _conversation.SetBusy(False)
            End If
        End Try
    End Sub

    ''' <summary>
    ''' Sends a localized welcome message referencing current time of day.
    ''' </summary>
    Private Async Function WelcomeMessage() As System.Threading.Tasks.Task(Of System.String)
        _conversation.SetBusy(True)
        Try
            ' Build entire conversation so far into one string for context
            SystemPrompt = _context.SP_ChatExcel().Replace("{UserLanguage}", UserLanguage).Replace("{Location}", ThisAddIn.Location) &
                $" Your name is '{AN5}'. The current date and time is: {DateTime.Now.ToString("F")}. "

            ' Call the LLM function asynchronously
            Dim aiResponse As String = Await SharedMethods.LLM(_context, SystemPrompt,
                $"Welcome the user in {UserLanguage} by (1) referring to the time of day based on the current time in {UserLanguage} , such as in 'good morning', and (2) asking in {UserLanguage} what you can do, but do not say your name.",
                "", "", 0, _useSecondApi, True, cancellationToken:=_chatLifetimeCts.Token)
            If ChatLifetimeEnded Then Return ""

            aiResponse = aiResponse.Replace(vbLf, "").Replace(vbCr, "").Replace(vbCrLf, "") & vbCrLf
            aiResponse = aiResponse.Replace("**", "").Replace("_", "").Replace("`", "")

            ' Remove the "Thinking..." placeholder and update AI response on the UI thread
            Await UpdateUIAsync(Sub()
                                    AppendToChatHistory(Environment.NewLine & $"{AN5}: " & aiResponse, "assistant", Environment.NewLine.Length)
                                    _conversation.AppendMessage("assistant", aiResponse)
                                End Sub)

            _chatHistory.Add(("assistant", aiResponse))

            PreceedingNewline = Environment.NewLine
            Return ""

        Catch ex As System.Exception
            Return ""
        Finally
            If Not ChatLifetimeEnded Then _conversation.SetBusy(False)
        End Try
    End Function

    ''' <summary>
    ''' Safely executes a UI update action on the UI thread.
    ''' </summary>
    Private Async Function UpdateUIAsync(action As System.Action) As System.Threading.Tasks.Task
        If ChatLifetimeEnded Then Return
        If InvokeRequired Then
            Try
                Await System.Threading.Tasks.Task.Run(
                    Sub()
                        If Not ChatLifetimeEnded Then
                            Me.Invoke(New System.Action(
                                Sub()
                                    If Not ChatLifetimeEnded Then action()
                                End Sub))
                        End If
                    End Sub)
            Catch ex As System.ObjectDisposedException
                ' The host has already closed the chat while an async operation completed.
            Catch ex As System.InvalidOperationException When ChatLifetimeEnded
                ' The form handle was destroyed after the UI work was queued.
            End Try
        ElseIf Not ChatLifetimeEnded Then
            action()
        End If
    End Function

    ''' <summary>
    ''' Appends text to the chat history textbox.
    ''' </summary>
    Private Sub AppendToChatHistory(text As System.String, Optional role As System.String = "", Optional offset As System.Int32 = 0)
        If txtChatHistory.InvokeRequired Then
            txtChatHistory.Invoke(Sub() AppendToChatHistory(text, role, offset))
            Return
        End If
        If role = "user" Then _started = True
        If role.Length > 0 Then _chatRoles.Add(_storedChat.Length + offset, role)
        ' Context restoration, status lines and reopening are not chat activity.
        If role = "user" OrElse role = "assistant" OrElse role = "responseError" Then
            _lastExcelMessageUtc = System.DateTime.UtcNow.Ticks
            _excelTranscriptExpired = False
        End If
        _storedChat.Append(text)
        txtChatHistory.AppendText(text.Substring(0, offset) & ExcelDisplayText(text.Substring(offset), role))
    End Sub

    ''' <summary>
    ''' Removes only the pending placeholder, even if a context message arrived later.
    ''' </summary>
    Private Sub RemoveLastLineFromChatHistory()
        If txtChatHistory.InvokeRequired Then
            txtChatHistory.Invoke(Sub() RemoveLastLineFromChatHistory())
        Else
            Dim offset As System.Int32 = _thinkingOffset
            _thinkingOffset = -1
            Dim marker As System.String = $"{AN5}: Thinking..."
            If offset < 0 OrElse offset + marker.Length > txtChatHistory.TextLength Then Return
            If System.String.CompareOrdinal(txtChatHistory.Text, offset, marker, 0, marker.Length) <> 0 Then Return
            _storedChat.Remove(_storedThinkingOffset, marker.Length)
            For Each position As System.Int32 In New System.Collections.Generic.List(Of System.Int32)(_chatRoles.Keys)
                If position < _storedThinkingOffset + marker.Length Then Continue For
                Dim role As System.String = _chatRoles(position)
                _chatRoles.Remove(position)
                _chatRoles.Add(position - marker.Length, role)
            Next
            txtChatHistory.Select(offset, marker.Length)
            txtChatHistory.SelectedText = ""
        End If
    End Sub

    ''' <summary>
    ''' Toggles TopMost state and persists setting.
    ''' </summary>
    Private Sub chkStayontop_Click(sender As Object, e As EventArgs)
        Me.TopMost = Not _conversation.Docked AndAlso Not chkStayOnTop.Checked
        My.Settings.NotAlwaysOnTop = chkStayOnTop.Checked
        My.Settings.Save()
    End Sub

    ''' <summary>
    ''' Handles chkInkyMemory checkbox click. Persists preference and toggles edit link visibility.
    ''' </summary>
    Private Sub chkInkyMemory_Click(sender As Object, e As EventArgs)
        My.Settings.ChatInkyMemory = chkInkyMemory.Checked
        My.Settings.Save()
        lnkEditMemory.Visible = chkInkyMemory.Checked
    End Sub

    Private Sub lnkEditMemory_LinkClicked(sender As Object, e As LinkLabelLinkClickedEventArgs)
        SharedMethods.EditInkyMemoryFile()
    End Sub

    ''' <summary>
    ''' Toggles command execution permission and saves setting.
    ''' </summary>
    Private Sub chkPermitCommands_Click(sender As Object, e As EventArgs)
        My.Settings.DoCommands = chkPermitCommands.Checked
        My.Settings.Save()
    End Sub

    ''' <summary>
    ''' Handles inclusion of selection: validates selection, toggles worksheet inclusion, persists setting.
    ''' </summary>
    Private Sub chkIncludeselection_Click(sender As Object, e As EventArgs) Handles chkIncludeselection.Click
        If chkIncludeselection.Checked Then
            ' Requesting narrower access revokes the prior worksheet grant even
            ' when Excel cannot return a usable selection.
            chkIncludeDocText.Checked = False
            Try
                Dim owner = ExcelRequestWindow()
                If owner IsNot Nothing AndAlso ThisAddIn.SameExcelWindow(Globals.ThisAddIn.Application.ActiveWindow, owner) Then
                    Dim selected = TryCast(owner.Selection, Microsoft.Office.Interop.Excel.Range)
                    chkIncludeselection.Checked = If(selected Is Nothing,
                        TypeOf owner.ActiveSheet Is Microsoft.Office.Interop.Excel.Worksheet AndAlso Globals.ThisAddIn.Application.ActiveChart IsNot Nothing,
                        selected.Worksheet Is owner.ActiveSheet AndAlso Not IsSelectionEmpty(selected))
                Else
                    chkIncludeselection.Checked = False
                End If
            Catch ex As System.Runtime.InteropServices.COMException
                chkIncludeselection.Checked = False
                System.Diagnostics.Trace.WriteLine("ExcelChat.Scope: " & ex.HResult.ToString("X8"))
            End Try
            If Not chkIncludeselection.Checked Then AppendSystemMessage("Select cells or an embedded chart, then choose Selection again. Worksheet access is off.")
        End If

        My.Settings.IncludeDocument = chkIncludeDocText.Checked
        My.Settings.IncludeSelection = chkIncludeselection.Checked
        My.Settings.Save()
    End Sub

    ''' <summary>
    ''' Determines if selection intersects with meaningful UsedRange content.
    ''' </summary>
    Private Function IsSelectionEmpty(selection As Excel.Range) As Boolean
        Dim ws As Excel.Worksheet = selection.Worksheet
        Dim app As Excel.Application = ws.Application

        ' build the range of all cells that "mean something"
        Dim infoRange As Excel.Range = ws.UsedRange

        ' see if any of those intersect the user’s selection
        Dim intersected As Excel.Range = Nothing
        Try
            intersected = app.Intersect(selection, infoRange)
        Catch ex As System.Exception
            ' should never really happen, but just in case
            Return True
        End Try

        ' if nothing in common, it's empty
        Return (intersected Is Nothing) OrElse (CDbl(intersected.CountLarge) = 0)
    End Function

    ''' <summary>
    ''' Handles inclusion of entire worksheet and warns if large; mutually exclusive with selection.
    ''' </summary>
    Private Sub chkIncludeDocText_Click(sender As Object, e As EventArgs)

        If chkIncludeselection.Checked Then
            chkIncludeselection.Checked = False
        End If
        My.Settings.IncludeDocument = chkIncludeDocText.Checked
        My.Settings.IncludeSelection = chkIncludeselection.Checked
        My.Settings.Save()

    End Sub

    ''' <summary>
    ''' Copies entire chat history to clipboard.
    ''' </summary>
    Private Sub btnCopy_Click(sender As Object, e As EventArgs)
        My.Computer.Clipboard.SetText(_storedChat.ToString())
    End Sub

    ''' <summary>
    ''' Copies last assistant message content to clipboard.
    ''' </summary>
    Private Sub btnCopyLastAnswer_Click(sender As Object, e As EventArgs)
        Dim lastAssistantMsg = _chatHistory.Where(Function(x) x.Role = "assistant").LastOrDefault()
        If lastAssistantMsg.Content IsNot Nothing Then
            My.Computer.Clipboard.SetText(lastAssistantMsg.Content)
        Else
            ExcelChatMessage("No last AI answer available.")
        End If
    End Sub

    ''' <summary>
    ''' Toggles active model between primary and secondary and updates title text.
    ''' </summary>
    Private Sub btnSwitchModel_Click(sender As Object, e As EventArgs)
        _useSecondApi = Not _useSecondApi
        Me.Text = $"Chat (using " & If(_useSecondApi, _context.INI_Model_2, _context.INI_Model) & ")"
        UpdateSwitchModelButtonText()
    End Sub

    ''' <summary>
    ''' Clears chat history (memory + UI + persisted), sends a new welcome message.
    ''' </summary>
    Private Sub btnClear_Click(sender As Object, e As EventArgs)
        If Not ExcelHistoryReady() OrElse Not EnsureSheetChat(True, True) Then Return
        Try
            Dim history As New ExcelSheetHistory(ExcelHistoryDays())
            Dim item = history.Current(_bound)
            If item IsNot Nothing Then history.Items.Remove(item)
            history.Commit()
            _conversation.ReplaceConversationDraft("")
            ResetExcelTranscript()
            Dim result = WelcomeMessage()
        Catch ex As System.Exception
            HistoryFailure(ex, True)
        End Try
    End Sub

    Private Sub ResetExcelTranscript()
        _finding = Nothing
        _findingOwner = Nothing
        _chatHistory.Clear()
        _storedChat.Clear()
        _lastExcelMessageUtc = 0
        _excelTranscriptExpired = False
        _chatRoles.Clear()
        _thinkingOffset = -1
        _storedThinkingOffset = -1
        txtChatHistory.Clear()
        _previousChatPrompt = ""
        _conversation.Mirror(New With {.clear = True}, reset:=True)
        _started = False
        PreceedingNewline = ""
    End Sub

    ''' <summary>
    ''' Handles Escape key to save bounded chat snippet and close form.
    ''' </summary>
    Private Sub frmAIChat_KeyDown(sender As Object, e As KeyEventArgs) Handles Me.KeyDown

        If _conversation IsNot Nothing AndAlso _conversation.Modern Then Return
        If e.KeyCode = Keys.Escape Then

            Try
                RemoveHandler Microsoft.Win32.SystemEvents.DisplaySettingsChanged, AddressOf OnDisplaySettingsChanged
            Catch
            End Try

            SaveExcelTranscript()
            My.Settings.Save()
            Close()
        End If
    End Sub

    ''' <summary>
    ''' Button-driven exit: saves bounded chat snippet then closes.
    ''' </summary>
    Private Sub btnExit_Click(sender As Object, e As EventArgs)

        Try
            RemoveHandler Microsoft.Win32.SystemEvents.DisplaySettingsChanged, AddressOf OnDisplaySettingsChanged
        Catch
        End Try

        SaveExcelTranscript()
        My.Settings.Save()
        Close()
    End Sub

    ''' <summary>
    ''' Persists chat snippet, window bounds, and settings on form closing.
    ''' </summary>
    Private Sub frmAIChat_FormClosing(sender As Object, e As FormClosingEventArgs) Handles Me.FormClosing
        Try
        If Not _chatLifetimeCts.IsCancellationRequested Then _chatLifetimeCts.Cancel()
        Catch ex As System.Exception
            System.Diagnostics.Debug.WriteLine("Form lifetime cancellation failed: " & ex.Message)
        End Try

        Try
            RemoveHandler Microsoft.Win32.SystemEvents.DisplaySettingsChanged, AddressOf OnDisplaySettingsChanged
        Catch
        End Try

        ' Save the chat history before the form closes
        SaveExcelTranscript()

        ' Save the form's location and size to My.Settings
        If Me.WindowState = FormWindowState.Normal Then
            My.Settings.FormLocation = Me.Location
            My.Settings.FormSize = Me.Size
        Else
            ' If the form is minimized or maximized, save the restored bounds
            My.Settings.FormLocation = Me.RestoreBounds.Location
            My.Settings.FormSize = Me.RestoreBounds.Size
        End If
        My.Settings.Save()
    End Sub

    ''' <summary>
    ''' Legacy handler for Ctrl+Enter send (unused).
    ''' </summary>
    Private Sub oldUserInput_KeyDown(sender As Object, e As KeyEventArgs)
        If e.Control AndAlso e.KeyCode = Keys.Enter Then
            btnSend.PerformClick()
            e.Handled = True
        End If
    End Sub

    ''' <summary>
    ''' Handles slash-triggered prompt library insertion for the chat input box.
    ''' </summary>
    Private Sub UserInput_KeyPress(sender As Object, e As KeyPressEventArgs)
        If e.KeyChar <> "/"c Then Return
        If Not _context.INI_PromptLib Then Return

        Dim slashAction As SharedMethods.PromptLibrarySlashAction =
            SharedMethods.HandlePromptLibrarySlash(
                txtUserInput,
                _context.INI_PromptLibPath,
                _context.INI_PromptLibPathLocal,
                _context,
                _previousChatPrompt
            )

        If slashAction <> SharedMethods.PromptLibrarySlashAction.NotTriggered Then
            e.Handled = True
        End If
    End Sub

    ''' <summary>
    ''' Handles Enter to send; Shift+Enter inserts newline; suppresses default Enter behavior when sending.
    ''' </summary>
    Private Sub UserInput_KeyDown(sender As Object, e As KeyEventArgs)
        If e.Modifiers = System.Windows.Forms.Keys.Control AndAlso e.KeyCode = System.Windows.Forms.Keys.Z AndAlso
            txtUserInput.TextLength = 0 AndAlso Not txtUserInput.CanUndo AndAlso btnUndoChat.Enabled Then
            e.SuppressKeyPress = True
            ExcelAction("undoExcel")
        ElseIf e.Control AndAlso e.KeyCode = System.Windows.Forms.Keys.P Then
            e.SuppressKeyPress = True
            ExcelAction("previous")
        ElseIf e.KeyCode = System.Windows.Forms.Keys.Escape Then
            e.SuppressKeyPress = True
            btnExit_Click(btnExit, System.EventArgs.Empty)
        ElseIf e.KeyCode = System.Windows.Forms.Keys.Enter Then
            If e.Shift Then
                ' Allow Shift+Enter to insert a new line (default behavior)
                Return
            Else
                ' Enter alone sends the message
                e.SuppressKeyPress = True
                btnSend.PerformClick()
                e.Handled = True
            End If
        End If
    End Sub

    ''' <summary>
    ''' Builds bounded conversation context string prefixed with role identifiers.
    ''' </summary>
    Private Function BuildConversationString(history As List(Of (Role As String, Content As String))) As String
        Dim sb As New StringBuilder()
        Dim totalLength As Integer = 0
        Dim maxLength As Integer = _context.INI_ChatCap

        ' Iterate through the history in reverse order (most recent messages first)
        For Each msg In history.AsEnumerable().Reverse()
            Dim message As String
            If msg.Role = "user" Then
                message = $"User: {msg.Content}{Environment.NewLine}"
            Else
                message = $"{AN5}: {msg.Content}{Environment.NewLine}"
            End If

            ' Check if adding this message will exceed the limit
            If totalLength + message.Length > maxLength Then
                ' If so, truncate the message to fit within the limit
                Dim remainingLength As Integer = maxLength - totalLength
                If remainingLength > 0 Then
                    sb.Insert(0, message.Substring(0, remainingLength))
                End If
                Exit For
            Else
                ' Otherwise, append the full message
                sb.Insert(0, message)
                totalLength += message.Length
            End If
        Next

        Return sb.ToString()
    End Function

    ''' <summary>
    ''' Paint handler (unused placeholder) for checkbox panel.
    ''' </summary>
    Private Sub pnlCheckboxes_Paint(sender As Object, e As PaintEventArgs)
    End Sub

    ''' <summary>Represents one parsed embedded command.</summary>
    Public Class ParsedCommand
        Public Property Command As String
        Public Property Argument1 As String
        Public Property Argument2 As String
    End Class

    ''' <summary>
    ''' Parses embedded commands of format [#command: @@argument1@@ §§argument2§§ #] into a list.
    ''' </summary>
    Private Function ParseCommands(input As String) As List(Of ParsedCommand)
        Dim results As New List(Of ParsedCommand)

        Try
            Dim pattern As String = "\[#(?<cmd>[^:]+):\s*@@(?<arg1>[^@]+)@@\s*(?:§§(?<arg2>[^§]*)§§)?\s*#\]"
            Dim regex As New Regex(pattern)

            For Each m As Match In regex.Matches(input)
                Dim pc As New ParsedCommand()

                pc.Command = m.Groups("cmd").Value.Trim()
                pc.Argument1 = m.Groups("arg1").Value.Trim()

                ' If arg2 wasn't found, it might be blank
                If m.Groups("arg2") IsNot Nothing Then
                    pc.Argument2 = m.Groups("arg2").Value.Trim().Replace("\r\n", vbCrLf).Replace("\n", vbCrLf).Replace("\r", vbCrLf)
                End If

                If String.IsNullOrEmpty(pc.Argument2) Then
                    pc.Argument2 = ""
                Else
                    pc.Argument1 = pc.Argument1.Replace("\r\n", ".*").Replace("\n", ".*").Replace("\r", ".*")
                    pc.Argument1 = pc.Argument1.Replace(vbCrLf, ".*").Replace(vbCr, ".*").Replace(vbLf, ".*")
                End If

                If Not results.Any(Function(x) x.Command = pc.Command AndAlso x.Argument1 = pc.Argument1 AndAlso x.Argument2 = pc.Argument2) Then
                    results.Add(pc)
                End If
            Next

        Catch ex As System.Exception
            ExcelChatMessage("Error in ParseCommands: " & ex.Message)
        End Try

        Return results
    End Function

    ''' <summary>
    ''' Removes embedded command blocks and collapses excessive line breaks.
    ''' </summary>
    Public Function RemoveCommands(input As String) As String
        Dim output As String = input
        Try
            Dim commandPattern As String = "\s*[\r\n]*\s*\[#[^:]+:\s*@@[^@]+@@\s*(?:§§[^§]*§§)?\s*#\]\s*[\r\n]*\s*"
            Dim regex As New Regex(commandPattern)
            output = regex.Replace(input, "")

            Dim whitespacePattern As String = "[\r\n]{3,}"
            Dim collapseRegex As New Regex(whitespacePattern)
            output = collapseRegex.Replace(output, Environment.NewLine)

        Catch ex As System.Exception
            ExcelChatMessage("Error in RemoveCommands: " & ex.Message)
        End Try

        Return output
    End Function

    ''' <summary>Holds concatenated commands (unused placeholder).</summary>
    Private CommandsList As String = ""

    Public Sub ExecuteAnyCommands(commands As System.String)
        If Not chkPermitCommands.Checked OrElse Not My.Settings.DoCommands OrElse ChatLifetimeEnded Then Return
        Try
            Dim sheet = TryCast(Globals.ThisAddIn.Application.ActiveSheet, Microsoft.Office.Interop.Excel.Worksheet)
            If sheet Is Nothing Then Throw New System.InvalidOperationException("No worksheet available.")
            Dim plan = ThisAddIn.ChatActions.Decode(Globals.ThisAddIn, commands)
            If plan.HasChanges Then ApplyChatResponse(plan, sheet)
        Catch ex As System.Exception
            AppendSystemError(ex.Message)
        End Try
    End Sub

    Private Sub ApplyChatResponse(plan As ThisAddIn.ChatActions, sheet As Microsoft.Office.Interop.Excel.Worksheet,
                                  Optional current As System.Func(Of System.Boolean) = Nothing,
                                  Optional scope As ThisAddIn.SheetObjects = Nothing)
        Dim wasTop As System.Boolean = Me.TopMost
        Try
            Me.TopMost = False
            Dim allowed As System.Func(Of System.Boolean) =
                Function() Not ChatLifetimeEnded AndAlso chkPermitCommands.Checked AndAlso My.Settings.DoCommands AndAlso
                    (current Is Nothing OrElse current.Invoke())
            Dim receipt = plan.Execute(Globals.ThisAddIn, sheet, allowed, scope:=scope, useCellPermissions:=True)
            AppendSystemMessage(receipt, isFailure:=plan.SkippedCells > 0)
        Catch ex As System.OperationCanceledException
            AppendSystemMessage(ex.Message)
        Catch ex As System.Exception
            AppendSystemError("Excel stopped the operation. " & ex.Message)
        Finally
            Me.TopMost = wasTop
        End Try
    End Sub

    ' ---------------------- LOAD CONTEXT AND FILE HANDLING ----------------------

    ''' <summary>
    ''' Represents a single loaded context document (its file name and extracted text).
    ''' </summary>
    Private Structure ContextDocument
        Public ReadOnly FileName As String
        Public ReadOnly Content As String
        Public ReadOnly SourcePath As String

        Public Sub New(
            fileName As String,
            content As String,
            Optional sourcePath As String = Nothing)

            Me.FileName = fileName
            Me.Content = content
            Me.SourcePath = sourcePath
        End Sub
    End Structure

    ' ChatContextPath is retained as the single My.Settings field for source metadata.
    ' New values are stored as a compact, versioned manifest. A value without this
    ' header is treated as the legacy single file/folder path.
    Private Const ContextSourceManifestHeader As String = "RICTX1"

    Private Function EncodeContextManifestValue(value As String) As String
        If value Is Nothing Then value = ""
        Return System.Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(value))
    End Function

    Private Function DecodeContextManifestValue(value As String) As String
        If String.IsNullOrWhiteSpace(value) Then Return ""

        Try
            Return System.Text.Encoding.UTF8.GetString(System.Convert.FromBase64String(value))
        Catch ex As System.Exception
            Return ""
        End Try
    End Function

    Private Sub ReadContextSourceManifest(
        ByRef documentPaths As System.Collections.Generic.List(Of String),
        ByRef indexPath As String,
        ByRef legacyPath As String)

        documentPaths = New System.Collections.Generic.List(Of String)()
        indexPath = ""
        legacyPath = ""

        Dim raw As String = ""

        Try
            raw = My.Settings.ChatContextPath
        Catch
            Return
        End Try

        If String.IsNullOrWhiteSpace(raw) Then Return

        Dim normalized As String =
            raw.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf)

        If normalized = ContextSourceManifestHeader OrElse
           normalized.StartsWith(ContextSourceManifestHeader & vbLf, System.StringComparison.Ordinal) Then

            Dim lines As String() =
                normalized.Split(
                    New String() {vbLf},
                    System.StringSplitOptions.RemoveEmptyEntries)

            For i As Integer = 1 To lines.Length - 1
                Dim line As String = lines(i)
                Dim separatorIndex As Integer = line.IndexOf("|"c)

                If separatorIndex <= 0 OrElse separatorIndex >= line.Length - 1 Then
                    Continue For
                End If

                Dim recordType As String = line.Substring(0, separatorIndex)
                Dim decodedPath As String =
                    DecodeContextManifestValue(line.Substring(separatorIndex + 1))

                If String.IsNullOrWhiteSpace(decodedPath) Then Continue For

                If String.Equals(recordType, "D", System.StringComparison.Ordinal) Then
                    documentPaths.Add(decodedPath)
                ElseIf String.Equals(recordType, "I", System.StringComparison.Ordinal) Then
                    indexPath = decodedPath
                End If
            Next

            Return
        End If

        ' Backward compatibility: older builds stored one raw path directly.
        legacyPath = raw
    End Sub

    Private Sub ApplySavedSourcePathsToLoadedDocuments(
        documentPaths As System.Collections.Generic.List(Of String),
        legacyPath As String)

        If _loadedContextDocuments Is Nothing OrElse
           _loadedContextDocuments.Count = 0 Then
            Return
        End If

        If documentPaths IsNot Nothing AndAlso
           documentPaths.Count = _loadedContextDocuments.Count Then

            For i As Integer = 0 To _loadedContextDocuments.Count - 1
                Dim oldDocument As ContextDocument = _loadedContextDocuments(i)

                _loadedContextDocuments(i) =
                    New ContextDocument(
                        oldDocument.FileName,
                        oldDocument.Content,
                        documentPaths(i))
            Next

            Return
        End If

        ' Migrate an old single-file ChatContextPath where possible.
        If Not String.IsNullOrWhiteSpace(legacyPath) AndAlso
           System.IO.File.Exists(legacyPath) AndAlso
           _loadedContextDocuments.Count = 1 Then

            Dim oldDocument As ContextDocument = _loadedContextDocuments(0)

            _loadedContextDocuments(0) =
                New ContextDocument(
                    oldDocument.FileName,
                    oldDocument.Content,
                    legacyPath)

            Return
        End If

        ' Migrate an old directory ChatContextPath by matching the stored file names.
        If Not String.IsNullOrWhiteSpace(legacyPath) AndAlso
           System.IO.Directory.Exists(legacyPath) Then

            For i As Integer = 0 To _loadedContextDocuments.Count - 1
                Dim oldDocument As ContextDocument = _loadedContextDocuments(i)
                Dim candidate As String =
                    System.IO.Path.Combine(legacyPath, oldDocument.FileName)

                If System.IO.File.Exists(candidate) Then
                    _loadedContextDocuments(i) =
                        New ContextDocument(
                            oldDocument.FileName,
                            oldDocument.Content,
                            candidate)
                End If
            Next
        End If
    End Sub

    Private Sub SaveContextSourceManifest()
        Dim lines As New System.Collections.Generic.List(Of String) From {
            ContextSourceManifestHeader
        }

        For Each doc As ContextDocument In _loadedContextDocuments
            If Not String.IsNullOrWhiteSpace(doc.SourcePath) Then
                lines.Add(
                    "D|" &
                    EncodeContextManifestValue(doc.SourcePath))
            End If
        Next

        Try
            My.Settings.ChatContextPath =
                String.Join(vbLf, lines.ToArray())
            My.Settings.Save()
        Catch
        End Try
    End Sub

    Private Sub ClearContextSourceManifest()
        Try
            My.Settings.ChatContextPath = ""
            My.Settings.Save()
        Catch
        End Try
    End Sub

    Private Async Function RestoreLoadedDocumentsFromSourcePathsAsync(
        documentPaths As System.Collections.Generic.List(Of String)
    ) As System.Threading.Tasks.Task(Of Integer)

        If documentPaths Is Nothing OrElse documentPaths.Count = 0 Then
            Return 0
        End If

        Dim restoredDocuments As New System.Collections.Generic.List(Of ContextDocument)

        For Each sourcePath As String In documentPaths
            If System.String.IsNullOrWhiteSpace(sourcePath) Then Continue For
            Dim result = Await LoadSingleContextFileAsync(sourcePath, False)
            If ChatLifetimeEnded Then Return 0
            Dim failure = result.ContextFailure()
            If failure IsNot Nothing Then
                AppendSystemError(System.IO.Path.GetFileName(sourcePath) & " — " & failure)
                Continue For
            End If
            If result.ImportWarning().Length > 0 Then AppendSystemError(System.IO.Path.GetFileName(sourcePath) & " — " & result.ImportWarning())

            restoredDocuments.Add(
                New ContextDocument(
                    System.IO.Path.GetFileName(sourcePath),
                    result.Content,
                    sourcePath))
        Next

        If restoredDocuments.Count = 0 Then Return 0

        _loadedContextDocuments = restoredDocuments
        RebuildLoadedContextContent()
        _loadedContextPath = "(Saved Context Sources)"
        _cachedLoadedContextPath = _loadedContextPath

        Return restoredDocuments.Count
    End Function

    ''' <summary>
    ''' Rebuilds the combined loaded-context string from the individual documents,
    ''' always wrapping each in a numbered &lt;documentN name="…"&gt; tag.
    ''' </summary>
    Private Sub RebuildLoadedContextContent()
        If _loadedContextDocuments Is Nothing OrElse _loadedContextDocuments.Count = 0 Then
            _loadedContextContent = Nothing
            _cachedLoadedContextContent = Nothing
            Return
        End If

        Dim sb As New System.Text.StringBuilder()
        Dim counter As Integer = 0

        For Each doc As ContextDocument In _loadedContextDocuments
            counter += 1
            sb.Append($"<document{counter} name=""{doc.FileName}"">")
            sb.Append(doc.Content)
            sb.Append($"</document{counter}>")
        Next

        _loadedContextContent = sb.ToString()
        _cachedLoadedContextContent = _loadedContextContent
    End Sub

    ''' <summary>
    ''' Populates _loadedContextDocuments by parsing numbered document tags from
    ''' _loadedContextContent. Legacy untagged persisted content is treated as one document.
    ''' </summary>
    Private Sub ParseLoadedContextDocuments()
        _loadedContextDocuments.Clear()

        If String.IsNullOrWhiteSpace(_loadedContextContent) Then Return

        Dim matches As System.Text.RegularExpressions.MatchCollection =
            System.Text.RegularExpressions.Regex.Matches(
                _loadedContextContent,
                "<document(\d+) name=""(?<name>[^""]*)"">(?<body>[\s\S]*?)</document\1>")

        If matches.Count = 0 Then
            ' Backward compatibility with the previous Excel implementation, which did not
            ' wrap a single loaded file in a document tag.
            _loadedContextDocuments.Add(New ContextDocument("(Loaded Context)", _loadedContextContent))
            RebuildLoadedContextContent()
            Return
        End If

        For Each m As System.Text.RegularExpressions.Match In matches
            _loadedContextDocuments.Add(
                New ContextDocument(m.Groups("name").Value, m.Groups("body").Value))
        Next
    End Sub

    Private Sub AppendSystemError(message As System.String)
        AppendSystemMessage(message, isFailure:=True)
    End Sub

    Private Sub AppendSystemMessage(message As System.String, Optional isFailure As System.Boolean = False)
        Dim prefix As String = If(String.IsNullOrWhiteSpace(txtChatHistory.Text), "", Environment.NewLine)
        Dim role As System.String = If(isFailure, "error", "system")
        AppendToChatHistory(prefix & "[System] " & message & Environment.NewLine, role, prefix.Length)
        _conversation.AppendMessage(role, message)
    End Sub

    ''' <summary>
    ''' Gets the Red Ink storage directory in the user's application data folder
    ''' (same location convention used by DiscussInky).
    ''' </summary>
    Private Function GetRedInkStorageDirectoryPath() As String
        Dim storageDir As String =
            System.IO.Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "redink")

        Try
            If Not System.IO.Directory.Exists(storageDir) Then
                System.IO.Directory.CreateDirectory(storageDir)
            End If
        Catch
        End Try

        Return storageDir
    End Function

    Private Function GetPersistedContextFilePath() As String
        Return System.IO.Path.Combine(GetRedInkStorageDirectoryPath(), PersistedContextFileName)
    End Function

    Private Function GetContextDragDropFilter() As String
        If ThisAddIn.INI_AllowLegacyDocFiles Then
            Return "Supported Context Files|*.txt;*.rtf;*.doc;*.docx;*.xlsx;*.pdf;*.pptx;*.ini;*.csv;*.log;*.json;*.xml;*.html;*.htm;*.md;*.vb;*.cs;*.js;*.ts;*.py;*.java;*.cpp;*.c;*.h;*.sql;*.yaml;*.yml|All Files (*.*)|*.*"
        End If

        Return "Supported Context Files|*.txt;*.rtf;*.docx;*.xlsx;*.pdf;*.pptx;*.ini;*.csv;*.log;*.json;*.xml;*.html;*.htm;*.md;*.vb;*.cs;*.js;*.ts;*.py;*.java;*.cpp;*.c;*.h;*.sql;*.yaml;*.yml|All Files (*.*)|*.*"
    End Function

    Private Sub UpdatePersistContextTooltip()
        If chkPersistContext.Checked Then
            _toolTip.SetToolTip(
                chkPersistContext,
                "Currently stored in: " & GetPersistedContextFilePath())
        Else
            _toolTip.SetToolTip(chkPersistContext, "")
        End If
    End Sub

    Private Sub DeletePersistedContextFile(showMessage As Boolean)
        Try
            Dim persistPath As String = GetPersistedContextFilePath()

            If System.IO.File.Exists(persistPath) Then
                System.IO.File.Delete(persistPath)

                If showMessage Then
                    AppendSystemMessage("Persisted context file deleted.")
                End If
            End If
        Catch ex As System.Exception
            If showMessage Then
                AppendSystemError($"Failed to delete persisted context: {ex.Message}")
            End If
        End Try
    End Sub

    Private Sub PersistLoadedContextToTempFile()
        If String.IsNullOrWhiteSpace(_loadedContextContent) Then Return

        System.IO.File.WriteAllText(
            GetPersistedContextFilePath(),
            _loadedContextContent,
            System.Text.Encoding.UTF8)
    End Sub

    Private Function LoadedTextLength() As System.Int64
        Dim total As System.Int64 = 0
        For Each document As ContextDocument In _loadedContextDocuments
            total += If(document.Content, System.String.Empty).Length
        Next
        Return total
    End Function

    Private Async Function LoadSingleContextFileAsync(filePath As System.String, askUser As System.Boolean) As System.Threading.Tasks.Task(Of Global.SharedLibrary.SharedLibrary.SharedMethods.FileReadResult)
        If System.String.IsNullOrWhiteSpace(filePath) OrElse Not System.IO.File.Exists(filePath) Then
            Return New Global.SharedLibrary.SharedLibrary.SharedMethods.FileReadResult With {.ReadError = "The source file is unavailable."}
        End If
        Dim reading As System.Threading.Tasks.Task(Of Global.SharedLibrary.SharedLibrary.SharedMethods.FileReadResult)
        Using ownerScope As System.IDisposable = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(_conversation.DialogOwner)
            reading = Globals.ThisAddIn.GetFileContentEx(filePath, True, False, askUser)
        End Using
        Return Await reading
    End Function

    Private Async Function LoadContextFromPathAsync(
        selectedPath As String,
        interactive As Boolean
    ) As System.Threading.Tasks.Task(Of (Documents As List(Of ContextDocument), DisplayPath As String, LoadedCount As Integer, Summary As String))

        Dim isFile As Boolean = System.IO.File.Exists(selectedPath)
        Dim isDirectory As Boolean = System.IO.Directory.Exists(selectedPath)

        If Not isFile AndAlso Not isDirectory Then
            Return (New List(Of ContextDocument), "", 0, "Selected path does not exist.")
        End If

        Dim filesToProcess As New List(Of String)
        Dim failedFiles As New List(Of String)
        Dim loadedFiles As New List(Of Tuple(Of String, Integer))
        Dim importWarnings As New System.Collections.Generic.List(Of System.String)()
        Dim ignoredCount As Integer = 0

        If isFile Then
            Dim ext As String = System.IO.Path.GetExtension(selectedPath).ToLowerInvariant()

            If Array.IndexOf(SupportedContextExtensions, ext) < 0 Then
                Return (New List(Of ContextDocument), "", 0, $"The selected file type '{ext}' is not supported for loaded context.")
            End If

            filesToProcess.Add(selectedPath)
        Else
            Dim allFiles As String() = System.IO.Directory.GetFiles(selectedPath, "*.*", System.IO.SearchOption.TopDirectoryOnly)

            For Each f As String In allFiles
                Dim ext As String = System.IO.Path.GetExtension(f).ToLowerInvariant()

                If Array.IndexOf(SupportedContextExtensions, ext) >= 0 Then
                    filesToProcess.Add(f)
                Else
                    ignoredCount += 1
                End If
            Next

            If filesToProcess.Count > 50 Then
                If interactive Then
                    Dim truncateAnswer As Integer = ExcelChatConfirmation(
                        $"The directory contains {filesToProcess.Count} supported files, but the maximum is 50." & vbCrLf & vbCrLf &
                        "Only the first 50 files will be loaded. Continue?",
                        "Yes, continue",
                        "No, abort")

                    If truncateAnswer <> 1 Then
                        Return (New List(Of ContextDocument), "", 0, "")
                    End If
                End If

                filesToProcess = filesToProcess.GetRange(0, 50)
            ElseIf interactive AndAlso filesToProcess.Count > 10 Then
                Dim confirmAnswer As Integer = ExcelChatConfirmation(
                    $"The directory contains {filesToProcess.Count} files to load. Continue?",
                    "Yes, continue",
                    "No, abort")

                If confirmAnswer <> 1 Then
                    Return (New List(Of ContextDocument), "", 0, "")
                End If
            End If

            If filesToProcess.Count = 0 Then
                Return (New List(Of ContextDocument), "", 0, $"No supported files found in directory '{selectedPath}'.")
            End If
        End If

        Dim documents As New List(Of ContextDocument)

        For Each filePath As String In filesToProcess
            Dim result = Await LoadSingleContextFileAsync(filePath, interactive)
            If ChatLifetimeEnded Then Return (New System.Collections.Generic.List(Of ContextDocument)(), "", 0, "")
            Dim failure = result.ContextFailure()
            If failure IsNot Nothing Then
                failedFiles.Add(System.IO.Path.GetFileName(filePath) & " — " & failure)
                Continue For
            End If
            Dim warning = result.ImportWarning()
            If warning <> "" Then importWarnings.Add(System.IO.Path.GetFileName(filePath) & " — " & warning)
            Dim content As System.String = result.Content
            loadedFiles.Add(Tuple.Create(filePath, content.Length))
            documents.Add(New ContextDocument(System.IO.Path.GetFileName(filePath), content, filePath))
        Next

        Dim summary As New System.Text.StringBuilder()

        If failedFiles.Count > 0 Then
            summary.AppendLine($"Could not import {failedFiles.Count} file(s)")
            For Each failure As System.String In failedFiles
                summary.AppendLine("  • " & failure)
                If Not interactive Then AppendSystemError(failure)
            Next
            summary.AppendLine()
        End If
        If importWarnings.Count > 0 Then
            summary.AppendLine("Check incomplete text")
            For Each warning As System.String In importWarnings
                summary.AppendLine("  • " & warning)
                If Not interactive Then AppendSystemError(warning)
            Next
            summary.AppendLine()
        End If
        If loadedFiles.Count > 0 Then
            summary.AppendLine($"Read {loadedFiles.Count} file(s) from disk. Save any pending edits before importing.")
            Dim totalChars As System.Int64 = 0
            For Each item As System.Tuple(Of System.String, System.Int32) In loadedFiles
                summary.AppendLine($"  • {System.IO.Path.GetFileName(item.Item1)} ({item.Item2:N0} characters)")
                totalChars += item.Item2
            Next
            summary.AppendLine($"  Total: {totalChars:N0} characters")
            summary.AppendLine()
        End If

        If ignoredCount > 0 Then
            summary.AppendLine($"Ignored unsupported files: {ignoredCount}")
            summary.AppendLine()
        End If

        Return (
            documents,
            If(isFile, selectedPath, selectedPath & " (directory)"),
            loadedFiles.Count,
            summary.ToString().TrimEnd())
    End Function

    Private Async Function RestoreLoadedContextAsync() As System.Threading.Tasks.Task
        Dim savedDocumentPaths As System.Collections.Generic.List(Of String) = Nothing
        Dim unusedIndexPath As String = ""
        Dim legacyPath As String = ""

        ReadContextSourceManifest(
            savedDocumentPaths,
            unusedIndexPath,
            legacyPath)

        If Not String.IsNullOrWhiteSpace(_cachedLoadedContextContent) AndAlso
           Not String.IsNullOrWhiteSpace(_cachedLoadedContextPath) Then

            _loadedContextContent = _cachedLoadedContextContent
            _loadedContextPath = _cachedLoadedContextPath

            ParseLoadedContextDocuments()
            ApplySavedSourcePathsToLoadedDocuments(
                savedDocumentPaths,
                legacyPath)

            SaveContextSourceManifest()
            AppendSystemMessage("Context restored from cache.")
            Return
        End If

        If chkPersistContext.Checked Then
            Dim persistPath As String = GetPersistedContextFilePath()

            If System.IO.File.Exists(persistPath) Then
                Try
                    _loadedContextContent =
                        System.IO.File.ReadAllText(
                            persistPath,
                            System.Text.Encoding.UTF8)

                    _loadedContextPath = "(Persisted Context)"
                    _cachedLoadedContextContent = _loadedContextContent
                    _cachedLoadedContextPath = _loadedContextPath

                    ParseLoadedContextDocuments()
                    ApplySavedSourcePathsToLoadedDocuments(
                        savedDocumentPaths,
                        legacyPath)

                    SaveContextSourceManifest()

                    AppendSystemMessage(
                        $"Context restored from persisted storage ({LoadedTextLength():N0} characters).")
                    Return
                Catch ex As System.Exception
                    AppendSystemError(
                        $"Failed to restore persisted context: {ex.Message}")
                End Try
            End If
        End If

        ' With no persisted content, reconstruct the current context from every saved source file.
        If savedDocumentPaths IsNot Nothing AndAlso
           savedDocumentPaths.Count > 0 Then

            Dim restoredCount As Integer =
                Await RestoreLoadedDocumentsFromSourcePathsAsync(
                    savedDocumentPaths)
            If ChatLifetimeEnded Then Return

            If restoredCount > 0 Then
                If restoredCount = savedDocumentPaths.Count Then SaveContextSourceManifest()

                If chkPersistContext.Checked AndAlso restoredCount = savedDocumentPaths.Count Then
                    Try
                        PersistLoadedContextToTempFile()
                    Catch
                    End Try
                End If

                AppendSystemMessage(
                    $"Context restored from saved source list ({restoredCount} document(s)).")
                Return
            End If
        End If

        ' Backward compatibility with the old one-path setting.
        If String.IsNullOrWhiteSpace(legacyPath) Then Return

        If Not System.IO.File.Exists(legacyPath) AndAlso
           Not System.IO.Directory.Exists(legacyPath) Then

            AppendSystemError("Cannot restore context. Check access to " & System.IO.Path.GetFileName(legacyPath) & ".")
            Return
        End If

        Dim restored =
            Await LoadContextFromPathAsync(
                legacyPath,
                False)

        If restored.Documents Is Nothing OrElse
           restored.Documents.Count = 0 Then
            Return
        End If

        _loadedContextDocuments = restored.Documents
        RebuildLoadedContextContent()
        _loadedContextPath = restored.DisplayPath
        _cachedLoadedContextPath = _loadedContextPath

        ' Migrates the old raw ChatContextPath value to the new manifest format.
        SaveContextSourceManifest()

        If chkPersistContext.Checked Then
            Try
                PersistLoadedContextToTempFile()
            Catch
            End Try
        End If

        AppendSystemMessage(
            $"Context restored from legacy saved path: {System.IO.Path.GetFileName(legacyPath)}.")
    End Function

    Private Async Sub btnLoadContext_Click(sender As Object, e As EventArgs)
        If ChatLifetimeEnded OrElse Not btnLoadContext.Enabled OrElse Not btnSend.Enabled Then Return
        Try
            btnLoadContext.Enabled = False
            _conversation.SetBusy(True)
            If _loadedContextDocuments IsNot Nothing AndAlso _loadedContextDocuments.Count > 0 Then
                Await ManageLoadedContextAsync()
            Else
                Await PromptForLoadedContextAsync()
            End If
        Catch ex As System.Exception
            If Not ChatLifetimeEnded Then AppendSystemError("Could not load context. " & ex.Message)
        Finally
            If Not ChatLifetimeEnded Then
                btnLoadContext.Enabled = True
                _conversation.SetBusy(False)
            End If
        End Try
    End Sub

    ''' <summary>
    ''' Presents a management dialog for loaded context, allowing the user to add more
    ''' documents, remove one document, or remove all loaded documents.
    ''' </summary>
    Private Async Function ManageLoadedContextAsync() As System.Threading.Tasks.Task
        Const ActionAdd As Integer = -1
        Const ActionRemoveAll As Integer = -2

        Dim items As New List(Of SharedMethods.SelectionItem)
        items.Add(New SharedMethods.SelectionItem("Add document(s) …", ActionAdd))

        For i As Integer = 0 To _loadedContextDocuments.Count - 1
            items.Add(New SharedMethods.SelectionItem(
                $"Remove {i + 1} - {_loadedContextDocuments(i).FileName}", i + 1))
        Next

        If _loadedContextDocuments.Count > 1 Then
            items.Add(New SharedMethods.SelectionItem("Remove all documents", ActionRemoveAll))
        End If

        Dim wasTopMost As Boolean = Me.TopMost
        Dim choice As Integer

        Try
            Me.TopMost = False
            choice = SharedMethods.SelectValue(
                items,
                ActionAdd,
                "Choose what to do with the loaded context:",
                "Manage Context",
                _conversation.DialogOwner,
                "Close",
                0)
        Finally
            Me.TopMost = wasTopMost
        End Try

        Select Case choice
            Case 0
                Return
            Case ActionAdd
                Await PromptForLoadedContextAsync(appendMode:=True)
            Case ActionRemoveAll
                RemoveLoadedContext()
            Case Else
                Dim docIndex As Integer = choice - 1
                If docIndex >= 0 AndAlso docIndex < _loadedContextDocuments.Count Then
                    RemoveContextDocument(docIndex)
                End If
        End Select
    End Function

    ''' <summary>
    ''' Removes one document, rebuilds the combined content, and synchronizes persistence.
    ''' </summary>
    Private Sub RemoveContextDocument(index As Integer)
        If index < 0 OrElse index >= _loadedContextDocuments.Count Then Return

        Dim removedName As String = _loadedContextDocuments(index).FileName
        _loadedContextDocuments.RemoveAt(index)

        If _loadedContextDocuments.Count = 0 Then
            RemoveLoadedContext()
            Return
        End If

        RebuildLoadedContextContent()
        SaveContextSourceManifest()

        If chkPersistContext.Checked Then
            Try
                PersistLoadedContextToTempFile()
            Catch ex As System.Exception
                AppendSystemError($"Failed to update persisted context: {ex.Message}")
            End Try
        End If

        AppendSystemMessage($"Removed document '{removedName}' from context. {_loadedContextDocuments.Count} document(s) remain.")
        UpdateLoadContextButtonText()
    End Sub

    Private Sub UpdateLoadContextButtonText()
        btnLoadContext.Text =
            If(_loadedContextDocuments Is Nothing OrElse _loadedContextDocuments.Count = 0,
               "Load Context",
               "Manage Context")
    End Sub

    Private Sub ResetExcelContext()
        _loadedContextContent = Nothing
        _loadedContextPath = Nothing
        _cachedLoadedContextContent = Nothing
        _cachedLoadedContextPath = Nothing
        _loadedContextDocuments.Clear()
    End Sub

    Private Sub RemoveLoadedContext()
        ResetExcelContext()
        DeletePersistedContextFile(False)

        ClearContextSourceManifest()

        AppendSystemMessage("Loaded context removed.")
        UpdateLoadContextButtonText()
    End Sub

    Private Async Function PromptForLoadedContextAsync(Optional appendMode As Boolean = False) As System.Threading.Tasks.Task
        Try
            Globals.ThisAddIn.DragDropFormLabel = "... a file or folder you want to use as external context, or click Browse"
            Globals.ThisAddIn.DragDropFormFilter = GetContextDragDropFilter()

            Dim selectedPath As String = ""

            Using frm As New DragDropForm(DragDropMode.FileOrDirectory)
                Dim owner As System.Windows.Forms.IWin32Window = _conversation.DialogOwner
                If If(owner Is Nothing, frm.ShowDialog(), frm.ShowDialog(owner)) = System.Windows.Forms.DialogResult.OK Then
                    selectedPath = frm.SelectedFilePath
                End If
            End Using

            Globals.ThisAddIn.DragDropFormLabel = ""
            Globals.ThisAddIn.DragDropFormFilter = ""

            If String.IsNullOrWhiteSpace(selectedPath) Then Return

            Dim loaded = Await LoadContextFromPathAsync(selectedPath, True)
            If ChatLifetimeEnded Then Return
            Dim hasLoadedDocuments As Boolean = loaded.Documents IsNot Nothing AndAlso loaded.Documents.Count > 0

            If Not hasLoadedDocuments Then
                If Not System.String.IsNullOrWhiteSpace(loaded.Summary) Then
                    AppendSystemError(loaded.Summary)
                    ExcelChatMessage(loaded.Summary)
                End If
                Return
            End If

            If Not String.IsNullOrWhiteSpace(loaded.Summary) Then
                Dim proceedAnswer As Integer = ExcelChatConfirmation(
                    loaded.Summary & vbCrLf & vbCrLf & "Do you want to use this context?",
                    "Yes, proceed",
                    "No, retry")

                If proceedAnswer <> 1 Then
                    Await PromptForLoadedContextAsync(appendMode)
                    Return
                End If
            End If

            If Not appendMode Then
                _loadedContextDocuments.Clear()
            End If

            _loadedContextDocuments.AddRange(loaded.Documents)
            RebuildLoadedContextContent()
            _loadedContextPath = loaded.DisplayPath
            _cachedLoadedContextPath = _loadedContextPath

            If chkPersistContext.Checked Then
                Try
                    PersistLoadedContextToTempFile()
                    AppendSystemMessage($"Context loaded and persisted ({LoadedTextLength():N0} characters from {_loadedContextDocuments.Count} file(s)).")
                Catch ex As System.Exception
                    AppendSystemError($"Context loaded ({LoadedTextLength():N0} characters) but failed to persist: {ex.Message}")
                End Try
            Else
                AppendSystemMessage($"Context loaded: {_loadedContextDocuments.Count} file(s), {LoadedTextLength():N0} characters total.")
            End If

            SaveContextSourceManifest()

        Catch ex As System.Exception
            AppendSystemError($"Error loading context: {ex.Message}")
        Finally
            Globals.ThisAddIn.DragDropFormLabel = ""
            Globals.ThisAddIn.DragDropFormFilter = ""
            UpdateLoadContextButtonText()
        End Try
    End Function

    Private Sub chkPersistContext_CheckedChanged(sender As Object, e As EventArgs)
        If _isUpdatingPersistContextCheckbox Then Return

        Try
            Dim persistPath As String = GetPersistedContextFilePath()

            If chkPersistContext.Checked Then
                RebuildLoadedContextContent()

                If Not String.IsNullOrWhiteSpace(_cachedLoadedContextContent) Then
                    System.IO.File.WriteAllText(
                        persistPath,
                        _cachedLoadedContextContent,
                        System.Text.Encoding.UTF8)

                    AppendSystemMessage($"Context persisted to temporary storage ({LoadedTextLength():N0} characters).")
                Else
                    AppendSystemError("No context loaded to persist. Load context first, then check this box.")
                End If
            Else
                If System.IO.File.Exists(persistPath) Then
                    Dim answer As Integer = ExcelChatConfirmation(
                        "Do you want to delete the persisted context file? This cannot be undone if you quit Excel.",
                        "Yes, delete",
                        "No, keep it")

                    If answer = 1 Then
                        DeletePersistedContextFile(True)
                    Else
                        _isUpdatingPersistContextCheckbox = True
                        chkPersistContext.Checked = True
                        _isUpdatingPersistContextCheckbox = False
                        Return
                    End If
                End If
            End If

            My.Settings.ChatPersistContext = chkPersistContext.Checked
            My.Settings.Save()
            UpdatePersistContextTooltip()

        Catch ex As System.Exception
            AppendSystemError($"Error handling persist context setting: {ex.Message}")
        End Try
    End Sub


End Class
