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
' - State Persistence: Uses My.Settings to store last chat history snippet (bounded by
'   INI_ChatCap), window size/location, and user option selections.
' - Conversation Handling: Maintains an in‑memory List of (Role, Content) tuples for
'   current session; previous persisted chat appended once when sending first message.
' - Prompt Construction: Builds a system prompt from SharedContext plus optional worksheet
'   (entire UsedRange) or selection data. Additional worksheets may be injected via a trigger.
' - Worksheet Access: Uses Microsoft.Office.Interop.Excel to read ActiveWorkbook / ActiveSheet,
'   UsedRange, and current Selection; verifies availability before including content.
' - Command Execution: Parses embedded command blocks in LLM responses and applies resulting
'   instructions to Excel via Globals.ThisAddIn.ApplyLLMInstructions; supports undo state tracking.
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

    ''' <summary>Brings the specified window handle to the foreground via user32.dll.</summary>
    <DllImport("user32.dll")>
    Private Shared Function SetForegroundWindow(hWnd As IntPtr) As Boolean
    End Function

    ''' <summary>Application name.</summary>
    Const AN As String = "Red Ink"
    ''' <summary>Alias used for chatbot display.</summary>
    Const AN5 As String = "Inky"   ' for Chatbox
    ''' <summary>Trigger token to include additional worksheets.</summary>
    Private Const ExtWSTrigger As String = "(addws)"

    ''' <summary>Tracks whether a newline precedes next appended user text.</summary>
    Private PreceedingNewline As String = ""
    ''' <summary>Persisted prior chat restored once at start of session.</summary>
    Private OldChat As String = ""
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
        ".txt", ".rtf", ".doc", ".docx", ".pdf", ".pptx", ".ini", ".csv", ".log",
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

        ' Restore saved chat text from My.Settings
        Dim previousChat As String = My.Settings.LastChatHistory
        If Not String.IsNullOrEmpty(previousChat) Then
            _storedChat.Append(previousChat)
            ReplayExcelHistory(previousChat)
            OldChat = previousChat
            PreceedingNewline = Environment.NewLine
        End If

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
        lblInstructions.Text = $"Enter your question and click 'Send' or press Enter. Add '{ExtWSTrigger}' to pass along other open worksheets in your question. You can allow the chatbot to perform actions on your worksheet (change or comment cells): you can undo the last action, if needed. Use 'Load Context' to attach external background material."

        If _context.INI_PromptLib Then
            lblInstructions.Text &= " Type '/' at the start of a prompt or after whitespace to insert a prompt from the prompt library."
        End If

        lblInstructions.AutoSize = True
        lblInstructions.Height = 50
        lblInstructions.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right
        lblInstructions.TextAlign = ContentAlignment.MiddleLeft

        ' FlowLayoutPanel for buttons
        pnlButtons.Controls.Add(btnSend)
        pnlButtons.Controls.Add(btnLoadContext)
        pnlButtons.Controls.Add(btnCopyLastAnswer)
        pnlButtons.Controls.Add(btnCopy)
        pnlButtons.Controls.Add(btnClear)
        If _context.INI_SecondAPI Then pnlButtons.Controls.Add(btnSwitchModel)
        pnlButtons.Controls.Add(btnExit)

        pnlCheckboxes.Controls.Add(chkIncludeselection)
        pnlCheckboxes.Controls.Add(chkIncludeDocText)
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

        If String.IsNullOrWhiteSpace(txtChatHistory.Text) Then
            Dim result = Await WelcomeMessage()
            If ChatLifetimeEnded Then Return
        Else
            txtChatHistory.SelectionStart = txtChatHistory.Text.Length
            txtChatHistory.ScrollToCaret()
        End If

        If chkIncludeDocText.Checked AndAlso Globals.ThisAddIn.Application.ActiveWorkbook IsNot Nothing AndAlso Globals.ThisAddIn.SizeOfWorksheet() > Globals.ThisAddIn.LargeWorksheetSize Then
            ExcelChatMessage($"Because this worksheet is large (a range of {Globals.ThisAddIn.SizeOfWorksheet()} cells, even if not all are used), it may slow down your interaction with the chatbot, because each time you send a question, the entire worksheet will be passed to {AN5}. If you want to speed up, include only a selection only.")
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

    Private Sub UpdateSwitchModelButtonText()
        btnSwitchModel.Text = If(_useSecondApi, "Primary Model", "Secondary Model")
    End Sub

    ''' <summary>
    ''' Sends user prompt: builds context, includes worksheet/selection, calls LLM, appends response, executes commands if allowed.
    ''' </summary>
    Private Async Sub btnSend_Click(sender As Object, e As EventArgs)
        If ChatLifetimeEnded Then Return
        If Not btnSend.Enabled Then Return
        Dim userPrompt As String = txtUserInput.Text.Trim()
        If userPrompt = "" Then Return

        Try
            ' Build entire conversation so far into one string for context
            SystemPrompt = _context.SP_ChatExcel().Replace("{UserLanguage}", UserLanguage).
                Replace("{Location}", ThisAddIn.Location) &
                $" Your name is '{AN5}'. The current date and time is: {DateTime.Now.ToString("MMMM dd, yyyy hh:mm tt")}. " &
                If(chkIncludeDocText.Checked, vbLf & "You have access to the user's document. " & vbLf, "") &
                If(chkIncludeselection.Checked Or chkIncludeDocText.Checked, vbLf & "You have access to the user's current selection or focus within the document. " & vbLf & " ", "") &
                If(My.Settings.DoCommands, _context.SP_Add_ChatExcel_Commands, _context.SP_Add_Chat_NoCommands)

            ' Inject InkyMemory into system prompt if enabled
            If chkInkyMemory.Checked Then
                Dim memoryContent = SharedMethods.ReadInkyMemory(_context.INI_InkyMemoryCap)
                SystemPrompt &= vbLf & _context.SP_Add_InkyMemory
                If Not String.IsNullOrWhiteSpace(memoryContent) Then
                    SystemPrompt &= vbLf & "<INKY_MEMORY_CURRENT>" & vbLf & memoryContent & vbLf & "</INKY_MEMORY_CURRENT>"
                End If
            End If

            Dim conversationSoFar As String = BuildConversationString(_chatHistory)
            If Not String.IsNullOrWhiteSpace(OldChat) Then
                conversationSoFar += vbLf & OldChat
                OldChat = ""
            End If

            Dim appGuard As Microsoft.Office.Interop.Excel.Application = Globals.ThisAddIn.Application
            Dim writeAllowed As System.Boolean = My.Settings.DoCommands AndAlso chkPermitCommands.Checked
            Dim writeTarget As Microsoft.Office.Interop.Excel.Worksheet = Nothing
            If writeAllowed Then writeTarget = TryCast(appGuard.ActiveSheet, Microsoft.Office.Interop.Excel.Worksheet)
            If (chkIncludeDocText.Checked Or chkIncludeselection.Checked) AndAlso
               (appGuard Is Nothing _
               OrElse appGuard.Workbooks Is Nothing _
               OrElse appGuard.Workbooks.Count = 0 _
               OrElse appGuard.ActiveWorkbook Is Nothing _
               OrElse appGuard.ActiveSheet Is Nothing) Then

                ExcelChatMessage("There is no active Excel worksheet. Please open or activate a workbook, then try again.")
                Return
            End If

            ' Optionally include Excel worksheet cells or selection
            Dim docText As String = ""
            Dim selectiontext As String = ""
            Dim selectedcells As String = ""
            Dim InsertWS As String = ""

            If chkIncludeDocText.Checked Then
                Dim ws As Excel.Worksheet = Globals.ThisAddIn.Application.ActiveSheet
                Dim usedRange As Excel.Range = ws.UsedRange
                docText = Globals.ThisAddIn.ConvertRangeToString(usedRange, True)
            End If

            If chkIncludeselection.Checked Or chkIncludeDocText.Checked Then
                Dim appx As Excel.Application = Globals.ThisAddIn.Application
                Dim used As Excel.Range = appx.ActiveSheet.UsedRange
                Dim selection As Excel.Range = TryCast(appx.Selection, Excel.Range)
                Dim intersectedRange As Excel.Range = Nothing

                If selection IsNot Nothing Then
                    Try
                        intersectedRange = appx.Intersect(selection, used)
                    Catch
                        intersectedRange = Nothing
                    End Try
                End If

                If intersectedRange IsNot Nothing AndAlso intersectedRange.Cells.Count > 0 Then
                    selectiontext = Globals.ThisAddIn.ConvertRangeToString(intersectedRange, True, True)
                    selectedcells = intersectedRange.Address(False, False)
                Else
                    Dim activeCell As Excel.Range = appx.ActiveCell
                    Dim activeInUsed As Excel.Range = Nothing
                    Try
                        activeInUsed = appx.Intersect(activeCell, used)
                    Catch
                        activeInUsed = Nothing
                    End Try

                    If activeInUsed IsNot Nothing AndAlso activeInUsed.Cells.Count > 0 Then
                        selectiontext = Globals.ThisAddIn.ConvertRangeToString(activeInUsed, True, True)
                        selectedcells = activeInUsed.Address(False, False)
                    ElseIf activeCell IsNot Nothing Then
                        selectiontext = Globals.ThisAddIn.ConvertRangeToString(activeCell, True, True)
                        selectedcells = activeCell.Address(False, False)
                    End If
                End If
            End If

            If Not String.IsNullOrEmpty(userPrompt) AndAlso userPrompt.IndexOf(ExtWSTrigger, StringComparison.OrdinalIgnoreCase) >= 0 Then
                If Not chkIncludeDocText.Checked AndAlso String.IsNullOrEmpty(selectiontext) Then
                    ExcelChatMessage("You cannot use the " & ExtWSTrigger & " trigger if you do not includ the worksheet or a selection of it - trigger ignored.")
                    InsertWS = ""
                Else
                    InsertWS = Globals.ThisAddIn.GatherSelectedWorksheets()
                    Debug.WriteLine($"GatherSelectedWorksheets returned: {Microsoft.VisualBasic.Left(InsertWS, 3000)}")
                    If String.IsNullOrWhiteSpace(InsertWS) Then
                        ExcelChatMessage("No content was found or an error occurred in gathering the additional worksheet(s) - doing without them.")
                        InsertWS = ""
                    ElseIf InsertWS.StartsWith("ERROR", StringComparison.OrdinalIgnoreCase) Then
                        ExcelChatMessage($"An error occured gathering the additional worksheet(s) ({InsertWS.Substring(6).Trim()}) - doing without them.")
                        InsertWS = ""
                    ElseIf InsertWS.StartsWith("NONE", StringComparison.OrdinalIgnoreCase) Then
                        ExcelChatMessage($"There are no other worksheets to add - doing without them.")
                        InsertWS = ""
                    End If
                End If
                userPrompt = Regex.Replace(userPrompt, Regex.Escape(ExtWSTrigger), "", RegexOptions.IgnoreCase)
            End If

            ' Construct the full prompt
            Dim fullPrompt As New StringBuilder()

            Dim combinedName As String = ""

            If chkIncludeDocText.Checked Or chkIncludeselection.Checked Then
                Dim app As Excel.Application = Globals.ThisAddIn.Application
                Dim workbookName As String = app.ActiveWorkbook.Name
                Dim worksheetName As String = app.ActiveSheet.Name
                combinedName = workbookName & " - " & worksheetName
            End If

            If Not String.IsNullOrEmpty(docText) Then
                fullPrompt.AppendLine("You have access to the user's worksheet. The user's current worksheet is '" & combinedName & "' and has the following content: <RANGEOFCELLS>" & docText & "</RANGEOFCELLS>")
            ElseIf chkIncludeselection.Checked AndAlso Not String.IsNullOrEmpty(selectiontext) Then
                fullPrompt.AppendLine("You have access to a selection of the user's worksheet. The user's current worksheet is '" & combinedName & "'.")
            ElseIf chkIncludeselection.Checked Then
                fullPrompt.AppendLine("The user has granted you access to a selection of the worksheet '" & combinedName & "' but it is empty.")
            ElseIf chkIncludeDocText.Checked Then
                fullPrompt.AppendLine("The user has granted you access to the worksheet '" & combinedName & "' but the entire worksheet is empty.")
            End If

            If (chkIncludeselection.Checked Or chkIncludeDocText.Checked) AndAlso Not String.IsNullOrEmpty(selectedcells) Then
                fullPrompt.AppendLine("The user is focused on or has selected the following cells: " & selectedcells)
            End If
            If (chkIncludeselection.Checked Or chkIncludeDocText.Checked) AndAlso Not String.IsNullOrEmpty(selectiontext) Then
                fullPrompt.AppendLine("Focused/selected cells content: <RANGEOFCELLS>" & selectiontext & "</RANGEOFCELLS>")
            End If

            If Not InsertWS.IsNullOrWhiteSpace(InsertWS) Then
                fullPrompt.AppendLine("The user also provided you access to the following additional worksheet(s): " & InsertWS)
            End If

            If Not String.IsNullOrWhiteSpace(_loadedContextContent) Then
                fullPrompt.AppendLine("The user also loaded the following external context material:")
                fullPrompt.AppendLine("<LOADED_CONTEXT>")
                fullPrompt.AppendLine(_loadedContextContent)
                fullPrompt.AppendLine("</LOADED_CONTEXT>")
            End If

            fullPrompt.AppendLine("User: " & userPrompt)
            fullPrompt.AppendLine("The conversation so far (not including any previously added worksheet content):" & vbLf & conversationSoFar)

            _conversation.SetBusy(True)
            _previousChatPrompt = txtUserInput.Text.Trim()
            ' Update UI on the UI thread
            Await UpdateUIAsync(Sub()
                                    _conversation.AppendMessage("user", userPrompt.TrimEnd())
                                    AppendToChatHistory(PreceedingNewline & "You: " & userPrompt.TrimEnd() & Environment.NewLine & Environment.NewLine, "user", PreceedingNewline.Length)
                                    txtUserInput.Clear()
                                    PreceedingNewline = Environment.NewLine
                                End Sub)

            _chatHistory.Add(("user", userPrompt.TrimEnd()))

            ' Add a placeholder for AI response while waiting
            Await UpdateUIAsync(Sub()
                                    _thinkingOffset = txtChatHistory.TextLength
                                    _storedThinkingOffset = _storedChat.Length
                                    AppendToChatHistory($"{AN5}: Thinking...")
                                    _conversation.Mirror(New With {.progress = "Thinking…"})
                                End Sub)

            ' Call the LLM function asynchronously
            Dim aiResponseOriginal As String = Await SharedMethods.LLM(_context, SystemPrompt, fullPrompt.ToString(), "", "", 0, _useSecondApi, True, cancellationToken:=_chatLifetimeCts.Token)
            If ChatLifetimeEnded Then Return

            ' Guard against an empty/whitespace response so the chat does not render a
            ' bare "Inky:" line. Surface it as an error and restore the prompt so the
            ' user can resend without retyping.
            If String.IsNullOrWhiteSpace(aiResponseOriginal) Then
                Await UpdateUIAsync(Sub()
                                        RemoveLastLineFromChatHistory()
                                        AppendToChatHistory(Environment.NewLine & $"{AN5}: The model returned an empty response. Please try again." & Environment.NewLine, "responseError", Environment.NewLine.Length)
                                        _conversation.AppendMessage("error", "The model returned an empty response. Please try again.")
                                        If txtUserInput.Text.Length = 0 Then txtUserInput.Text = userPrompt
                                    End Sub)

                ' Remove the user turn we optimistically added so history stays consistent.
                If _chatHistory.Count > 0 AndAlso _chatHistory(_chatHistory.Count - 1).Role = "user" Then
                    _chatHistory.RemoveAt(_chatHistory.Count - 1)
                End If

                Return
            End If

            ' Rendering uses the unformatted source. Memory processing and Excel command
            ' interpretation continue to use the existing plain-text path exactly once.
            Dim richReply As System.String = SharedMethods.StripInkyMemoryBlock(aiResponseOriginal)
            Dim aiResponse As String = aiResponseOriginal.TrimEnd()
            aiResponse = aiResponse.Replace($"{vbCrLf}* ", vbCrLf & ChrW(8226) & " ").Replace($"{vbCr}* ", vbCr & ChrW(8226) & " ").Replace($"{vbLf}* ", vbLf & ChrW(8226) & " ")
            aiResponse = aiResponse.Replace($"  *  ", "  " & ChrW(8226) & "  ")
            aiResponse = RemoveMarkdownFormatting(aiResponse)

            ' Process InkyMemory updates from LLM response (if enabled)
            If chkInkyMemory.Checked Then
                aiResponse = SharedMethods.ProcessInkyMemoryResponse(aiResponse, _context.INI_InkyMemoryCap)
            End If

            Dim CommandsString As String = ""
            If My.Settings.DoCommands Then
                CommandsString = aiResponse
            End If

            Await UpdateUIAsync(Sub()
                                    RemoveLastLineFromChatHistory()
                                    AppendToChatHistory(Environment.NewLine & $"{AN5}: " & aiResponse.TrimEnd().Replace(vbCrLf, Environment.NewLine).Replace(vbLf, Environment.NewLine) & Environment.NewLine, "assistant", Environment.NewLine.Length)
                                    _conversation.AppendMessage("assistant", aiResponse, richReply)
                                    If writeAllowed AndAlso chkPermitCommands.Checked AndAlso My.Settings.DoCommands AndAlso Not System.String.IsNullOrWhiteSpace(CommandsString) Then
                                        If writeTarget IsNot Nothing AndAlso Globals.ThisAddIn.Application.ActiveSheet Is writeTarget Then
                                            ExecuteAnyCommands(CommandsString)
                                        Else
                                            AppendSystemError("The active worksheet changed. No commands were applied.")
                                        End If
                                    End If
                                    If System.String.IsNullOrEmpty(txtUserInput.Text) Then _conversation.FocusInput()
                                End Sub)

            _chatHistory.Add(("assistant", aiResponse.TrimEnd()))

        Catch ex As System.Exception
            If Not ChatLifetimeEnded Then
                RemoveLastLineFromChatHistory()
                ExcelChatMessage("Error in btnSend_Click: " & ex.Message)
            End If
        Finally
            If Not ChatLifetimeEnded Then
                _conversation.Mirror(New With {.progress = ""})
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
        If role.Length > 0 Then _chatRoles.Add(_storedChat.Length + offset, role)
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
        Dim app As Excel.Application = Globals.ThisAddIn.Application
        Dim selection As Excel.Range = TryCast(app.Selection, Excel.Range)

        ' Check if selection is valid and contains data
        If selection Is Nothing OrElse IsSelectionEmpty(selection) Then
            chkIncludeselection.Checked = False
        ElseIf chkIncludeDocText.Checked Then
            chkIncludeDocText.Checked = False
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
        Return (intersected Is Nothing) OrElse (intersected.Cells.Count = 0)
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

        If chkIncludeDocText.Checked AndAlso Globals.ThisAddIn.Application.ActiveWorkbook IsNot Nothing AndAlso Globals.ThisAddIn.SizeOfWorksheet() > Globals.ThisAddIn.LargeWorksheetSize Then
            ExcelChatMessage($"Because this worksheet is large (a range of {Globals.ThisAddIn.SizeOfWorksheet()} cells, even if not all are used), it may slow down your interaction with the chatbot, because each time you send a question, the entire worksheet will be passed to {AN5}. If you want to speed up, include only a selection only.")
        End If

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

        _chatHistory.Clear()
        txtUserInput.Text = ""
        _storedChat.Clear()
        _chatRoles.Clear()
        My.Settings.ExcelChatRoles = ""
        _thinkingOffset = -1
        txtChatHistory.Clear()
        _previousChatPrompt = ""
        _conversation.Mirror(New With {.clear = True}, reset:=True)
        OldChat = ""
        PreceedingNewline = ""
        My.Settings.LastChatHistory = ""
        My.Settings.Save()
        Dim result = WelcomeMessage()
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
        If e.Control AndAlso e.KeyCode = System.Windows.Forms.Keys.P Then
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

    ''' <summary>
    ''' Executes parsed commands by bringing Excel to foreground and applying instructions.
    ''' </summary>
    Public Sub ExecuteAnyCommands(commands As String)
        Dim topmost As Boolean = Me.TopMost
        Me.TopMost = False

        Dim instructions As New List(Of String)
        instructions = Globals.ThisAddIn.ParseLLMResponse(commands)

        If instructions.Count > 0 Then
            ' Bring Excel window to front (instead of Application.Activate())
            Dim hwnd As IntPtr = CType(Globals.ThisAddIn.Application.Hwnd, IntPtr)
            SetForegroundWindow(hwnd)

            System.Threading.Thread.Sleep(200)

            Globals.ThisAddIn.undoStates.Clear()
            Globals.ThisAddIn.ApplyLLMInstructions(instructions, True)
            Dim result = Globals.Ribbons.Ribbon1.UpdateUndoButton()
        End If

        Me.TopMost = topmost
        _conversation.FocusInput()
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
            If String.IsNullOrWhiteSpace(sourcePath) OrElse
               Not System.IO.File.Exists(sourcePath) Then
                Continue For
            End If

            Dim result =
                Await LoadSingleContextFileAsync(
                    sourcePath,
                    False)

            If String.IsNullOrWhiteSpace(result.Content) OrElse
               result.Content.StartsWith(
                   "Error:",
                   System.StringComparison.OrdinalIgnoreCase) Then
                Continue For
            End If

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
            Return "Supported Context Files|*.txt;*.rtf;*.doc;*.docx;*.pdf;*.pptx;*.ini;*.csv;*.log;*.json;*.xml;*.html;*.htm;*.md;*.vb;*.cs;*.js;*.ts;*.py;*.java;*.cpp;*.c;*.h;*.sql;*.yaml;*.yml|All Files (*.*)|*.*"
        End If

        Return "Supported Context Files|*.txt;*.rtf;*.docx;*.pdf;*.pptx;*.ini;*.csv;*.log;*.json;*.xml;*.html;*.htm;*.md;*.vb;*.cs;*.js;*.ts;*.py;*.java;*.cpp;*.c;*.h;*.sql;*.yaml;*.yml|All Files (*.*)|*.*"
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

    Private Async Function LoadSingleContextFileAsync(
        filePath As String,
        askUser As Boolean
    ) As System.Threading.Tasks.Task(Of (Content As String, PdfMayBeIncomplete As Boolean))

        If String.IsNullOrWhiteSpace(filePath) OrElse Not System.IO.File.Exists(filePath) Then
            Return ("", False)
        End If

        Dim result = Await Globals.ThisAddIn.GetFileContentEx(filePath, True, False, askUser)
        Return (result.Content, result.PdfMayBeIncomplete)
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
        Dim pdfsWithPossibleImages As New List(Of String)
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
            Dim content As String = result.Content

            If result.PdfMayBeIncomplete Then
                pdfsWithPossibleImages.Add(filePath)
            End If

            If String.IsNullOrWhiteSpace(content) OrElse content.StartsWith("Error:", StringComparison.OrdinalIgnoreCase) Then
                failedFiles.Add(filePath)
                Continue For
            End If

            loadedFiles.Add(Tuple.Create(filePath, content.Length))
            documents.Add(New ContextDocument(System.IO.Path.GetFileName(filePath), content, filePath))
        Next

        Dim summary As New System.Text.StringBuilder()

        If loadedFiles.Count > 0 Then
            summary.AppendLine($"Successfully loaded ({loadedFiles.Count} file(s)):")
            Dim totalChars As Integer = 0

            For Each item As Tuple(Of String, Integer) In loadedFiles
                summary.AppendLine($"  • {System.IO.Path.GetFileName(item.Item1)} ({item.Item2:N0} chars)")
                totalChars += item.Item2
            Next

            summary.AppendLine($"  Total: {totalChars:N0} characters")
            summary.AppendLine()
        End If

        If failedFiles.Count > 0 Then
            summary.AppendLine($"Failed to load ({failedFiles.Count} item(s)):")

            For Each item As String In failedFiles
                summary.AppendLine($"  • {System.IO.Path.GetFileName(item)}")
            Next

            summary.AppendLine()
        End If

        If pdfsWithPossibleImages.Count > 0 Then
            summary.AppendLine($"PDFs that may contain images/scans ({pdfsWithPossibleImages.Count} file(s)):")

            For Each item As String In pdfsWithPossibleImages
                summary.AppendLine($"  • {System.IO.Path.GetFileName(item)}")
            Next

            summary.AppendLine("  (Text extraction may be incomplete because OCR was not performed)")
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
                        $"Context restored from persisted storage ({_loadedContextContent.Length:N0} characters).")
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

            If restoredCount > 0 Then
                SaveContextSourceManifest()

                If chkPersistContext.Checked Then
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

            ClearContextSourceManifest()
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
        If _loadedContextDocuments IsNot Nothing AndAlso _loadedContextDocuments.Count > 0 Then
            Await ManageLoadedContextAsync()
        Else
            Await PromptForLoadedContextAsync()
        End If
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

    Private Sub RemoveLoadedContext()
        _loadedContextContent = Nothing
        _loadedContextPath = Nothing
        _cachedLoadedContextContent = Nothing
        _cachedLoadedContextPath = Nothing
        _loadedContextDocuments.Clear()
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

            If String.IsNullOrWhiteSpace(loaded.Summary) AndAlso Not hasLoadedDocuments Then Return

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

            If Not hasLoadedDocuments Then
                AppendSystemError("Failed to load context or all files are empty.")
                Return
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
                    AppendSystemMessage($"Context loaded and persisted ({_loadedContextContent.Length:N0} characters from {loaded.LoadedCount} file(s)).")
                Catch ex As System.Exception
                    AppendSystemError($"Context loaded ({_loadedContextContent.Length:N0} characters) but failed to persist: {ex.Message}")
                End Try
            Else
                AppendSystemMessage($"Context loaded: {loaded.LoadedCount} file(s), {_loadedContextContent.Length:N0} characters total.")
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

                    AppendSystemMessage($"Context persisted to temporary storage ({_cachedLoadedContextContent.Length:N0} characters).")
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
