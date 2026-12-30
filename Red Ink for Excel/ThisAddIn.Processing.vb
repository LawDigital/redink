' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.Processing.vb
' Purpose: Cell and range processing with LLM integration. Handles individual cell
'          processing (formulas and values), range-based operations, batch file
'          processing, and worksheet content extraction for LLM prompts.
'
' Architecture:
'   - ProcessSelectedRange: Main entry point for cell/range processing. Supports
'     two modes: (1) individual cell iteration with LLM calls per cell, and
'     (2) range-level processing where the entire selection is serialized and
'     sent to the LLM. Batch mode processes files from a directory.
'   - GatherSelectedWorksheets: Collects content from user-selected worksheets
'     and wraps them in <RANGEOFCELLS> tags for multi-sheet LLM prompts.
'   - ConvertRangeToString: Serializes Excel ranges into a structured text format,
'     including cell values, formulas, comments (legacy and threaded), dropdown
'     validation options, and optional color information.
'   - Supports undo state tracking via undoStates collection for reverting changes.
'   - Handles formula insertion with fallback to FormulaLocal and locale conversion.
' =============================================================================

Option Strict Off  ' late binding required for legacy comments  
Option Explicit On

Imports System.Diagnostics
Imports System.Runtime.InteropServices
Imports System.Text.RegularExpressions
Imports System.Threading.Tasks
Imports System.Windows.Forms
Imports SharedLibrary.SharedLibrary
Imports SharedLibrary.SharedLibrary.SharedMethods

Partial Public Class ThisAddIn

    Private Sub WriteCommandFormula(cell As Microsoft.Office.Interop.Excel.Range, expression As System.String,
                                    app As Microsoft.Office.Interop.Excel.Application, state As CellState)
        For attempt As System.Int32 = 0 To 2
            Dim value As System.String = If(attempt = 2, ConvertFormulaToLocale(expression, app).Trim(), expression)
            If Not SameExcelObject(cell.Worksheet, state.ChatSheet) OrElse Not SameExcelObject(cell.Worksheet.Parent, state.CommandBook) OrElse
               cell.Address <> state.CellAddress OrElse Not CBool(cell.HasFormula) OrElse
               Not System.String.Equals(CStr(cell.Formula), state.OldFormula, System.StringComparison.Ordinal) Then
                Throw New System.InvalidOperationException("The formula target changed. Check the original cell.")
            End If
            Try
                If attempt = 0 Then
                    cell.Formula = value
                Else
                    cell.FormulaLocal = value
                End If
                Return
            Catch ex As System.Runtime.InteropServices.COMException When attempt < 2 AndAlso ex.ErrorCode = &H800A03EC
                System.Diagnostics.Trace.WriteLine("Excel formula assignment rejected on attempt " & (attempt + 1).ToString())
            End Try
        Next
    End Sub

    ''' <summary>
    ''' Processes the selected range of cells in Excel or operates on entire ranges/batches.
    ''' </summary>
    ''' <param name="SysCommand">System command to be executed by the LLM.</param>
    ''' <param name="CheckMaxToken">Whether to check if estimated tokens exceed the LLM's maximum output.</param>
    ''' <param name="DoRange">If True, processes the selection as a range (single LLM call); if False, iterates individual cells.</param>
    ''' <param name="DoFormulas">Whether to include formulas in the processing.</param>
    ''' <param name="DoBubbles">Whether to insert comments (bubbles) into cells.</param>
    ''' <param name="SelectionMandatory">Whether a cell selection is required before processing.</param>
    ''' <param name="UseSecondAPI">Whether to use the secondary API configuration.</param>
    ''' <param name="ShortenPercentValue">Percentage by which to shorten text (0 = no shortening).</param>
    ''' <param name="Freestyle">Whether to enable freestyle mode.</param>
    ''' <param name="DoColor">Whether to include color information in range serialization.</param>
    ''' <param name="DoPane">Whether output should be displayed in a pane instead of a dialog.</param>
    ''' <param name="FileObject">Path to a file or clipboard object to include in the LLM call.</param>
    ''' <param name="InsertWS">Text representation of additional worksheets to include in the prompt.</param>
    ''' <param name="BatchFilePath">Path to a directory containing files for batch processing.</param>
    Private Async Function ProcessSelectedRange(ByVal SysCommand As String, CheckMaxToken As Boolean, DoRange As Boolean, DoFormulas As Boolean, DoBubbles As Boolean, SelectionMandatory As Boolean, ByVal UseSecondAPI As Boolean, Optional ShortenPercentValue As Integer = 0, Optional Freestyle As Boolean = False, Optional DoColor As Boolean = False, Optional DoPane As Boolean = False, Optional FileObject As String = "", Optional InsertWS As String = "", Optional BatchFilePath As String = "", Optional SysCommandAlreadyInterpolated As System.Boolean = False) As System.Threading.Tasks.Task(Of Boolean)
        Await EnsureUIThread()

        Dim excelApp As Microsoft.Office.Interop.Excel.Application = Globals.ThisAddIn.Application

        Dim selectedRange As Excel.Range = TryCast(Globals.ThisAddIn.Application.Selection, Excel.Range)
        Dim NoSelectedCells As Boolean = False
        Dim DoShorten As Boolean = False

        If DoBubbles Then SelectionMandatory = True

        ' Get the used range of the active sheet        
        Dim activeSheet As Microsoft.Office.Interop.Excel.Worksheet = CType(Globals.ThisAddIn.Application.ActiveSheet, Microsoft.Office.Interop.Excel.Worksheet)
        Dim usedRange As Excel.Range = activeSheet.UsedRange

        ' Check if a selection has been made
        If selectedRange Is Nothing Then
            NoSelectedCells = True
        Else
            ' If the entire row, column, or sheet is selected, limit to used range
            selectedRange = Globals.ThisAddIn.Application.Intersect(selectedRange, usedRange)

            ' If the intersection results in no cells, set NoSelectedCells to True
            If selectedRange Is Nothing Then
                NoSelectedCells = True
                If Freestyle Or Not SelectionMandatory Then
                    DoRange = True
                    Freestyle = True
                    SysCommand = SP_RangeOfCells
                End If
            End If
        End If

        ' Check if cells are selected and show message if mandatory selection is required
        If NoSelectedCells AndAlso SelectionMandatory Then
            ShowCustomMessageBox("Please select cells (with content) to be processed.")
            Return False
        End If

        ' Check if all selected cells are blocked
        If Not DoRange AndAlso AreAllCellsBlocked(selectedRange) Then
            ShowCustomMessageBox($"{AN} cannot do anything because the cells are blocked.")
            Return False
        End If

        If ShortenPercentValue > 0 Then
            DoShorten = True
        End If

        Dim MaxToken As Integer = If(UseSecondAPI, INI_MaxOutputToken_2, INI_MaxOutputToken)
        If Not NoSelectedCells And CheckMaxToken And MaxToken > 0 Then

            SelectedText = GetSelectedText(selectedRange, DoFormulas)

            Dim EstimatedTokens As Integer = EstimateTokenCount(SelectedText)

            If EstimatedTokens > MaxToken Then
                ShowCustomMessageBox("The content of the selected cells is larger than the maximum output your LLM can supposedly generate. Therefore, the output may be shorter than expected based on maximum tokens supported, which is " & MaxToken & " tokens. Your input (with formatting information, as the case may be) is estimated to be " & EstimatedTokens & " tokens. Therefore, check whether the output is complete.", AN, 15)
            End If

        End If

        Dim actionScope As System.Boolean = Freestyle AndAlso DoRange
        Dim usePlan As System.Boolean = actionScope AndAlso (DoBubbles OrElse SysCommand = SP_RangeOfCells)
        If Not DoShorten And BatchFilePath = "" AndAlso Not SysCommandAlreadyInterpolated Then SysCommand = InterpolateAtRuntime(SysCommand)

        If DoBubbles Then SysCommand = InterpolateAtRuntime(SP_BubblesExcel)

        undoStates.Clear()

        Dim shouldShowCellDiffPreview As Boolean = AskWhetherToShowCellDiffPreview(selectedRange, DoRange)
        Dim totalPreviewCells As Integer = 0
        Dim previewCellIndex As Integer = 0

        If shouldShowCellDiffPreview AndAlso selectedRange IsNot Nothing Then
            totalPreviewCells = System.Convert.ToInt32(selectedRange.Cells.Count)
        End If

        If Not DoRange Then

            Dim splash As New SplashScreen("Processing cells... press 'Esc' to abort")
            splash.Show()
            splash.Refresh()

            'Application.ScreenUpdating = False ' Prevent UI updates during processing
            Try
                For Each cell As Excel.Range In selectedRange.Cells

                    previewCellIndex += 1

                    System.Windows.Forms.Application.DoEvents()

                    If (GetAsyncKeyState(System.Windows.Forms.Keys.Escape) And &H8000) <> 0 Then Exit For

                    If (GetAsyncKeyState(System.Windows.Forms.Keys.Escape) And 1) <> 0 Then
                        Exit For
                    End If
                    Try
                        If Not IsNothing(cell.Value) AndAlso Not CellProtected(cell) Then
                            If CBool(cell.HasFormula) AndAlso DoFormulas Then
                                ' Handle formulas
                                SelectedText = CStr(cell.Formula)

                                If DoShorten Then
                                    Dim Textlength As Integer = GetNumberOfWords(SelectedText)
                                    ShortenLength = Textlength * (100 - ShortenPercentValue) / 100
                                    SysCommand = InterpolateAtRuntime(SysCommand)
                                End If

                                Await System.Threading.Tasks.Task.Delay(500)
                                Await EnsureUIThread()

                                Dim LLMResult As String = Await LLM(SysCommand & " " & SP_Add_KeepFormulasIntact, If(NoSelectedCells, "", "<TEXTTOPROCESS>" & SelectedText & "</TEXTTOPROCESS>"), "", "", 0, UseSecondAPI, True, "", FileObject)
                                Await EnsureUIThread()

                                LLMResult = Trim(LLMResult)

                                If Not String.IsNullOrEmpty(LLMResult) Then
                                    LLMResult = Await PostCorrection(LLMResult, UseSecondAPI)
                                    Await EnsureUIThread()
                                End If
                                If Not String.IsNullOrWhiteSpace(LLMResult) Then

                                    If shouldShowCellDiffPreview AndAlso Not String.Equals(SelectedText, LLMResult, StringComparison.Ordinal) Then
                                        splash.Hide()

                                        Dim previewResult As Integer =
                                            ShowCellDiffPreview(
                                                cell,
                                                SelectedText,
                                                LLMResult,
                                                "Formula",
                                                previewCellIndex,
                                                totalPreviewCells)

                                        splash.Show()
                                        splash.Refresh()

                                        If previewResult = 2 Then
                                            Continue For
                                        ElseIf previewResult <> 1 Then
                                            Exit For
                                        End If
                                    End If

                                    If Not ApproveFormula(cell, LLMResult) Then Continue For
                                    Dim state As CellState = CommandCellState(cell)
                                    Try
                                        WriteCommandFormula(cell, LLMResult, excelApp, state)
                                        undoStates.Add(state)
                                    Catch ex As System.Exception
                                        System.Diagnostics.Trace.TraceWarning("Excel formula {0} failed. {1} {2}", state.CellAddress, ex.HResult.ToString("X8"), ex.Message)
                                        ShowCustomMessageBox($"Excel could not set the formula in {state.CellAddress}. {ex.Message}")
                                    End Try
                                End If
                            ElseIf Not CBool(cell.HasFormula) Then
                                ' Handle plain text cells
                                SelectedText = CStr(cell.Value)

                                If DoShorten Then
                                    Dim Textlength As Integer = SelectedText.Length
                                    ShortenLength = (Textlength - (Textlength * (100 - ShortenPercentValue) / 100))
                                    SysCommand = InterpolateAtRuntime(SysCommand)
                                End If

                                Await System.Threading.Tasks.Task.Delay(500)
                                Await EnsureUIThread()

                                Dim LLMResult As String = Await LLM(SysCommand, If(NoSelectedCells, "", "<TEXTTOPROCESS>" & SelectedText & "</TEXTTOPROCESS>"), "", "", 0, UseSecondAPI, True, "", FileObject)
                                Await EnsureUIThread()

                                If Not String.IsNullOrEmpty(LLMResult) Then
                                    LLMResult = Await PostCorrection(LLMResult, UseSecondAPI)
                                    Await EnsureUIThread()
                                End If

                                ' Remove all trailing CR/LF characters in one pass
                                LLMResult = Trim(LLMResult).TrimEnd(ControlChars.Lf, ControlChars.Cr).TrimEnd(ControlChars.Lf, ControlChars.Cr).TrimEnd(ControlChars.Lf, ControlChars.Cr).TrimEnd(ControlChars.Lf, ControlChars.Cr)

                                If Not String.IsNullOrWhiteSpace(LLMResult) Then

                                    If shouldShowCellDiffPreview AndAlso Not String.Equals(SelectedText, LLMResult, StringComparison.Ordinal) Then
                                        splash.Hide()

                                        Dim previewResult As Integer =
                                            ShowCellDiffPreview(
                                                cell,
                                                SelectedText,
                                                LLMResult,
                                                "Value",
                                                previewCellIndex,
                                                totalPreviewCells)

                                        splash.Show()
                                        splash.Refresh()

                                        If previewResult = 2 Then
                                            Continue For
                                        ElseIf previewResult <> 1 Then
                                            Exit For
                                        End If
                                    End If

                                    Dim state As CellState = CommandCellState(cell)
                                    undoStates.Add(state)
                                    WriteLiteralCell(cell, LLMResult)
                                End If
                            End If
                        End If

                    Catch ex As Exception
                        System.Diagnostics.Trace.TraceWarning("Excel could not process a cell. HRESULT {0}", ex.HResult)
                        ShowCustomMessageBox("Excel could not apply the requested cell change. Check the text or formula and use Undo if needed.")
                    End Try
                Next
            Finally
                'Application.ScreenUpdating = True ' Re-enable UI updates
            End Try

            splash.Close()

        Else
            Try

                Dim requestOwner As ChatTurn = If(actionScope, FreestyleOwner(activeSheet), Nothing)
                Dim chartOnly = usePlan AndAlso NoSelectedCells AndAlso excelApp.ActiveChart IsNot Nothing
                If chartOnly Then
                    SelectedText = ""
                ElseIf NoSelectedCells Then
                    selectedRange = TryCast(activeSheet.Application.ActiveCell, Excel.Range)
                    If selectedRange Is Nothing Then
                        SelectedText = ""
                        Try
                            SelectedText = $"Current cell = {activeSheet.Application.ActiveCell.Address(False, False)} Text = '{activeSheet.Application.ActiveCell.Text}' Formula = '{activeSheet.Application.ActiveCell.Formula}' (use this for your output unless instructed otherwise)"
                            Debug.WriteLine("NoSelectedCell - SelectedText = " & SelectedText)
                        Catch
                        End Try
                    Else
                        NoSelectedCells = False
                    End If
                End If

                If Not NoSelectedCells Then
                    SelectedText = ConvertRangeToString(selectedRange, DoFormulas, DoColor, IncludeChatLayout:=usePlan)
                End If

                If usePlan Then
                    requestOwner.Objects = New SheetObjects(activeSheet, selectedRange, False)
                    If chartOnly AndAlso Not requestOwner.Objects.ChartSelected Then Throw New System.InvalidOperationException("Select the embedded chart and retry.")
                    If Not DoBubbles Then SelectedText &= System.Environment.NewLine & requestOwner.Objects.Inventory
                End If
                Dim RangeToInsert As String = ""

                If InsertWS = "" Then
                    RangeToInsert = "<RANGEOFCELLS>" & SelectedText & "</RANGEOFCELLS>"
                Else
                    RangeToInsert = "Currently active Worksheet: <RANGEOFCELLS>" & SelectedText & "</RANGEOFCELLS>  " & InsertWS
                End If

                If BatchFilePath = "" Then

                    If usePlan Then SysCommand &= System.Environment.NewLine & If(DoBubbles, ChatActions.OnlyCommentsGuide,
                        ChatLayout.ReadGuide & System.Environment.NewLine & ChatLayout.Guide & System.Environment.NewLine & ChatActions.ObjectGuide)
                    If usePlan AndAlso Not DoBubbles Then
                        If My.Settings.ExcelChatPrograms Then requestOwner.Objects.ProgramAllowed = Function() My.Settings.ExcelChatPrograms AndAlso requestOwner.Current(True)
                        SysCommand &= System.Environment.NewLine & requestOwner.Objects.ActionHints()
                    End If
                    Dim LLMResult As String = Await LLM(SysCommand, If(NoSelectedCells AndAlso Not chartOnly, SelectedText, RangeToInsert), "", "", 0, UseSecondAPI, False, OtherPrompt, FileObject)
                    Await EnsureUIThread()

                    If actionScope AndAlso (ChatActions.LooksStructured(LLMResult) OrElse (DoBubbles AndAlso If(LLMResult, "").IndexOf("[Cell:", System.StringComparison.OrdinalIgnoreCase) >= 0)) Then
                        OtherPrompt = ""
                        Dim plan = ChatActions.Decode(Me, LLMResult, requestOwner.Objects)
                        If Not plan.HasChanges Then Throw New System.FormatException("No valid Excel changes were received.")
                        If Not System.String.IsNullOrWhiteSpace(LLMResult) Then
                            LLMResult = Await PostCorrection(LLMResult, UseSecondAPI)
                            Await EnsureUIThread()
                        End If
                        If ChatActions.LooksStructured(LLMResult) Then Throw New System.FormatException("The explanation contained an extra Excel plan.")
                        If DoBubbles Then plan.RequireCommentsOnly()
                        ReviewFreestyleActions(plan, LLMResult, requestOwner, DoPane, DoBubbles)
                        Return True
                    End If

                    If InsertWS = "" Then
                        LLMResult = LLMResult.Replace("<RANGEOFCELLS>", "").Replace("</RANGEOFCELLS>", "")
                    Else
                        LLMResult = Regex.Replace(LLMResult, "</?RANGEOFCELLS\d*>", "", RegexOptions.IgnoreCase)
                    End If

                    OtherPrompt = ""

                    If Not String.IsNullOrEmpty(LLMResult) Then
                        LLMResult = Await PostCorrection(LLMResult, UseSecondAPI)
                        Await EnsureUIThread()
                    End If

                    Dim instructions As New List(Of String)
                    instructions = ParseLLMResponse(LLMResult)

                    If instructions.Count > 0 Then
                        If actionScope AndAlso DoBubbles Then
                            Dim commentsPlan = ChatActions.FromLegacy(Me, instructions)
                            commentsPlan.RequireCommentsOnly()
                            ReviewFreestyleActions(commentsPlan, "", requestOwner, DoPane, True)
                            Return True
                        End If
                        Dim legacyOwner As ChatTurn = requestOwner
                        Dim legacyCallback As IntelligentMergeCallback = Nothing
                        If legacyOwner IsNot Nothing Then legacyCallback = Sub(raw) ApplyFreestyleSelection(raw, legacyOwner)
                        If DoPane Then
                            SP_MergePrompt_Cached = ""
                            ShowPaneAsync("The LLM has provided the following result (you can edit it):", LLMResult, $"You can let {AN} apply the selected cell instructions to your worksheet", AN, False, True, True, reviewCallback:=legacyCallback)
                        Else
                            Dim FinalText = ShowCustomWindow("The LLM has provided the following result (you can edit it):", LLMResult, $"Shall {AN} apply these cell instructions to your worksheet?", AN, False, False, False, True, Nothing, True, ReturnPlainText:=True)

                            If FinalText = "Pane" Then
                                SP_MergePrompt_Cached = ""
                                ShowPaneAsync("The LLM has provided the following result (you can edit it):", LLMResult, $"You can let {AN} apply the selected cell instructions to your worksheet", AN, False, True, True, reviewCallback:=legacyCallback)
                            ElseIf Not String.IsNullOrWhiteSpace(FinalText) Then
                                Dim InstructionsFinaltext As String = FinalText
                                If InstructionsFinaltext.TrimStart().StartsWith("{\rtf", StringComparison.OrdinalIgnoreCase) Then
                                    InstructionsFinaltext = SharedMethods.RtfToPlainText(InstructionsFinaltext)
                                End If
                                instructions = ParseLLMResponse(InstructionsFinaltext)
                                If requestOwner IsNot Nothing Then requestOwner.ValidateInputs()
                                ApplyLLMInstructions(instructions, DoBubbles, activeSheet, current:=Function() requestOwner Is Nothing OrElse requestOwner.Current(True))
                                PutInClipboard(FinalText)
                                ShowCustomMessageBox("Excel changes applied. The instructions are also in the clipboard.")
                            End If
                        End If
                    Else
                        Dim resultTitle = If(usePlan, "Text only. No worksheet commands were returned.", "The LLM has provided the following result (you can edit it):")
                        If DoPane Then
                            SP_MergePrompt_Cached = ""
                            ShowPaneAsync(resultTitle, LLMResult, "Choose to copy your edited or original text to clipboard. You can also copy & paste from the pane.", AN, False, True)
                        Else
                            Dim FinalText = ShowCustomWindow(resultTitle, LLMResult, "If you chose OK, it will be put in the clipboard.", AN)
                            If FinalText = "Pane" Then
                                SP_MergePrompt_Cached = ""
                                ShowPaneAsync(resultTitle, LLMResult, "Choose to copy your edited or original text to clipboard. You can also copy & paste from the pane.", AN, False, True)
                            ElseIf Not String.IsNullOrWhiteSpace(FinalText) Then
                                PutInClipboard(FinalText)
                            End If
                        End If
                    End If
                Else

                    Dim FileContentString As String = ""
                    Dim TempSysCommand As String = ""

                    Dim eligibleFiles As New System.Collections.Generic.List(Of System.String)()
                    Dim DoOCR As Boolean = False
                    Dim HasPDF As Boolean = False

                    Try
                        If Not System.String.IsNullOrWhiteSpace(BatchFilePath) AndAlso System.IO.Directory.Exists(BatchFilePath) Then
                            For Each filePath As System.String In System.IO.Directory.EnumerateFiles(BatchFilePath, "*.*", System.IO.SearchOption.TopDirectoryOnly)
                                Dim ext As System.String = System.IO.Path.GetExtension(filePath)
                                If allowedExtensions.Contains(ext) Then
                                    eligibleFiles.Add(filePath)
                                    If String.Equals(ext, ".pdf", StringComparison.OrdinalIgnoreCase) Then
                                        HasPDF = True
                                    End If
                                End If
                            Next
                        Else
                            eligibleFiles.Clear()
                        End If
                    Catch ex As System.Exception
                        eligibleFiles.Clear()
                    End Try

                    If HasPDF Then
                        If SharedMethods.IsOcrAvailable(_context) Then
                            Dim answer As Integer = ShowCustomYesNoBox(
                                "The selected directory contains PDF files. Do you want to use your model's OCR capabilities to extract text from PDFs that do not appear to contain searchable text?",
                                "Yes, use OCR as needed",
                                "No, do it without OCR")
                            If answer = 1 Then
                                DoOCR = True
                            ElseIf answer <> 2 Then
                                Return Nothing
                            End If
                        Else
                            Dim Answer = ShowCustomYesNoBox("The selected directory contains PDF files. However, you have not configured a model that can do OCR. Therefore, only searchable text can be extracted from the PDFs. Continue anyway?", "Yes, continue", "No, abort")
                            If Answer <> 1 Then
                                Return Nothing
                            End If
                        End If
                    End If

                    Dim MaxEligibleFiles As System.Int32 = eligibleFiles.Count
                    Dim FileCounter As System.Int32 = 0

                    ShowProgressBarInSeparateThread($"{AN} Freestyle Batch", "Starting file processing...")
                    ProgressBarModule.CancelOperation = False
                    GlobalProgressValue = 0
                    GlobalProgressMax = MaxEligibleFiles

                    ' Main processing loop
                    For Each filePath As System.String In eligibleFiles
                        FileCounter += 1

                        If ProgressBarModule.CancelOperation Then
                            ShowCustomMessageBox("Batch processing cancelled by user.")
                            Exit For
                        End If

                        GlobalProgressValue = FileCounter
                        GlobalProgressLabel = $"Processing {FileCounter} of {MaxEligibleFiles} files..."

                        Try
                            If Not System.IO.File.Exists(filePath) Then
                                FileContentString = "Error: File not found: " & filePath
                                Continue For
                            End If

                            FileContentString = Await GetFileContent(filePath, True, DoOCR, False)
                            Await EnsureUIThread()

                        Catch ex As System.Exception
                            FileContentString = "File Error: " & ex.Message
                        End Try

                        TempSysCommand = InterpolateAtRuntime(SysCommand & " " & SP_Add_Batch)
                        If usePlan Then
                            If Not requestOwner.Current(True) Then Throw New System.InvalidOperationException("The Excel batch window changed.")
                            TempSysCommand &= System.Environment.NewLine & If(DoBubbles, ChatActions.OnlyCommentsGuide,
                                ChatLayout.ReadGuide & System.Environment.NewLine & ChatLayout.Guide & System.Environment.NewLine & ChatActions.ObjectGuide)
                            If requestOwner.Objects Is Nothing Then
                                requestOwner.Objects = New SheetObjects(activeSheet, selectedRange, False)
                                SelectedText = If(selectedRange Is Nothing, "", ConvertRangeToString(selectedRange, DoFormulas, DoColor, IncludeChatLayout:=True))
                                If Not DoBubbles Then SelectedText &= System.Environment.NewLine & requestOwner.Objects.Inventory
                                RangeToInsert = "<RANGEOFCELLS>" & SelectedText & "</RANGEOFCELLS>" & InsertWS
                            End If
                        End If

                        If usePlan AndAlso Not DoBubbles AndAlso requestOwner.Objects.Charts.Count > 0 Then
                            TempSysCommand &= System.Environment.NewLine & ChatActions.PartGuide
                        End If
                        Debug.WriteLine(TempSysCommand)

                        Dim LLMResult As String = Await LLM(TempSysCommand, $"File = '{System.IO.Path.GetFileName(filePath)}' <FILECONTENT>" & FileContentString & "</FILECONTENT>" & vbCrLf & "Other input to consider (if any): " & If(NoSelectedCells AndAlso Not chartOnly, SelectedText, RangeToInsert), "", "", 0, UseSecondAPI, False, OtherPrompt, FileObject)
                        Await EnsureUIThread()

                        If actionScope AndAlso (ChatActions.LooksStructured(LLMResult) OrElse (DoBubbles AndAlso If(LLMResult, "").IndexOf("[Cell:", System.StringComparison.OrdinalIgnoreCase) >= 0)) Then
                            requestOwner.ValidateInputs()
                            Dim plan = ChatActions.Decode(Me, LLMResult)
                            If DoBubbles Then plan.RequireCommentsOnly()
                            plan.Execute(Me, activeSheet, Function() requestOwner.Current(True), scope:=requestOwner.Objects)
                            requestOwner = FreestyleOwner(activeSheet)
                            LineNumber += 1
                            Continue For
                        End If

                        If InsertWS = "" Then
                            LLMResult = LLMResult.Replace("<RANGEOFCELLS>", "").Replace("</RANGEOFCELLS>", "")
                        Else
                            LLMResult = Regex.Replace(LLMResult, "</?RANGEOFCELLS\d*>", "", RegexOptions.IgnoreCase)
                        End If

                        LLMResult = LLMResult.Replace("<FILECONTENT>", "").Replace("</FILECONTENT>", "")

                        If Not String.IsNullOrEmpty(LLMResult) Then
                            LLMResult = Await PostCorrection(LLMResult, UseSecondAPI)
                            Await EnsureUIThread()
                        End If

                        Dim instructions As New List(Of String)
                        instructions = ParseLLMResponse(LLMResult)

                        If instructions.Count > 0 Then
                            If actionScope Then
                                requestOwner.ValidateInputs()
                                If Not requestOwner.Current(True) Then Throw New System.InvalidOperationException("The Excel batch window changed.")
                            End If
                            If actionScope AndAlso DoBubbles Then
                                Dim commentsPlan = ChatActions.FromLegacy(Me, instructions)
                                commentsPlan.RequireCommentsOnly()
                                commentsPlan.Execute(Me, activeSheet, Function() requestOwner.Current(True), scope:=requestOwner.Objects)
                                requestOwner = FreestyleOwner(activeSheet)
                                LineNumber += 1
                                Continue For
                            End If
                            ApplyLLMInstructions(instructions, DoBubbles, activeSheet, current:=Function() requestOwner Is Nothing OrElse requestOwner.Current(True))
                            If actionScope Then requestOwner = FreestyleOwner(activeSheet)
                        End If

                        LineNumber += 1

                    Next

                    If Not ProgressBarModule.CancelOperation Then
                        ProgressBarModule.CancelOperation = True
                        ShowCustomMessageBox($"Batch processing completed (processed {FileCounter} files).")
                    End If

                End If

            Catch ex As Exception
                If BatchFilePath <> "" Then ProgressBarModule.CancelOperation = True
                Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error in Range: " & ex.Message)
                Return False
            End Try

        End If

        Dim result = Globals.Ribbons.Ribbon1.UpdateUndoButton()

        Return True

    End Function

    ''' <summary>
    ''' Prompts the user to select one or more worksheets and gathers their content.
    ''' </summary>
    ''' <param name="includeActiveWorksheet">Whether to include the currently active worksheet in the selection list.</param>
    ''' <returns>String containing the selected worksheets' content wrapped in <RANGEOFCELLS> tags, or "NONE"/"ERROR" on failure.</returns>
    Public Function GatherSelectedWorksheets(
    Optional ByVal includeActiveWorksheet As System.Boolean = False,
    Optional ByVal includeChatLayout As System.Boolean = False
) As System.String
        Try
            Dim app As Microsoft.Office.Interop.Excel.Application =
            Globals.ThisAddIn.Application
            Dim activeWs As Microsoft.Office.Interop.Excel.Worksheet =
            TryCast(app.ActiveSheet, Microsoft.Office.Interop.Excel.Worksheet)

            Dim targets = PickChatSheets(activeWs, includeActiveWorksheet)
            If targets Is Nothing Then Return System.String.Empty
            If targets.Count = 0 Then Return "NONE"

            Dim InsertedWorksheet As System.String = System.String.Empty
            Dim tagIndex As System.Int32 = 2
            For Each ws As Microsoft.Office.Interop.Excel.Worksheet In targets
                InsertedWorksheet &= $"<RANGEOFCELLS{tagIndex}>" & vbCrLf

                InsertedWorksheet &= ConvertRangeToString(
                CellRange:=CType(ws.UsedRange, Microsoft.Office.Interop.Excel.Range),
                IncludeFormulas:=True,
                DoColor:=False,
                TargetWorksheet:=ws, IncludeChatLayout:=includeChatLayout) & vbCrLf

                InsertedWorksheet &= $"</RANGEOFCELLS{tagIndex}>" & vbCrLf
                tagIndex += 1
            Next

            If System.String.IsNullOrEmpty(InsertedWorksheet) Then
                ShowCustomMessageBox("No content could be retrieved from the selected worksheet(s).")
                Return System.String.Empty
            End If

            Return InsertedWorksheet

        Catch ex As System.Exception
            Return "ERROR " & ex.Message
        End Try
    End Function

    Friend Function PickChatSheets(activeWs As Microsoft.Office.Interop.Excel.Worksheet,
            Optional includeActiveWorksheet As System.Boolean = False) As System.Collections.Generic.List(Of Microsoft.Office.Interop.Excel.Worksheet)
        Dim app As Microsoft.Office.Interop.Excel.Application = Globals.ThisAddIn.Application
        ' build list of worksheets (optionally including the active one)
        Dim sheetList As New System.Collections.Generic.List(
        Of Microsoft.Office.Interop.Excel.Worksheet)()
        Dim selItems As New System.Collections.Generic.List(Of SelectionItem)()

        For Each wb As Microsoft.Office.Interop.Excel.Workbook In app.Workbooks
            For Each ws As Microsoft.Office.Interop.Excel.Worksheet In wb.Worksheets
                If includeActiveWorksheet OrElse ws IsNot activeWs Then
                    sheetList.Add(ws)
                    selItems.Add(New SelectionItem(
                    $"{ws.Name} ({wb.FullName})",
                    sheetList.Count))
                End If
            Next
        Next

        ' if no sheets matched the filter, bail
        If sheetList.Count = 0 Then Return sheetList

        ' add “All worksheets …” option
        Dim allOptionIndex As System.Int32 = selItems.Count + 1
        Dim allOptionText As System.String = If(
        includeActiveWorksheet,
        "Add all worksheets",
        "Add all other worksheets")
        selItems.Add(New SelectionItem(allOptionText, allOptionIndex))

        Dim itemsArray As SelectionItem() = selItems.ToArray()
        Dim picked As System.Int32 = SelectValue(itemsArray, allOptionIndex, "Choose worksheet to add …")
        If picked < 1 Then Return Nothing

        Dim targets As New System.Collections.Generic.List(
        Of Microsoft.Office.Interop.Excel.Worksheet)()
        If picked = allOptionIndex Then
            targets.AddRange(sheetList)
        Else
            targets.Add(sheetList(picked - 1))
        End If
        Return targets
    End Function

    Friend Function ReadChatCells(cells As Microsoft.Office.Interop.Excel.Range,
            Optional allowList As System.Func(Of Microsoft.Office.Interop.Excel.Range, System.Boolean) = Nothing) As System.String
        ' Value2 on a non-contiguous selection represents only its first rectangle.
        Dim result As New System.Text.StringBuilder()
        For Each area As Microsoft.Office.Interop.Excel.Range In cells.Areas
            result.AppendLine(ConvertRangeToString(area, True, IncludeChatLayout:=True, allowList:=allowList))
        Next
        Return result.ToString()
    End Function

    ' Inspect validation sources without ever assigning a probe formula to a user's cell.
    Private Shared Sub AppendDropdown(sb As System.Text.StringBuilder, cell As Microsoft.Office.Interop.Excel.Range,
                                      includeLayout As System.Boolean, allowList As System.Func(Of Microsoft.Office.Interop.Excel.Range, System.Boolean))
        Dim formula As System.String = cell.Validation.Formula1
        If System.String.IsNullOrWhiteSpace(formula) Then Return
        Dim options As New System.Collections.Generic.List(Of System.String)()
        If includeLayout Then sb.AppendLine("- Dropdown source " & formula & ", arrow=" & cell.Validation.InCellDropdown.ToString())
        If formula.StartsWith("="c) Then
            Dim source As Microsoft.Office.Interop.Excel.Range = Nothing
            Try
                Dim wb As Microsoft.Office.Interop.Excel.Workbook = DirectCast(cell.Worksheet.Parent, Microsoft.Office.Interop.Excel.Workbook)
                If Not ChatLayout.LocalRange(formula.Substring(1)) Then
                    Try
                        source = DirectCast(wb.Names(formula.Substring(1)), Microsoft.Office.Interop.Excel.Name).RefersToRange
                    Catch ex As System.Runtime.InteropServices.COMException
                        ' A direct reference, including one to another sheet, need not be a defined name.
                    End Try
                End If
                If source Is Nothing Then source = ChatLayout.ListRange(cell.Worksheet, formula)
                If source Is Nothing Then
                    If Not includeLayout Then sb.AppendLine("- Dropdown source " & formula)
                    sb.AppendLine("- Dropdown options unavailable without evaluating the source.")
                    System.Diagnostics.Trace.WriteLine("Excel unresolved list source at " & cell.Address)
                    Return
                End If
                If allowList IsNot Nothing AndAlso Not allowList(source) Then
                    sb.AppendLine("- Dropdown source outside the granted range or too large. Options not read.")
                    Return
                End If
                Dim values As System.Object = source.Value2
                If TypeOf values Is System.Object(,) Then
                    For Each item As System.Object In DirectCast(values, System.Object(,))
                        options.Add(If(item Is Nothing, System.String.Empty, item.ToString()))
                    Next
                ElseIf values IsNot Nothing Then
                    options.Add(values.ToString())
                End If
            Finally
                If source IsNot Nothing AndAlso System.Runtime.InteropServices.Marshal.IsComObject(source) Then
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(source)
                End If
            End Try
        ElseIf includeLayout Then
            options.AddRange(ChatLayout.InlineOptions(formula, ChatLayout.ExcelListSeparator(cell.Worksheet)))
        Else
            Dim separator As System.String = ","
            Try
                separator = CStr(cell.Application.International(Microsoft.Office.Interop.Excel.XlApplicationInternational.xlListSeparator))
            Catch ex As System.Runtime.InteropServices.COMException
                System.Diagnostics.Trace.WriteLine("Excel list separator unavailable. " & ex.HResult.ToString("X8"))
            End Try
            For Each item As System.String In formula.Split(New System.String() {separator}, System.StringSplitOptions.None)
                options.Add(item.Trim())
            Next
        End If
        If Not includeLayout Then
            sb.AppendLine("- Dropdown options (separated by §) " & System.String.Join("§", options))
        ElseIf options.Count > 0 Then
            sb.AppendLine($"- Dropdown options ({options.Count}): " & Newtonsoft.Json.JsonConvert.SerializeObject(options))
        End If
    End Sub

    ''' <summary>
    ''' Converts an Excel range to a structured string representation.
    ''' </summary>
    ''' <param name="CellRange">The Excel range to convert.</param>
    ''' <param name="IncludeFormulas">Whether to include cell formulas in the output.</param>
    ''' <param name="DoColor">Whether to include font and background color information.</param>
    ''' <param name="TargetWorksheet">Optional worksheet to use if CellRange is Nothing.</param>
    ''' <returns>Formatted string containing cell values, formulas, comments, validation options, and optional colors.</returns>
    Public Function ConvertRangeToString(
                    ByVal CellRange As Excel.Range,
                    ByVal IncludeFormulas As Boolean,
                    Optional ByVal DoColor As Boolean = False,
                    Optional ByVal TargetWorksheet As Microsoft.Office.Interop.Excel.Worksheet = Nothing,
                    Optional ByVal IncludeChatLayout As System.Boolean = False,
                    Optional ByVal allowList As System.Func(Of Microsoft.Office.Interop.Excel.Range, System.Boolean) = Nothing
                    ) As String

        If IncludeChatLayout AndAlso CellRange IsNot Nothing AndAlso CellRange.Areas.Count > 1 Then
            Dim sections As New System.Text.StringBuilder()
            For Each part As Microsoft.Office.Interop.Excel.Range In CellRange.Areas
                sections.AppendLine(ConvertRangeToString(part, IncludeFormulas, DoColor, TargetWorksheet, True, allowList))
            Next
            Return sections.ToString()
        End If
        If CellRange Is Nothing AndAlso TargetWorksheet Is Nothing Then Return System.String.Empty
        Dim app As Microsoft.Office.Interop.Excel.Application = Globals.ThisAddIn.Application
        Dim splash As SplashScreen = Nothing
        Dim origWb As Microsoft.Office.Interop.Excel.Workbook = Nothing
        Dim origWs As Microsoft.Office.Interop.Excel.Worksheet = Nothing
        Dim settings As CommandExcelState = Nothing
        Dim lockInfo As LiftlockInfo = Nothing
        Dim readSheet As Microsoft.Office.Interop.Excel.Worksheet = Nothing
        Dim sb As New System.Text.StringBuilder()
        Dim failure As System.Exception = Nothing
        Try
            If Not IncludeChatLayout Then
                splash = New SplashScreen("Gathering the content from your worksheet...")
                splash.Show()
                splash.Refresh()
                settings = New CommandExcelState(app)
                If TargetWorksheet IsNot Nothing Then
                    origWb = app.ActiveWorkbook
                    origWs = TryCast(app.ActiveSheet, Microsoft.Office.Interop.Excel.Worksheet)
                    DirectCast(TargetWorksheet.Parent, Microsoft.Office.Interop.Excel.Workbook).Activate()
                    TargetWorksheet.Activate()
                End If
                settings.Pause()
            End If
            If CellRange Is Nothing Then CellRange = TargetWorksheet.UsedRange
            readSheet = If(TargetWorksheet, CellRange.Worksheet)
            If Not IncludeChatLayout Then lockInfo = TryLiftProtection(readSheet)
            Dim formats As ChatLayout.FormatMap = If(IncludeChatLayout, New ChatLayout.FormatMap(), Nothing)
            If TargetWorksheet IsNot Nothing Then
                sb.AppendLine($"From Worksheet: {TargetWorksheet.Name}, File: {CType(TargetWorksheet.Parent, Microsoft.Office.Interop.Excel.Workbook).FullName}")
            Else
                sb.AppendLine($"From Worksheet {CellRange.Worksheet.Name}, File {CType(CellRange.Worksheet.Parent, Microsoft.Office.Interop.Excel.Workbook).FullName}")
            End If
            Dim firstRow As System.Int32 = If(IncludeChatLayout, CellRange.Row, 0)
            Dim firstColumn As System.Int32 = If(IncludeChatLayout, CellRange.Column, 0)
            Dim rawVals As Object = CellRange.Value2
            Dim vals(,) As Object

            If TypeOf rawVals Is Object(,) Then
                vals = CType(rawVals, Object(,))
            Else
                ReDim vals(0, 0)
                vals(0, 0) = rawVals
            End If

            Dim rowLB As Integer = vals.GetLowerBound(0)
            Dim rowUB As Integer = vals.GetUpperBound(0)
            Dim colLB As Integer = vals.GetLowerBound(1)
            Dim colUB As Integer = vals.GetUpperBound(1)

            For r As Integer = rowLB To rowUB
                For c As Integer = colLB To colUB
                    Dim raw = vals(r, c)

                    Dim relativeRow As Integer = r - rowLB + 1
                    Dim relativeCol As Integer = c - colLB + 1
                    Dim cell As Excel.Range = CType(CellRange.Cells(relativeRow, relativeCol), Excel.Range)
                    Dim addr As String = cell.Address(False, False)
                    If formats IsNot Nothing Then
                        formats.Capture(cell, addr, firstRow + relativeRow - 1, firstColumn + relativeCol - 1,
                                        relativeRow = 1, relativeCol = 1)
                    End If

                    Dim shouldProcess As Boolean = False
                    Dim hasCustomFontColor As Boolean = False
                    Dim hasCustomFillColor As Boolean = False

                    If raw IsNot Nothing Then
                        shouldProcess = True
                    End If

                    If Not shouldProcess AndAlso cell.Comment IsNot Nothing Then
                        shouldProcess = True
                    End If

                    If Not shouldProcess Then
                        Try
                            Dim tc = CommentView.OptionalMember(cell, "CommentThreaded")
                            If tc IsNot Nothing Then shouldProcess = True
                        Catch ex As COMException When ex.ErrorCode = &H800A03EC
                        End Try
                    End If

                    If Not shouldProcess Then
                        Try
                            If cell.Validation.Type = Excel.XlDVType.xlValidateList Then
                                shouldProcess = True
                            End If
                        Catch
                        End Try
                    End If

                    If DoColor Then
                        Try
                            hasCustomFontColor = (CLng(cell.Font.ColorIndex) <> CLng(Excel.XlColorIndex.xlColorIndexAutomatic))
                        Catch
                        End Try

                        Try
                            hasCustomFillColor = (CLng(cell.Interior.ColorIndex) <> CLng(Excel.XlColorIndex.xlColorIndexNone))
                        Catch
                        End Try
                    End If

                    If Not shouldProcess AndAlso DoColor AndAlso (hasCustomFontColor OrElse hasCustomFillColor) Then
                        shouldProcess = True
                    End If

                    If shouldProcess Then

                        Try
                            sb.AppendLine($"Cell {addr} has")
                            sb.AppendLine($"- Value {raw}")
                            If IncludeChatLayout AndAlso raw IsNot Nothing Then
                                Try
                                    Dim shown As System.String = System.Convert.ToString(cell.Text)
                                    If shown <> System.Convert.ToString(raw) Then sb.AppendLine("- Displayed text " & shown)
                                Catch ex As System.Runtime.InteropServices.COMException
                                    System.Diagnostics.Debug.WriteLine("Excel chat displayed text " & addr & ": " & ex.Message)
                                End Try
                            End If

                            If IncludeFormulas AndAlso CBool(cell.HasFormula) Then
                                Dim f As String = String.Empty
                                Try
                                    f = cell.Formula2.ToString()
                                Catch comEx As System.Runtime.InteropServices.COMException _
                                When comEx.ErrorCode = &H800A03EC
                                    f = cell.Formula.ToString()
                                End Try
                                sb.AppendLine($"- Formula {If(String.IsNullOrEmpty(f), "none", f)}")
                            End If

                            Try
                                Dim annotations = CommentView.Read(cell)
                                If annotations IsNot Nothing Then sb.AppendLine("- Annotations " & annotations.Describe())
                            Catch ex As System.Runtime.InteropServices.COMException
                                System.Diagnostics.Trace.WriteLine("ExcelChat.ReadAnnotation " & ex.HResult.ToString("X8"))
                                sb.AppendLine("- Comment details unavailable.")
                            End Try

                            Try
                                Dim hasList As Boolean
                                Try
                                    hasList = (cell.Validation.Type = Excel.XlDVType.xlValidateList)
                                Catch comEx As COMException When comEx.ErrorCode = &H800A03EC
                                    hasList = False
                                End Try

                                If hasList Then AppendDropdown(sb, cell, IncludeChatLayout, allowList)
                            Catch ex As System.Exception
                                sb.AppendLine($"- Error reading dropdown {ex.Message}")
                            End Try

                            If DoColor Then
                                If hasCustomFontColor Then
                                    Try
                                        Dim fc As System.Drawing.Color = System.Drawing.ColorTranslator.FromOle(CInt(cell.Font.Color))
                                        sb.AppendLine($"- FontColor #{fc.R:X2}{fc.G:X2}{fc.B:X2} (rgb {fc.R},{fc.G},{fc.B})")
                                    Catch
                                        sb.AppendLine($"- FontColor {cell.Font.Color}")
                                    End Try
                                End If

                                If hasCustomFillColor Then
                                    Try
                                        Dim bc As System.Drawing.Color = System.Drawing.ColorTranslator.FromOle(CInt(cell.Interior.Color))
                                        sb.AppendLine($"- BackgroundColor #{bc.R:X2}{bc.G:X2}{bc.B:X2} (rgb {bc.R},{bc.G},{bc.B})")
                                    Catch
                                        sb.AppendLine($"- BackgroundColor {cell.Interior.Color}")
                                    End Try
                                End If
                            End If

                            sb.AppendLine(New String("-"c, 5))

                        Catch ex As System.Runtime.InteropServices.COMException _
                        When ex.ErrorCode = &H800A03EC
                            sb.AppendLine($"- COM-Error in Cell {addr} {ex.Message}")
                        Catch ex As System.Exception
                            sb.AppendLine($"- Error in Cell {addr} {ex.Message}")
                        Finally
                            Marshal.ReleaseComObject(cell)
                        End Try
                    ElseIf IncludeChatLayout Then
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(cell)
                    End If
                Next
            Next
            If formats IsNot Nothing Then formats.AppendTo(sb)

        Catch ex As System.Exception
            failure = ex
            Throw
        Finally
            If Not IncludeChatLayout Then
                Dim errors As New System.Collections.Generic.List(Of System.String)()
                If lockInfo.WasUnprotected Then
                    CommandExcelState.Cleanup(errors, "worksheet protection", Sub() ReprotectWorksheet(readSheet, lockInfo, True))
                End If
                If origWb IsNot Nothing Then CommandExcelState.Cleanup(errors, "workbook", Sub() origWb.Activate())
                If origWs IsNot Nothing Then CommandExcelState.Cleanup(errors, "worksheet", Sub() origWs.Activate())
                If settings IsNot Nothing Then settings.Restore(errors, False)
                If splash IsNot Nothing Then CommandExcelState.Cleanup(errors, "progress window", Sub() splash.Close())
                If errors.Count > 0 Then
                    Throw New System.InvalidOperationException("Excel could not restore " & System.String.Join(", ", errors) &
                        ". Check the original worksheet." & If(failure Is Nothing, "", " " & failure.Message), failure)
                End If
            End If
        End Try

        Return sb.ToString()
    End Function

    Private Function ShouldPreviewCellDiff(selectedRange As Excel.Range, doRange As Boolean) As Boolean
        If doRange OrElse selectedRange Is Nothing Then Return False

        Try
            Dim selectedCellCount As Integer = System.Convert.ToInt32(selectedRange.Cells.Count)
            Return selectedCellCount >= 1 AndAlso selectedCellCount <= 10
        Catch
            Return False
        End Try
    End Function

    Private Function ShowCellDiffPreview(
        cell As Excel.Range,
        originalText As String,
        revisedText As String,
        cellKind As String,
        itemIndex As Integer,
        itemCount As Integer
    ) As Integer

        Dim diffMarkup As String = BuildInlineDiffMarkup(originalText, revisedText)

        If String.IsNullOrWhiteSpace(diffMarkup) Then
            Return 1
        End If

        Dim previewBody As String =
            $"Worksheet: {cell.Worksheet.Name}" & vbCrLf &
            $"Cell: {cell.Address(False, False)}" & vbCrLf &
            $"Item: {itemIndex} of {itemCount}" & vbCrLf &
            $"Type: {cellKind}" & vbCrLf & vbCrLf &
            diffMarkup

        Dim rtfContent As String = ConvertMarkupToRTF(previewBody)

        Return ShowRTFCustomMessageBox(
            rtfContent,
            header:=$"{AN} - Review Changes",
            RestoreWindow:=True,
            okButtonText:="Accept",
            secondaryButtonText:="Skip cell")
    End Function

    Private Function AskWhetherToShowCellDiffPreview(selectedRange As Excel.Range, doRange As Boolean) As Boolean
        If doRange OrElse selectedRange Is Nothing Then Return False

        Dim selectedCellCount As Integer

        Try
            selectedCellCount = System.Convert.ToInt32(selectedRange.Cells.Count)
        Catch
            Return False
        End Try

        Dim answer As Integer =
            ShowCustomYesNoBox(
                $"You selected {selectedCellCount} cell(s). Do you want {AN} to show a deltabefore each changed cell is applied?" & vbCrLf & vbCrLf &
                "If you choose Yes, a review window will appear for each changed cell, one after another.",
                "Yes, show delta",
                "No, apply directly",
                $"{AN} - Cell Delta Preview")

        Return answer = 1
    End Function


End Class