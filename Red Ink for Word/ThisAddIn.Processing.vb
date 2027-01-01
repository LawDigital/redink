' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: ThisAddIn.Processing.vb
' Purpose: Drives the Red Ink for Word text-processing pipeline, including selection
'          validation, chunk iteration, formatting capture/restoration, LLM invocation,
'          and routing AI output into Word, panes, clipboard, bubbles, podcasts, slides,
'          and chart/diagram outputs. Surgical tracked-change patching is implemented in
'          `ThisAddIn.Processing.SurgicalInsert.vb`.
'
' Responsibilities:
'  - Validate the active selection, story context, and processing prerequisites.
'  - Open undo scopes, normalize working ranges, and iterate chunked processing flows.
'  - Extract and restore formatting, HTML/Markdown content, fields, and list/paragraph state.
'  - Build prompts, enforce token/model constraints, and post-process LLM responses.
'  - Route output to in-place replacement, clipboard panes, new documents, bubbles,
'    podcast scripts, slide decks, and chart/diagram generation.
'  - Dispatch non-main-story processing to specialized comment, footnote, and endnote handlers.
'
' Architecture:
'  - `ProcessSelectedText` is the main orchestration entry point for validation, undo handling,
'    story-aware branching, and delegation to downstream processing routines.
'  - Core processing keeps formatting and structural state stable while coordinating prompt,
'    response, and insertion workflows across chunked selections; Markdown insertion preserves
'    literal backslash text, keeps serialized Word-element placeholders opaque through every
'    Markdown/LaTeX/HTML stage, and delegates bounded LaTeX normalization to the shared HTML pipeline.
'  - Markup orchestration remains in this file, while the surgical diff/apply engine is split
'    into `ThisAddIn.Processing.SurgicalInsert.vb`.
'  - Chart/diagram output cleans returned draw.io XML, persists `.drawio` files, and supports
'    embedded diagrams.net editing through `DrawioEditorForm`.
'
' External Dependencies:
'  - Microsoft.Office.Interop.Word for document automation and story navigation.
'  - SharedLibrary.SharedMethods for UI, prompt construction, LLM access, and formatting utilities.
'  - DiffPlex for inline diff-based markup helpers.
'  - Markdig, HtmlAgilityPack, DocumentFormat.OpenXml, and MarkdownToRtfConverter for content conversion.
'  - Microsoft.Web.WebView2 (via `DrawioEditorForm`) for embedded diagrams.net editor hosting.
' =============================================================================

Option Explicit On
Option Strict Off

Imports System.Diagnostics
Imports System.Runtime.InteropServices
Imports System.Text.RegularExpressions
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Windows.Forms
Imports DiffPlex
Imports DiffPlex.DiffBuilder
Imports DiffPlex.DiffBuilder.Model
Imports DocumentFormat.OpenXml
Imports Markdig
Imports Microsoft.Office.Interop.Word
Imports SharedLibrary.SharedLibrary
Imports SharedLibrary.SharedLibrary.SharedMethods
Imports SLib = SharedLibrary.SharedLibrary.SharedMethods

Partial Public Class ThisAddIn

    Private _wordProcessingCleanupGeneration As System.Int64

    ''' <summary>
    ''' P/Invoke to enable or disable a window handle.
    ''' </summary>
    ''' <param name="hWnd">Window handle.</param>
    ''' <param name="bEnable">True to enable, False to disable.</param>
    ''' <returns>True if the window was previously enabled.</returns>
    <System.Runtime.InteropServices.DllImport("user32.dll", SetLastError:=True)>
    Private Shared Function EnableWindow(hWnd As System.IntPtr, bEnable As System.Boolean) As System.Boolean
    End Function

    ''' <summary>
    ''' P/Invoke to check whether a window handle is enabled.
    ''' </summary>
    ''' <param name="hWnd">Window handle.</param>
    ''' <returns>True if enabled, False otherwise.</returns>
    <System.Runtime.InteropServices.DllImport("user32.dll", SetLastError:=True)>
    Private Shared Function IsWindowEnabled(hWnd As System.IntPtr) As System.Boolean
    End Function

    ' ProcessSelectedText Parameters:
    ' - SysCommand: A string command to be processed.
    ' - CheckMaxToken: Boolean flag to check the maximum token limit.
    ' - KeepFormat: Boolean flag to maintain the formatting of the text.
    ' - ParaFormatInline: Boolean flag to format paragraphs inline.
    ' - InPlace: Boolean flag to indicate that the output should replace the selected text.
    ' - DoMarkup: Boolean flag to indicate that the output should be provided as a markup of the selected text.
    ' - MarkupMethod: Integer to indicate the markup method to be used: 1 = Word, 2 = Diff Surgical, 3 = DiffW, 4 = Regex, 5 = Diff Surgical (no sentence collapsing), 6 = Diff Legacy
    ' - PutInClipboard: Boolean flag to output the processed text in the clipboard.
    ' - PutInBubbles: Boolean flag to output the processed text in bubbles
    ' - SelectionMandatory: Boolean flag to enforce text selection before processing.
    ' - UseSecondAPI: Boolean flag to decide if a secondary API should be utilized.
    ' - FormattingCap: Number indicating the maximum number of characters for preserving format
    ' - DoTPMarkup: Boolean flag to indicate that markups in the output should marked.
    ' - TPMarkupname: String containing the user of whom the tags will be marked, if any.
    ' - CreatePodcast: Boolean flag to indicate that the output should be used to create a podcast.
    ' - FileObject: String containing the file path to the object to be added to the LLM request if supported by the API.
    ' - DoPane: Boolean flag to indicate that the output should be shown in a pane.
    ' - WithRevisions: Boolean flag to indicate that the input should contain Word revisions.
    ' - ChunkSize: Integer indicating how many paragraphs should be processed at once.
    ' - NoFormatAndFieldSaving: Boolean flag to indicate that no standard formatting/field saving should be applied to the selected text.
    ' - DoNewDoc: Boolean flag to indicate that the output should be placed in a new document.
    ' - SlideDeck: String containing the file path to the PowerPoint deck to be created or modified.
    ' - AddDocs: Boolean flag indicating whether insertdocs should be added
    ' - DoMyStyle: Boolean flag whether MyStyleInsert shall be used
    ' - DoBubblesExtract: Boolean flag whether text shall be extracted from bubbles
    ' - DoPushback: Boolean flag whether a pushback to bubbles shall be done
    ' - SelectedTools: List of ModelConfig indicating the tools selected for tooling runs

    ''' <summary>
    ''' Stores paragraph-level style, font, list, alignment, and spacing information for reapplication after text processing.
    ''' </summary>
    Structure ParagraphFormatStructure
        Dim Style As Word.Style
        Dim FontName As String
        Dim FontSize As Nullable(Of Integer)
        Dim FontBold As Nullable(Of Integer)  ' 1=True, 0=False, Nothing=keep
        Dim FontItalic As Nullable(Of Integer)
        Dim FontUnderline As Nullable(Of Word.WdUnderline)
        Dim FontColor As Nullable(Of Long)

        Dim ListType As Word.WdListType
        Dim ListTemplate As Word.ListTemplate
        Dim ListLevel As Integer
        Dim ListNumber As Integer
        Dim HasListFormat As Boolean

        Dim Alignment As Word.WdParagraphAlignment

        ' Line spacing + rules
        Dim LineSpacingRule As Word.WdLineSpacing
        Dim LineSpacing As Single

        ' Spacing before/after (values and auto flags)
        Dim SpaceBeforeAuto As Boolean
        Dim SpaceAfterAuto As Boolean
        Dim SpaceBefore As Single
        Dim SpaceAfter As Single

        ' Additional flags affecting spacing behavior
        Dim NoSpaceBetweenParagraphsOfSameStyle As Boolean
        Dim DisableLineHeightGrid As Boolean
    End Structure

    Structure ParagraphListFormatSnapshot
        Dim HasListFormat As System.Boolean
        Dim ListTemplate As Microsoft.Office.Interop.Word.ListTemplate
        Dim ListLevel As System.Int32
        Dim ListValue As System.Int32
        Dim ListStartAt As System.Int32
    End Structure

    ''' <summary>
    ''' Module-level array holding paragraph format snapshots for the current selection.
    ''' </summary>
    Dim paragraphFormat() As ParagraphFormatStructure

    ''' <summary>
    ''' Count of paragraphs in the current selection snapshot.
    ''' </summary>
    Dim paraCount As Integer

    ''' <summary>
    ''' Tracks whether the user has pressed Esc during the current table-processing batch.
    ''' Set by the background Esc-poll thread and cleared when the user chooses to continue.
    ''' </summary>
    Private _tableAbortRequested As Boolean = False

    ''' <summary>
    ''' Signals the background Esc-poll thread to stop.
    ''' </summary>
    Private _tableEscPollStop As Boolean = False

    ''' <summary>
    ''' Reference to the background Esc-poll thread (if running).
    ''' </summary>
    Private _tableEscPollThread As System.Threading.Thread = Nothing

    ''' <summary>
    ''' Starts a background thread that continuously polls the Esc key for the duration of a
    ''' table-processing batch and latches <see cref="_tableAbortRequested"/> when pressed.
    ''' Polling in the background (rather than a one-shot check) reliably catches the same Esc
    ''' keystroke that cancels the currently running per-cell LLM call.
    ''' </summary>
    Private Sub StartTableEscPoll()
        _tableAbortRequested = False
        _tableEscPollStop = False

        _tableEscPollThread = New System.Threading.Thread(
            Sub()
                Dim escLatched As Boolean = False
                While Not _tableEscPollStop
                    System.Threading.Thread.Sleep(100)
                    Dim state As Integer = GetAsyncKeyState(VK_ESCAPE)
                    If (state And &H8000) <> 0 Then
                        ' Debounce: require a key release before latching again.
                        If Not escLatched Then
                            escLatched = True
                            _tableAbortRequested = True
                        End If
                    Else
                        escLatched = False
                    End If
                End While
            End Sub)
        _tableEscPollThread.IsBackground = True
        _tableEscPollThread.Start()
    End Sub

    ''' <summary>
    ''' Stops the background Esc-poll thread started by <see cref="StartTableEscPoll"/>.
    ''' </summary>
    Private Sub StopTableEscPoll()
        _tableEscPollStop = True
        _tableEscPollThread = Nothing
    End Sub

    ''' <summary>
    ''' When an Esc abort has been latched, asks the user whether to abort the entire batch or
    ''' continue with the remaining cells and text sections. Returns True only when the user
    ''' confirms aborting the whole process.
    ''' </summary>
    ''' <returns>True if the user chose to abort the entire process; otherwise False.</returns>
    Private Function ConfirmAbortIfRequested() As Boolean
        System.Windows.Forms.Application.DoEvents()

        If Not _tableAbortRequested Then Return False

        Dim answer As Integer = ShowCustomYesNoBox(
            "Processing was interrupted (Esc). Do you want to abort the entire table processing, or continue with the remaining cells and text sections?",
            "Abort everything",
            "Continue",
            $"{AN} Table Processing")

        If answer = 2 Then
            ' User chose to continue: clear the latched abort and resume.
            _tableAbortRequested = False
            Return False
        End If

        ' Any other choice (Abort or window closed) aborts the whole process.
        _tableAbortRequested = True
        Return True
    End Function

    ''' <summary>
    ''' Entry point for processing selected text. Validates prerequisites (system prompt, selection), opens an undo scope,
    ''' handles table-aware processing (cell-by-cell or whole table), and delegates to TrueProcessSelectedText.
    ''' </summary>
    ''' <param name="SysCommand">System prompt for the LLM.</param>
    ''' <param name="CheckMaxToken">Whether to check token limits.</param>
    ''' <param name="KeepFormat">Preserve HTML formatting.</param>
    ''' <param name="ParaFormatInline">Include inline paragraph format markers.</param>
    ''' <param name="InPlace">Replace selection in place.</param>
    ''' <param name="DoMarkup">Generate markup comparing original and new text.</param>
    ''' <param name="MarkupMethod">1=Word compare, 2=Diff, 3=DiffWindow, 4=Regex.</param>
    ''' <param name="PutInClipboard">Place result in clipboard.</param>
    ''' <param name="PutInBubbles">Place result as Word comments (bubbles).</param>
    ''' <param name="SelectionMandatory">Require text selection before processing.</param>
    ''' <param name="UseSecondAPI">Use secondary API configuration.</param>
    ''' <param name="FormattingCap">Character limit for format preservation.</param>
    ''' <param name="DoTPMarkup">Mark revisions for a specific author.</param>
    ''' <param name="TPMarkupname">Author name for revision filtering.</param>
    ''' <param name="CreatePodcast">Generate podcast script output.</param>
    ''' <param name="FileObject">File path for additional LLM input.</param>
    ''' <param name="DoPane">Show result in a pane.</param>
    ''' <param name="ChunkSize">Paragraph chunk size for iteration.</param>
    ''' <param name="NoFormatAndFieldSaving">Skip format/field saving.</param>
    ''' <param name="DoNewDoc">Place result in a new document.</param>
    ''' <param name="SlideDeck">PowerPoint deck path for slide generation.</param>
    ''' <param name="AddDocs">Include insertdocs content.</param>
    ''' <param name="DoMyStyle">Use MyStyle insertion.</param>
    ''' <param name="DoBubblesExtract">Extract text from bubbles.</param>
    ''' <param name="DoPushback">Reply to bubbles.</param>
    ''' <param name="SelectedTools">Tools selected for Tooling</param>
    ''' <param name="DoChart">Create a chart (0 = none, 1 = normal, 2 = webapp)</param>
    ''' <param name="DoShowModel">Include model name in the output</param>
    ''' <returns>Empty string on completion.</returns>
    Public Async Function ProcessSelectedText(
     SysCommand As String,
     CheckMaxToken As Boolean,
     KeepFormat As Boolean,
     ParaFormatInline As Boolean,
     InPlace As Boolean,
     DoMarkup As Boolean,
     MarkupMethod As Integer,
     PutInClipboard As Boolean,
     PutInBubbles As Boolean,
     SelectionMandatory As Boolean,
     UseSecondAPI As Boolean,
     FormattingCap As Integer,
     Optional DoTPMarkup As Boolean = False,
     Optional TPMarkupname As String = "",
     Optional CreatePodcast As Boolean = False,
     Optional FileObject As String = "",
     Optional DoPane As Boolean = False,
     Optional ChunkSize As Integer = 0,
     Optional NoFormatAndFieldSaving As Boolean = False,
     Optional DoNewDoc As Boolean = False,
     Optional SlideDeck As String = "",
     Optional AddDocs As Boolean = False,
     Optional DoMyStyle As Boolean = False,
     Optional DoBubblesExtract As Boolean = False,
     Optional DoPushback As Boolean = False,
     Optional SelectedTools As List(Of ModelConfig) = Nothing,
     Optional DoChart As Integer = 0,
     Optional DoShowModel As Boolean = False,
     Optional TargetReplyCommentIndex As System.Int32 = 0) As Task(Of String)
        Await EnsureUIThread()


        Dim application As Word.Application = Globals.ThisAddIn.Application
        Dim selection As Microsoft.Office.Interop.Word.Selection = application.Selection

        If SysCommand = "" Then
            ShowCustomMessageBox("The (system-)prompt for the LLM is missing.")
            Return ""
        End If

        Try
            ' Route comment-bubble selections to a comment pipeline

            Dim activeComment As Word.Comment = Nothing
            If TryResolveActiveComment(selection, activeComment) Then
                Dim bubbleSel As Word.Range = Nothing

                Try
                    If selection.StoryType = Word.WdStoryType.wdCommentsStory Then
                        bubbleSel = selection.Range.Duplicate
                    ElseIf activeComment IsNot Nothing Then
                        bubbleSel = activeComment.Range.Duplicate
                    End If
                Catch
                    bubbleSel = Nothing
                End Try

                Dim uiResultAfterAwait336 = Await ProcessSelectedTextInActiveCommentBubble(
                        SysCommand,
                        CheckMaxToken,
                        bubbleSel,
                        UseSecondAPI:=UseSecondAPI,
                        SelectionMandatory:=SelectionMandatory,
                        FileObject:=FileObject,
                        DoMarkup:=DoMarkup,
                        MarkupMethod:=MarkupMethod
                    )
                Await EnsureUIThread()
                Return uiResultAfterAwait336
            End If


            'If selection IsNot Nothing AndAlso selection.StoryType = Word.WdStoryType.wdCommentsStory Then
            'Dim bubbleSel As Word.Range = Nothing
            'Try
            'bubbleSel = selection.Range.Duplicate
            'Catch
            'bubbleSel = Nothing
            'End Try


            'Return Await ProcessSelectedTextInActiveCommentBubble(
            'SysCommand,
            'CheckMaxToken,
            'bubbleSel,
            'UseSecondAPI:=UseSecondAPI,
            'SelectionMandatory:=SelectionMandatory,
            'FileObject:=FileObject
            '                   )
            'End If

            If selection IsNot Nothing AndAlso
       (selection.StoryType = Word.WdStoryType.wdFootnotesStory OrElse
        selection.StoryType = Word.WdStoryType.wdEndnotesStory) Then

                Dim uiResultAfterAwait372 = Await ProcessSelectedTextInActiveFootnote(
                            SysCommand,
                            CheckMaxToken,
                            UseSecondAPI,
                            SelectionMandatory,
                            FileObject
                        )
                Await EnsureUIThread()
                Return uiResultAfterAwait372
            End If

            If selection.Type = WdSelectionType.wdSelectionIP And SelectionMandatory Then
                ShowCustomMessageBox("Please select the text to be processed.")
                Return ""
            End If

            Using New WordUndoScope(application, $"{AN} Changes")

                If selection.Type = WdSelectionType.wdSelectionIP Or selection.Tables.Count = 0 Or PutInClipboard Or PutInBubbles Or DoPushback Then

                    Dim Result = Await TrueProcessSelectedText(SysCommand, CheckMaxToken, KeepFormat, ParaFormatInline, InPlace, DoMarkup, MarkupMethod, PutInClipboard, PutInBubbles, SelectionMandatory, UseSecondAPI, FormattingCap, DoTPMarkup, TPMarkupname, CreatePodcast, FileObject, DoPane, ChunkSize, NoFormatAndFieldSaving, DoNewDoc, SlideDeck, AddDocs, DoMyStyle, DoBubblesExtract, False, DoPushback, SelectedTools, DoChart, DoShowModel,
                        TargetReplyCommentIndex:=TargetReplyCommentIndex)
                    Await EnsureUIThread()

                Else

                    Dim userdialog As Integer = ShowCustomYesNoBox($"Your text contains tables. Shall each text section and each cell content be processed separately to avoid the table falling apart? This will take more time{If(SelectedAlternateModels IsNot Nothing, " and be done only with the initially selected model", "")}." & If(ChunkSize > 0, $" Your '(iterate)' parameter will apply only outside the tables.", "") & If(DoMarkup And MarkupMethod <> 2, " For the markup, the Diff markup will be used instead of the markup method choosen by you.", "") & " If you want to abort, close this window.", "No", "Yes, process each cell individually", $"{AN} Table Processing")

                    If userdialog = 0 Then Return ""

                    If userdialog = 2 Then

                        _tableAbortRequested = False

                        SelectedAlternateModels = Nothing

                        MarkupMethod = 2

                        Dim selRange As Range = selection.Range
                        Dim docTables As Tables = selRange.Tables

                        Dim isEntirelyWithinTable As Boolean = False
                        Dim isWholeTable As Boolean = False
                        Dim isPartialTableSelection As Boolean = False

                        If selection.Tables.Count = 1 Then
                            Dim tbl As Microsoft.Office.Interop.Word.Table = selRange.Tables(1)
                            Dim tblRange As Range = tbl.Range

                            ' Check if the selection is entirely within the table boundaries.
                            isEntirelyWithinTable = (selRange.Start >= tblRange.Start AndAlso selRange.End <= tblRange.End)

                            ' Get trimmed texts. Adjust the characters to trim as needed.
                            Dim selText As String = selRange.Text.Trim(vbCr, vbLf, " "c)
                            Dim tblText As String = tblRange.Text.Trim(vbCr, vbLf, " "c)

                            ' Compare the texts. If they differ, then the selection is not the whole table.
                            isWholeTable = (selText = tblText)

                            ' If the selection is fully contained in the table but does not equal the entire table's text,
                            ' then it is entirely within the table but is only a part of it.
                            If isEntirelyWithinTable AndAlso Not isWholeTable Then
                                isPartialTableSelection = True
                            End If
                        End If

                        If isEntirelyWithinTable Or isWholeTable Then

                            Dim sel As Word.Selection = application.Selection
                            Dim selCRange As Word.Range = sel.Range

                            StartTableEscPoll()

                            Try
                                ' Loop only the cells the user actually selected
                                For Each cell As Word.Cell In sel.Cells

                                    ' Allow the user to abort the entire process
                                    If ConfirmAbortIfRequested() Then Exit For

                                    ' Make a working copy of the cell's range, minus its end-of-cell marker
                                    Dim cellRange As Word.Range = cell.Range.Duplicate
                                    cellRange.End -= 1

                                    ' Compute the overlap of selRange & cellRange
                                    Dim intersection As Word.Range = selCRange.Duplicate
                                    intersection.Start = System.Math.Max(cellRange.Start, selCRange.Start)
                                    intersection.End = System.Math.Min(cellRange.End, selCRange.End)

                                    ' If there is any overlap and actual text, process only that text
                                    If intersection.Start < intersection.End AndAlso Not String.IsNullOrWhiteSpace(intersection.Text) Then
                                        ' Keep UI responsive
                                        System.Windows.Forms.Application.DoEvents()

                                        ' Show exactly what's being processed
                                        intersection.Select()

                                        ' Async processing call
                                        Dim result = Await TrueProcessSelectedText(
                                            SysCommand, CheckMaxToken, KeepFormat, ParaFormatInline,
                                            InPlace, DoMarkup, MarkupMethod, PutInClipboard,
                                            PutInBubbles, SelectionMandatory, UseSecondAPI,
                                            FormattingCap, DoTPMarkup, TPMarkupname, False,
                                            FileObject, DoPane, 0, NoFormatAndFieldSaving, DoNewDoc, "", AddDocs, DoMyStyle, DoBubblesExtract, True, SelectedTools:=SelectedTools)
                                        Await EnsureUIThread()

                                        ' If the cell was cancelled with Esc, offer to abort the whole process
                                        If ConfirmAbortIfRequested() Then Exit For

                                        ' Throttle so Word doesn't lock up
                                        Await System.Threading.Tasks.Task.Delay(50)
                                        Await EnsureUIThread()
                                    End If
                                Next
                            Finally
                                StopTableEscPoll()
                            End Try

                        Else

                            ' Sort tables by their start positions in the selection
                            Dim tableList As New List(Of Microsoft.Office.Interop.Word.Table)
                            For i As Integer = 1 To docTables.Count
                                tableList.Add(docTables(i))
                            Next
                            tableList.Sort(Function(t1, t2) t1.Range.Start.CompareTo(t2.Range.Start))

                            Dim lastPos As Integer = selRange.Start

                            StartTableEscPoll()

                            Dim IsExit As Boolean = False

                            For Each tbl As Microsoft.Office.Interop.Word.Table In tableList

                                If ConfirmAbortIfRequested() Then
                                    IsExit = True
                                    Exit For
                                End If

                                Dim tblStart As Integer = tbl.Range.Start
                                Dim tblEnd As Integer = tbl.Range.End

                                ' Text chunk BEFORE the table
                                If tblStart > lastPos Then
                                    Dim textChunk As Range = selRange.Duplicate
                                    textChunk.Start = lastPos
                                    textChunk.End = tblStart - 1

                                    ' Double-check you haven't snagged any table content
                                    If textChunk.Tables.Count = 0 Then
                                        ' Also verify it's not empty
                                        If textChunk.Start < textChunk.End AndAlso Not String.IsNullOrWhiteSpace(textChunk.Text) Then
                                            textChunk.Select()
                                            Dim Result = Await TrueProcessSelectedText(SysCommand, CheckMaxToken, KeepFormat, ParaFormatInline, InPlace, DoMarkup, MarkupMethod, PutInClipboard, PutInBubbles, SelectionMandatory, UseSecondAPI, FormattingCap, DoTPMarkup, TPMarkupname, False, FileObject, DoPane, ChunkSize * -1, NoFormatAndFieldSaving, DoNewDoc, "", AddDocs, DoMyStyle, DoBubblesExtract, True, SelectedTools:=SelectedTools)
                                            Await EnsureUIThread()
                                            If ConfirmAbortIfRequested() Then
                                                IsExit = True
                                                Exit For
                                            End If
                                            Await System.Threading.Tasks.Task.Delay(50)
                                            Await EnsureUIThread()
                                        End If
                                    Else

                                        Do
                                            textChunk.Start += 1
                                        Loop While textChunk.Tables.Count <> 0 And Not textChunk.Start = textChunk.End

                                        If textChunk.Tables.Count = 0 AndAlso textChunk.Start < textChunk.End AndAlso Not String.IsNullOrWhiteSpace(textChunk.Text) Then
                                            textChunk.Select()
                                            Dim Result = Await TrueProcessSelectedText(SysCommand, CheckMaxToken, KeepFormat, ParaFormatInline, InPlace, DoMarkup, MarkupMethod, PutInClipboard, PutInBubbles, SelectionMandatory, UseSecondAPI, FormattingCap, DoTPMarkup, TPMarkupname, False, FileObject, DoPane, ChunkSize * -1, NoFormatAndFieldSaving, DoNewDoc, "", AddDocs, DoMyStyle, DoBubblesExtract, True, SelectedTools:=SelectedTools)
                                            Await EnsureUIThread()
                                            If ConfirmAbortIfRequested() Then
                                                IsExit = True
                                                Exit For
                                            End If
                                            Await System.Threading.Tasks.Task.Delay(50)
                                            Await EnsureUIThread()
                                        End If

                                    End If
                                End If

                                ' Process the table itself (cells)
                                For Each row As Microsoft.Office.Interop.Word.Row In tbl.Rows

                                    If ConfirmAbortIfRequested() Then
                                        IsExit = True
                                        Exit For
                                    End If

                                    For Each cell As Microsoft.Office.Interop.Word.Cell In row.Cells

                                        If ConfirmAbortIfRequested() Then
                                            IsExit = True
                                            Exit For
                                        End If

                                        Dim cellRange As Range = cell.Range
                                        cellRange.End -= 1  ' Exclude cell marker
                                        If cellRange.Start < cellRange.End AndAlso Not String.IsNullOrWhiteSpace(cellRange.Text) Then
                                            cellRange.Select()
                                            Dim Result = Await TrueProcessSelectedText(SysCommand, CheckMaxToken, KeepFormat, ParaFormatInline, InPlace, DoMarkup, MarkupMethod, PutInClipboard, PutInBubbles, SelectionMandatory, UseSecondAPI, FormattingCap, DoTPMarkup, TPMarkupname, False, FileObject, DoPane, 0, NoFormatAndFieldSaving, DoNewDoc, "", AddDocs, DoMyStyle, DoBubblesExtract, True, SelectedTools:=SelectedTools)
                                            Await EnsureUIThread()
                                            If ConfirmAbortIfRequested() Then
                                                IsExit = True
                                                Exit For
                                            End If
                                            Await System.Threading.Tasks.Task.Delay(50)
                                            Await EnsureUIThread()
                                        End If
                                    Next

                                    If IsExit Then Exit For
                                Next

                                If IsExit Then Exit For

                                ' Move lastPos to end of this table
                                lastPos = tblEnd + 1
                            Next

                            ' Text chunk AFTER the last table
                            If lastPos <= selRange.End And Not IsExit Then
                                Dim finalChunk As Range = selRange.Duplicate
                                finalChunk.Start = lastPos
                                finalChunk.End = selRange.End

                                If finalChunk.Tables.Count = 0 AndAlso finalChunk.Start < finalChunk.End Then

                                    finalChunk.Select()
                                    Dim text = selection.Text
                                    Dim Result = Await TrueProcessSelectedText(SysCommand, CheckMaxToken, KeepFormat, ParaFormatInline, InPlace, DoMarkup, MarkupMethod, PutInClipboard, PutInBubbles, SelectionMandatory, UseSecondAPI, FormattingCap, DoTPMarkup, TPMarkupname, False, FileObject, DoPane, ChunkSize * -1, NoFormatAndFieldSaving, DoNewDoc, "", AddDocs, DoMyStyle, DoBubblesExtract, True, SelectedTools:=SelectedTools)
                                    Await EnsureUIThread()
                                Else
                                    Do
                                        finalChunk.Start += 1
                                    Loop While finalChunk.Tables.Count <> 0 And Not finalChunk.Start = finalChunk.End

                                    finalChunk.End = selRange.End

                                    If finalChunk.Tables.Count = 0 AndAlso finalChunk.Start < finalChunk.End Then
                                        finalChunk.Select()
                                        Dim Result = Await TrueProcessSelectedText(SysCommand, CheckMaxToken, KeepFormat, ParaFormatInline, InPlace, DoMarkup, MarkupMethod, PutInClipboard, PutInBubbles, SelectionMandatory, UseSecondAPI, FormattingCap, DoTPMarkup, TPMarkupname, False, FileObject, DoPane, ChunkSize * -1, NoFormatAndFieldSaving, DoNewDoc, "", AddDocs, DoMyStyle, DoBubblesExtract, True, SelectedTools:=SelectedTools)
                                        Await EnsureUIThread()
                                    End If
                                End If
                            End If

                            StopTableEscPoll()
                        End If

                    ElseIf userdialog = 1 Then

                        Dim Result = Await TrueProcessSelectedText(SysCommand, CheckMaxToken, KeepFormat, ParaFormatInline, InPlace, DoMarkup, MarkupMethod, PutInClipboard, PutInBubbles, SelectionMandatory, UseSecondAPI, FormattingCap, DoTPMarkup, TPMarkupname, CreatePodcast, FileObject, DoPane, ChunkSize, NoFormatAndFieldSaving, DoNewDoc, SlideDeck, AddDocs, DoMyStyle, DoBubblesExtract, False, DoPushback, SelectedTools, DoChart, DoShowModel)
                        Await EnsureUIThread()

                    End If

                End If

                InsertDocs = ""

                If Not PutInClipboard Then
                    selection.Collapse(WdCollapseDirection.wdCollapseEnd)
                    selection.MoveStart(WdUnits.wdCharacter, 0)
                    selection.MoveEnd(WdUnits.wdCharacter, 0)
                End If

                Return ""

            End Using

        Catch ex As System.Exception When IsWordCommandCancellation(ex)
            LogWordCommandDiagnostic("ProcessSelectedText", "cancelled_by_user")
        Catch ex As System.Exception
            ReportWordCommandFailure("ProcessSelectedText", ex)
        End Try

        Return ""

    End Function

    ''' <summary>
    ''' Core processing routine. Iterates paragraphs in chunks, captures formatting, invokes the LLM,
    ''' applies post-processing, and routes output to the requested surface (pane, clipboard, doc, etc.).
    ''' </summary>
    ''' <param name="SysCommand">System prompt.</param>
    ''' <param name="CheckMaxToken">Check token limits.</param>
    ''' <param name="KeepFormat">Preserve HTML formatting.</param>
    ''' <param name="ParaFormatInline">Include inline paragraph format markers.</param>
    ''' <param name="InPlace">Replace selection in place.</param>
    ''' <param name="DoMarkup">Generate markup.</param>
    ''' <param name="MarkupMethod">1=Word, 2=Diff, 3=DiffWindow, 4=Regex.</param>
    ''' <param name="PutInClipboard">Place result in clipboard.</param>
    ''' <param name="PutInBubbles">Place result as Word comments.</param>
    ''' <param name="SelectionMandatory">Require text selection.</param>
    ''' <param name="UseSecondAPI">Use secondary API.</param>
    ''' <param name="FormattingCap">Character limit for format preservation.</param>
    ''' <param name="DoTPMarkup">Mark revisions for a specific author.</param>
    ''' <param name="TPMarkupname">Author name for revision filtering.</param>
    ''' <param name="CreatePodcast">Generate podcast script.</param>
    ''' <param name="FileObject">File path for additional LLM input.</param>
    ''' <param name="DoPane">Show result in a pane.</param>
    ''' <param name="ChunkSize">Paragraph chunk size.</param>
    ''' <param name="NoFormatAndFieldSaving">Skip format/field saving.</param>
    ''' <param name="DoNewDoc">Place result in a new document.</param>
    ''' <param name="SlideDeck">PowerPoint deck path.</param>
    ''' <param name="AddDocs">Include insertdocs.</param>
    ''' <param name="DoMyStyle">Use MyStyle.</param>
    ''' <param name="DoBubblesExtract">Extract from bubbles.</param>
    ''' <param name="InTable">Processing within table context.</param>
    ''' <param name="DoPushback">Reply to bubbles.</param>
    ''' <param name="SelectedTools">The tools selected for tooling runs</param>
    ''' <param name="DoChart">Create a chart (0 = none, 1 = normal, 2 = webapp)</param>
    ''' <param name="DoShowModel">Include model name in the output</param>
    ''' <returns>Empty string on completion.</returns>
    Private Async Function TrueProcessSelectedText(SysCommand As String,
       CheckMaxToken As Boolean,
       KeepFormat As Boolean,
       ParaFormatInline As Boolean,
       InPlace As Boolean,
       DoMarkup As Boolean,
       MarkupMethod As Integer,
       PutInClipboard As Boolean,
       PutInBubbles As Boolean,
       SelectionMandatory As Boolean,
       UseSecondAPI As Boolean,
       FormattingCap As Integer,
       Optional DoTPMarkup As Boolean = False,
       Optional TPMarkupname As String = "",
       Optional CreatePodcast As Boolean = False,
       Optional FileObject As String = "",
       Optional DoPane As Boolean = False,
       Optional ChunkSize As Integer = 0,
       Optional NoFormatAndFieldSaving As Boolean = False,
       Optional DoNewDoc As Boolean = False,
       Optional SlideDeck As String = "",
       Optional AddDocs As Boolean = False,
       Optional DoMyStyle As Boolean = False,
       Optional DoBubblesExtract As Boolean = False,
       Optional InTable As Boolean = False,
       Optional DoPushback As Boolean = False,
       Optional SelectedTools As List(Of ModelConfig) = Nothing,
       Optional DoChart As Integer = 0,
       Optional DoShowModel As Boolean = False,
       Optional onDocumentWriteback As System.Action(Of Microsoft.Office.Interop.Word.Range) = Nothing,
       Optional TargetReplyCommentIndex As System.Int32 = 0) As Task(Of String)
        Await EnsureUIThread()


        Dim application As Word.Application = Globals.ThisAddIn.Application
        Dim selection As Microsoft.Office.Interop.Word.Selection = application.Selection
        Dim currentdoc As Word.Document = selection.Document

        ' ===== Markup-method normalization =====
        ' Method 5 = "surgical diff without sentence-level collapsing": run the standard surgical
        ' path (method 2) but with sentence diffing disabled for this run. Method 6 = legacy diff.
        ' Every other markup method keeps sentence diffing at its default (enabled). Normalizing the
        ' ByVal MarkupMethod here lets the rest of the pipeline keep using its existing "= 2" checks.
        If DoMarkup Then
            If MarkupMethod = 5 Then
                SurgicalSentenceDiffEnabled = False
                MarkupMethod = 2
            Else
                SurgicalSentenceDiffEnabled = True
            End If
        End If

        Dim savedUiWindow As Word.Window = Nothing
        Dim savedUiSelection As Word.Range = Nothing

        Dim writebackRestoreWindow As Word.Window = Nothing
        Dim writebackRestoreSelection As Word.Range = Nothing
        Dim writebackOriginalScreenUpdating As Boolean = True
        Dim writebackFocusLeaseActive As Boolean = False
        Dim cleanupGeneration As System.Int64 = System.Threading.Interlocked.Increment(_wordProcessingCleanupGeneration)
        Dim cleanupHostToken As System.Threading.CancellationToken = HostWindowLifetimeToken
        Dim totalEndBm As Word.Bookmark = Nothing
        Dim nextStartBm As Word.Bookmark = Nothing

        Try
            savedUiWindow = application.ActiveWindow
            If application.Selection IsNot Nothing AndAlso application.Selection.Range IsNot Nothing Then
                savedUiSelection = application.Selection.Range.Duplicate
            End If
        Catch ex As Exception
            Debug.WriteLine($"Saving UI context failed: {ex.Message}")
        End Try


        ' ============= ENSURE WE'RE IN MAIN STORY WITHOUT CHANGING SELECTION =============
        Try
            If currentdoc IsNot Nothing AndAlso selection IsNot Nothing Then
                Dim currentStory As Word.WdStoryType = selection.StoryType

                ' Only act if we're NOT already in the main text story
                If currentStory <> Word.WdStoryType.wdMainTextStory Then
                    ' Force view back to print view to get out of special editing modes                    
                    currentdoc.ActiveWindow.View.Type = Microsoft.Office.Interop.Word.WdViewType.wdPrintView

                    ' Move to start of main document story without selecting anything
                    Dim mainStoryRange As Word.Range = currentdoc.StoryRanges(Word.WdStoryType.wdMainTextStory)
                    mainStoryRange.Collapse(Word.WdCollapseDirection.wdCollapseStart)
                    mainStoryRange.Select()

                    ' Collapse to insertion point (no selection)
                    selection.Collapse(Word.WdCollapseDirection.wdCollapseStart)
                End If
            End If
        Catch ex As Exception
            ' Best-effort; continue even if this fails
            Debug.WriteLine($"Warning: Could not reset to main story: {ex.Message}")
        End Try
        ' ================================================================================

        Debug.WriteLine(
                    vbCrLf & "CheckMaxToken=" & CheckMaxToken &
                    vbCrLf & "KeepFormat=" & KeepFormat &
                    vbCrLf & "ParaFormatInline=" & ParaFormatInline &
                    vbCrLf & "InPlace=" & InPlace &
                    vbCrLf & "DoMarkup=" & DoMarkup &
                    vbCrLf & "PutInClipboard=" & PutInClipboard &
                    vbCrLf & "PutInBubbles=" & PutInBubbles &
                    vbCrLf & "SelectionMandatory=" & SelectionMandatory &
                    vbCrLf & "UseSecondAPI=" & UseSecondAPI &
                    vbCrLf & "DoTPMarkup=" & DoTPMarkup &
                    vbCrLf & "CreatePodcast=" & CreatePodcast &
                    vbCrLf & "DoPane=" & DoPane &
                    vbCrLf & "DoNewDoc=" & DoNewDoc &
                    vbCrLf & "Chunksize=" & ChunkSize &
                    vbCrLf & "Fileobject=" & FileObject &
                    vbCrLf & "Slidedeck=" & SlideDeck &
                    vbCrLf & "NoFormatAndFieldSaving=" & NoFormatAndFieldSaving &
                    vbCrLf & "AddDocs=" & AddDocs &
                    vbCrLf & "DoMyStyle=" & DoMyStyle &
                    vbCrLf & "DoBubblesExtract=" & DoBubblesExtract &
                    vbCrLf & "InTable=" & InTable &
                    vbCrLf & "DoPushback=" & DoPushback &
                    vbCrLf & "DoChart=" & DoChart &
                    vbCrLf & "DoShowModel=" & DoShowModel
                )

        Try

            Dim SelectedText As String = ""
            Dim SerializedSelectedText As String = ""
            Dim rng As Range
            Dim i As Integer
            Dim NoFormatting As Boolean = False
            Dim NoSelectedText As Boolean = False
            Dim trailingCR As Boolean
            Dim trailingCRcount As Integer = 0
            Dim DoSilent As Boolean = False

            If selection.Type = WdSelectionType.wdSelectionIP And SelectionMandatory Then
                Return ""
            End If

            If selection.Type = WdSelectionType.wdSelectionIP Then NoSelectedText = True

            rng = selection.Range

            Debug.WriteLine($"1Range Start = {rng.Start} Selection Start = {selection.Start}")
            Debug.WriteLine($"Range End = {rng.End} Selection End = {selection.End}")
            Debug.WriteLine(vbCrLf & Left(rng.Text, 400) & vbCrLf)

            ' Added for processing footnotes etc. too
            ' What story (main text, header, footer, footnote, etc.) am I in?
            Dim storyType As Word.WdStoryType = rng.StoryType
            ' Grab the full Range for that story from the document
            Dim storyRange As Word.Range = currentdoc.StoryRanges(storyType)

            If Not NoSelectedText Then
                If rng.Text.Length = 0 Then NoSelectedText = True
                If Not NoSelectedText And (KeepFormat Or ParaFormatInline) And FormattingCap > 0 And rng.Text.Length > FormattingCap Then NoFormatting = True
            End If

            If PutInBubbles Or PutInClipboard Or NoSelectedText Or DoPushback Then NoFormatting = True

            If PutInBubbles Or DoPushback Then
                DoMarkup = False
                PutInClipboard = False
            End If

            If PutInClipboard Then DoMarkup = False

            If DoTPMarkup Then NoFormatting = True

            If MarkupMethod = 4 And DoMarkup Then NoFormatting = True

            If ChunkSize > 0 Then
                DoSilent = True
                DoShowModel = False

                If DoMarkup Then
                    Select Case MarkupMethod
                        Case 1
                            Dim SilentMarkup As Integer = SLib.ShowCustomYesNoBox($"You have choosen both iterated processing and markups using Word compare. Iteration only works using the Diff method. Continue using Diff markup (the character cap will be ignored) or go without markups?", "Yes, Diff markups", "No, no markups")
                            If SilentMarkup = 1 Then
                                MarkupMethod = 2
                            ElseIf SilentMarkup = 2 Then
                                DoMarkup = False
                            Else
                                Return ""
                            End If
                        Case 3
                            Dim SilentMarkup As Integer = SLib.ShowCustomYesNoBox($"You have choosen both iterated processing and markups using DiffW compare. Iteration only works using the Diff method. Continue using normal Diff markup (the character cap will be ignored) or go without markups?", "Yes, Diff markups", "No, no markups")
                            If SilentMarkup = 1 Then
                                MarkupMethod = 2
                            ElseIf SilentMarkup = 2 Then
                                DoMarkup = False
                            Else
                                Return ""
                            End If
                        Case 4
                            Dim SilentMarkup As Integer = SLib.ShowCustomYesNoBox($"You have choosen both iterated processing and markups using the Regex method. This works, but may tak a very long time (the character cap will be ignored). Continue with Regex markups or go without markups?", "Yes, Regex markups", "No, no markups")
                            If SilentMarkup = 1 Then
                                MarkupMethod = 4
                            ElseIf SilentMarkup = 2 Then
                                DoMarkup = False
                            Else
                                Return ""
                            End If
                    End Select
                End If
            End If

            If ChunkSize < 0 Then
                ChunkSize = ChunkSize * -1
                If DoMarkup Then MarkupMethod = 2  ' Force Diff when getting a negative ChunkSize (e.g., in tables)
                DoSilent = True
            End If

            Dim effectiveChunk As Integer = If(ChunkSize > 0, ChunkSize, Integer.MaxValue)


            ' Added for processing footnotes etc. too
            Dim docEnd As Integer = storyRange.End

            If selection.End < docEnd Then
                totalEndBm = currentdoc.Bookmarks.Add(
                    Name:="TotalEnd",
                    Range:=currentdoc.Range(Start:=selection.End, End:=selection.End))
            Else
                Dim endRange As Word.Range = storyRange.Duplicate
                endRange.Collapse(Direction:=Word.WdCollapseDirection.wdCollapseEnd)
                totalEndBm = currentdoc.Bookmarks.Add(
                    Name:="TotalEnd",
                    Range:=endRange)
            End If

            Debug.WriteLine($"2Range Start = {rng.Start} Selection Start = {selection.Start}")
            Debug.WriteLine($"Range End = {rng.End} Selection End = {selection.End}")
            Debug.WriteLine(vbCrLf & Left(rng.Text, 400) & vbCrLf)

            Dim safeRange As Word.Range = selection.Range
            safeRange.Collapse(Direction:=Word.WdCollapseDirection.wdCollapseStart)

            nextStartBm = currentdoc.Bookmarks.Add(
                    Name:="NextStart",
                    Range:=safeRange)

            Do While NoSelectedText OrElse (currentdoc.Bookmarks.Exists("NextStart") AndAlso currentdoc.Bookmarks.Exists("TotalEnd") AndAlso currentdoc.Bookmarks("NextStart").Range.Start < currentdoc.Bookmarks("TotalEnd").Range.Start)

                Try

                    If Not NoSelectedText Then

                        Dim curStart As Integer = currentdoc.Bookmarks("NextStart").Range.Start
                        Dim totalEnd As Integer = currentdoc.Bookmarks("TotalEnd").Range.Start

                        Do While curStart < totalEnd AndAlso currentdoc.Range(Start:=curStart, End:=System.Math.Min(curStart + 1, totalEnd)).Text = vbCr
                            curStart += 1
                        Loop
                        If curStart >= totalEnd Then Exit Do

                        ' ---- 2.1  Determine chunk end ----------------------------
                        docEnd = storyRange.End
                        Dim restRng As Word.Range = currentdoc.Range(Start:=curStart, End:=totalEnd)
                        Dim paras As Word.Paragraphs = restRng.Paragraphs

                        Dim chunkEnd As Integer

                        If paras.Count <= effectiveChunk Then
                            chunkEnd = totalEnd
                        Else
                            ' Start with the end of the effectiveChunk-th paragraph
                            Dim xxi As Integer = effectiveChunk
                            Dim paraRng As Word.Range = paras(xxi).Range
                            Dim paraText As String = paraRng.Text.Trim()

                            ' Keep extending while paragraph is empty and more paras are available
                            Do While (paraText = "" OrElse paraText = vbCr) AndAlso xxi < paras.Count
                                xxi += 1
                                paraRng = paras(xxi).Range
                                paraText = paraRng.Text.Trim()
                            Loop

                            chunkEnd = paraRng.End
                        End If

                        ' Secure boundaries to avoid Range errors
                        If chunkEnd > totalEnd Then chunkEnd = totalEnd
                        If chunkEnd <= curStart Then chunkEnd = System.Math.Min(curStart + 1, totalEnd)

                        ' ---- 2.2  Selection on this chunk ----------------------
                        selection.SetRange(Start:=curStart, End:=chunkEnd)
                        rng = selection.Range

                        If rng Is Nothing OrElse rng.Text.Trim() = "" Then Exit Do

                    End If
                Catch ex As System.Exception
                    Exit Do
                End Try

                Debug.WriteLine($"3Range Start = {rng.Start} Selection Start = {selection.Start}")
                Debug.WriteLine($"Range End = {rng.End} Selection End = {selection.End}")
                Debug.WriteLine(vbCrLf & Left(rng.Text, 400) & vbCrLf)

                paraCount = 0
                trailingCR = False
                trailingCRcount = 0

                Dim listFormatSnapshot As ParagraphListFormatSnapshot() = Nothing
                If Not NoSelectedText AndAlso InPlace AndAlso INI_MarkdownConvert Then
                    Try
                        listFormatSnapshot = CaptureListFormatting(rng)
                    Catch ex As System.Exception
                        System.Diagnostics.Debug.WriteLine("Could not capture list-only formatting: " & ex.Message)
                    End Try
                End If

                If Not ParaFormatInline AndAlso Not NoFormatting AndAlso Not NoSelectedText AndAlso Not NoFormatAndFieldSaving AndAlso Not (DoMarkup AndAlso MarkupMethod = 2) Then

                    paraCount = rng.Paragraphs.Count

                    ReDim paragraphFormat(paraCount - 1)
                    Array.Clear(paragraphFormat, 0, paragraphFormat.Length)

                    i = 0
                    For Each para As Word.Paragraph In rng.Paragraphs
                        i += 1
                        Dim paraRange As Word.Range = para.Range

                        ' bodyRange = text without the paragraph mark
                        Dim bodyRange As Word.Range = paraRange.Duplicate
                        bodyRange.MoveEnd(Word.WdUnits.wdCharacter, -1)

                        Try
                            ' Character-level attributes – store only when uniform
                            Dim boldV As Integer? = Nothing
                            Dim italicV As Integer? = Nothing
                            Dim underlineV As Word.WdUnderline? = Nothing
                            Dim colorV As Long? = Nothing

                            If bodyRange.Font.Bold <> Word.WdConstants.wdUndefined Then _
                                boldV = bodyRange.Font.Bold
                            If bodyRange.Font.Italic <> Word.WdConstants.wdUndefined Then _
                                italicV = bodyRange.Font.Italic
                            If bodyRange.Font.Underline <> Word.WdConstants.wdUndefined Then _
                                underlineV = CType(bodyRange.Font.Underline, Word.WdUnderline)
                            If bodyRange.Font.Color <> Word.WdConstants.wdUndefined Then _
                                colorV = bodyRange.Font.Color

                            Dim fname As String = Nothing
                            Dim fsize As Single? = Nothing
                            If bodyRange.Font.Name <> CStr(Word.WdConstants.wdUndefined) Then _
                                fname = bodyRange.Font.Name
                            If bodyRange.Font.Size <> CSng(Word.WdConstants.wdUndefined) Then _
                                fsize = bodyRange.Font.Size

                            ' Assign into the (freshly resized) array
                            paragraphFormat(i - 1) = New ParagraphFormatStructure With {
                                .Style = para.Style,
                                .FontName = fname,
                                .FontSize = fsize,
                                .FontBold = boldV,
                                .FontItalic = italicV,
                                .FontUnderline = underlineV,
                                .FontColor = colorV,
                                .ListType = bodyRange.ListFormat.ListType,
                                .ListTemplate = If(bodyRange.ListFormat.ListType <>
                                                    Word.WdListType.wdListNoNumbering,
                                                    bodyRange.ListFormat.ListTemplate, Nothing),
                                .ListLevel = If(bodyRange.ListFormat.ListType <>
                                                    Word.WdListType.wdListNoNumbering,
                                                    bodyRange.ListFormat.ListLevelNumber, 0),
                                .ListNumber = If(bodyRange.ListFormat.ListType <>
                                                    Word.WdListType.wdListNoNumbering,
                                                    bodyRange.ListFormat.ListValue, 0),
                                .HasListFormat = bodyRange.ListFormat.ListType <>
                                                    Word.WdListType.wdListNoNumbering,
                                .Alignment = para.Alignment,
                                .LineSpacing = para.LineSpacing,
                                .SpaceBefore = para.SpaceBefore,
                                .SpaceAfter = para.SpaceAfter,
                                .LineSpacingRule = para.LineSpacingRule,
                                .SpaceBeforeAuto = para.SpaceBeforeAuto,
                                .SpaceAfterAuto = para.SpaceAfterAuto,
                                .DisableLineHeightGrid = para.DisableLineHeightGrid
                                        }

                        Catch ex As System.Exception
                            ' Error extracting paragraph formatting
                        End Try
                    Next

                End If

                Debug.WriteLine($"4Range Start = {rng.Start} Selection Start = {selection.Start}")
                Debug.WriteLine($"Range End = {rng.End} Selection End = {selection.End}")
                Debug.WriteLine(vbCrLf & Left(rng.Text, 400) & vbCrLf)

                Dim raw As String = ""

                If (PutInBubbles Or PutInClipboard) AndAlso Not DoTPMarkup AndAlso rng IsNot Nothing Then
                    raw = GetVisibleText(rng)
                End If

                Debug.WriteLine($"4aRange Start = {rng.Start} Selection Start = {selection.Start}")
                Debug.WriteLine($"Range End = {rng.End} Selection End = {selection.End}")

                Dim BubblesText As String = ""

                If DoBubblesExtract Then
                    BubblesText = BubblesExtract(rng, DoSilent Or InTable,
                        TargetCommentIndex:=TargetReplyCommentIndex,
                        IncludeOverlappingAnchors:=(DoPushback AndAlso TargetReplyCommentIndex = 0))
                    If DoPushback AndAlso TargetReplyCommentIndex > 0 AndAlso System.String.IsNullOrWhiteSpace(BubblesText) Then
                        ShowCustomMessageBox("The active comment could not be extracted. No reply was generated.")
                        Return ""
                    End If
                End If

                ' Capture automatic list/heading numbering (e.g. "I.", "a)", "1.1") as
                ' READ-ONLY context. These numbers are generated by Word and are not part
                ' of rng.Text, so the LLM would otherwise not know them. We never inject
                ' them into the reinsertable TEXTTOPROCESS; we pass them separately so the
                ' payload that is written back stays untouched.
                Dim NumberingContext As String = ""
                If Not NoSelectedText AndAlso rng IsNot Nothing Then
                    NumberingContext = BuildParagraphNumberingContext(rng)
                End If
                Dim NumberingUser As String = If(String.IsNullOrEmpty(NumberingContext), "", " " & NumberingContext)

                Debug.WriteLine($"BubblesText = '{BubblesText}'")

                If Not NoSelectedText Then

                    If KeepFormat And Not NoFormatting Then
                        SelectedText = SLib.GetRangeHtml(rng)
                    Else
                        If NoFormatting OrElse NoFormatAndFieldSaving Then
                            If DoTPMarkup Then
                                SelectedText = AddMarkupTags(rng, TPMarkupname)
                            ElseIf INI_MarkdownConvert AndAlso InPlace Then
                                SelectedText = GetVisibleTextWithMarkdownListPrefixes(rng)
                            Else
                                SelectedText = GetVisibleText(rng)
                            End If
                        Else
                            If INI_MarkdownConvert AndAlso Not KeepFormat AndAlso (Not DoMarkup OrElse (MarkupMethod = 3 Or MarkupMethod = 5)) AndAlso InPlace Then

                                Debug.WriteLine($"4bRange Start = {rng.Start} Selection Start = {selection.Start}")
                                Debug.WriteLine($"Range End = {rng.End} Selection End = {selection.End}")
                                Debug.WriteLine(vbCrLf & Left(rng.Text, 400) & vbCrLf)
                                Debug.WriteLine("SelectedText: " & SelectedText)

                                SelectedText = GetTextWithSpecialElementsInline(rng, If(NoFormatting, False, ParaFormatInline), True)

                                Debug.WriteLine($"4cRange Start = {rng.Start} Selection Start = {selection.Start}")
                                Debug.WriteLine($"Range End = {rng.End} Selection End = {selection.End}")
                                Debug.WriteLine(vbCrLf & Left(rng.Text, 400) & vbCrLf)
                                Debug.WriteLine("SelectedText: " & SelectedText)

                            Else
                                SelectedText = GetTextWithSpecialElementsInline(rng, If(NoFormatting, False, ParaFormatInline), False)
                            End If

                            ' Extraction filters existing deletion/move-from revisions using physical
                            ' source positions before serializing placeholders. No view-switch retry.

                        End If
                        trailingCR = (SelectedText.EndsWith(vbCrLf) Or SelectedText.EndsWith(vbLf) Or SelectedText.EndsWith(vbCr))
                        Dim tempText As String = SelectedText

                        Do While tempText.EndsWith(vbCrLf) Or tempText.EndsWith(vbLf) Or tempText.EndsWith(vbCr)
                            If tempText.EndsWith(vbCrLf) Then
                                trailingCRcount += 1
                                tempText = tempText.Substring(0, tempText.Length - vbCrLf.Length)
                            ElseIf tempText.EndsWith(vbLf) Then
                                trailingCRcount += 1
                                tempText = tempText.Substring(0, tempText.Length - vbLf.Length)
                            ElseIf tempText.EndsWith(vbCr) Then
                                trailingCRcount += 1
                                tempText = tempText.Substring(0, tempText.Length - vbCr.Length)
                            End If
                        Loop

                    End If

                    SerializedSelectedText = SelectedText

                    Debug.WriteLine($"4dRange Start = {rng.Start} Selection Start = {selection.Start}")
                    Debug.WriteLine($"Range End = {rng.End} Selection End = {selection.End}")
                    Debug.WriteLine("SelectedText: " & SelectedText)
                    Debug.WriteLine("SerializedSelectedText: " & SerializedSelectedText)

                    Dim MaxToken As Integer = If(UseSecondAPI, INI_MaxOutputToken_2, INI_MaxOutputToken)
                    Dim EstimatedTokens As Integer = EstimateTokenCount(SelectedText)

                    If CheckMaxToken And MaxToken > 0 AndAlso EstimatedTokens > MaxToken AndAlso (InPlace Or DoMarkup) AndAlso Not DoSilent Then
                        ShowCustomMessageBox("Your selected text Is larger than the maximum output your LLM can supposedly generate. Therefore, the output may be shorter than expected based On maximum tokens supported, which Is " & MaxToken & " tokens. Your input (With formatting information, As the Case may be) has an estimated To be " & EstimatedTokens & " tokens). Therefore, check whether the output Is complete.", AN, 15)
                    End If

                    If DoMarkup AndAlso (MarkupMethod = 2 OrElse MarkupMethod = 6) AndAlso Len(SelectedText) > INI_MarkupDiffCap AndAlso Not DoSilent Then
                        Dim MarkupChange As Integer = SLib.ShowCustomYesNoBox($"The selected text exceeds the defined cap For the Diff markup method at {INI_MarkupDiffCap} chars (your selection has {Len(SelectedText)} chars). {If(KeepFormat, "This may be because HTML codes have been inserted to keep the formatting (you can turn this off in the settings). ", "")}How Do you want To Continue?", "Use Diff In Window compare instead", If(MarkupMethod = 2, "Use Diff", "Use Diff Classic"))
                        Select Case MarkupChange
                            Case 1
                                MarkupMethod = 3
                            Case 2
                                ' Keep current method (2 or 5) — user chose to proceed
                            Case Else
                                Return ""
                        End Select
                    End If

                    If DoMarkup And MarkupMethod = 4 And Len(SelectedText) > INI_MarkupRegexCap AndAlso Not DoSilent Then
                        Dim MarkupChange As Integer = SLib.ShowCustomYesNoBox($"The selected text exceeds the defined cap For the Regex markup method at {INI_MarkupRegexCap} chars (your selection has {Len(SelectedText)} chars). {If(KeepFormat, "This may be because HTML codes have been inserted to keep the formatting (you can turn this off in the settings). ", "")}How Do you want To Continue?", "Use Word compare instead", "Use Regex")
                        Select Case MarkupChange
                            Case 1
                                MarkupMethod = 1
                            Case 2
                                MarkupMethod = 4
                            Case Else
                                Return ""
                        End Select
                    End If

                Else

                    SelectedText = ""

                End If

                Debug.WriteLine($"5Range Start = {rng.Start} Selection Start = {selection.Start}")
                Debug.WriteLine($"Range End = {rng.End} Selection End = {selection.End}")
                Debug.WriteLine(vbCrLf & Left(rng.Text, 400) & vbCrLf)
                Debug.WriteLine("SelectedText: " & SelectedText)

                Dim SlideInsert As String = ""

                If SlideDeck <> "" Then
                    SlideInsert = GetPresentationJson(SlideDeck)
                    Debug.WriteLine("SlideInsert = " & SlideInsert)
                    If SlideDeck = "" Then
                        Return ""
                    Else
                        SlideInsert = " <SLIDEDECK>" & SlideInsert & "</SLIDEDECK>"
                    End If
                End If

                ' Preserve the source before both model requests. A Duplicate alone can drift with user edits.
                Dim regexTarget As Microsoft.Office.Interop.Word.Range = If(MarkupMethod = 4, rng.Duplicate, Nothing)
                Dim regexSource As System.String = If(regexTarget Is Nothing, Nothing, regexTarget.Text)
                Dim LLMResult As String = ""
                Dim swissFreestyle As System.Boolean = INI_DoubleS AndAlso
                    SysCommand.IndexOf("RED_INK_FREESTYLE_TYPOGRAPHY_R22", System.StringComparison.Ordinal) >= 0
                If swissFreestyle Then SysCommand &= Global.SharedLibrary.SharedLibrary.SharedMethods.SwissSalutationGuidance
                Dim swissProse As System.Boolean = INI_DoubleS AndAlso SysCommand.Contains(Global.SharedLibrary.SharedLibrary.SharedMethods.SwissSalutationGuidance)

                Dim MarkdownInstruction As String = ""
                If MarkupMethod = 2 Then MarkdownInstruction = " " & SP_Add_NoMarkdown

                ' Give Word UI control back before every long-running model call. If a previous
                ' writeback temporarily leased focus, restore the user's most recently active
                ' window; otherwise this is the first pass and the original UI context applies.
                If writebackFocusLeaseActive Then
                    EndProcessingFocusLease(
                        application,
                        writebackRestoreWindow,
                        writebackRestoreSelection,
                        writebackOriginalScreenUpdating,
                        writebackFocusLeaseActive)
                Else
                    RestoreUiContext(application, savedUiWindow, savedUiSelection)
                End If

                ' If tools are selected and the model supports tooling, enter the tool execution loop
                If SelectedTools IsNot Nothing AndAlso SelectedTools.Count > 0 AndAlso UseSecondAPI Then

                    ' Provide ongoing agentic feedback via the InfoBox popup (multi-line, wraps),
                    ' mirroring the chatbot (Form1) live-progress channel: run the loop with its own
                    ' splash suppressed and refresh the InfoBox for each per-step progress note.
                    Dim infoBoxShown As Boolean = False
                    Try
                        SLib.InfoBox.ShowInfoBox($"{Globals.ThisAddIn.ToolFriendlyName}: Thinking...")
                        infoBoxShown = True

                        LLMResult = Await ExecuteToolingLoop(
                            SysCommand,
                            SelectedText,
                            SelectedTools,
                            UseSecondAPI,
                            FileObject,
                            DoTPMarkup,
                            BubblesText,
                            NoFormatting,
                            KeepFormat,
                            SlideDeck,
                            DoMyStyle,
                            MyStyleInsert,
                            AddDocs,
                            InsertDocs,
                            SlideInsert,
                            OtherPromptUnfilled,
                            DoChart:=DoChart,
                            hideSplash:=True,
                            hideLogWindow:=Not GetEffectiveToolingLogWindowSetting(),
                            progressSink:=Sub(status As String)
                                              Try
                                                  If String.IsNullOrWhiteSpace(status) Then Return
                                                  If mainThreadControl IsNot Nothing AndAlso mainThreadControl.InvokeRequired Then
                                                      mainThreadControl.BeginInvoke(New System.Windows.Forms.MethodInvoker(Sub() SLib.InfoBox.ShowInfoBox(status)))
                                                  Else
                                                      SLib.InfoBox.ShowInfoBox(status)
                                                  End If
                                              Catch
                                              End Try
                                          End Sub,
                            pinnedWordDocumentName:=If(currentdoc Is Nothing, "", currentdoc.Name),
                            pinnedWordDocumentFullName:=GetSafeWordDocumentFullName(currentdoc),
                            pinnedWordSelectionStart:=If(rng Is Nothing OrElse rng.Document IsNot currentdoc OrElse
                                rng.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory, -1, rng.Start),
                            pinnedWordSelectionEnd:=If(rng Is Nothing, -1, rng.End))
                        Await EnsureUIThread()
                    Finally
                        If infoBoxShown Then
                            Try
                                If mainThreadControl IsNot Nothing AndAlso mainThreadControl.IsHandleCreated AndAlso
                                   Not mainThreadControl.IsDisposed AndAlso Not HostWindowLifetimeToken.IsCancellationRequested Then
                                    If mainThreadControl.InvokeRequired Then
                                        mainThreadControl.BeginInvoke(New System.Windows.Forms.MethodInvoker(
                                            Sub()
                                                If Not HostWindowLifetimeToken.IsCancellationRequested Then SLib.InfoBox.ShowInfoBox("", 1)
                                            End Sub))
                                    Else
                                        SLib.InfoBox.ShowInfoBox("", 1)
                                    End If
                                End If
                            Catch
                            End Try
                        End If
                    End Try
                Else

                    ' Other LLM calls w/o Tooling

                    If SelectedAlternateModels Is Nothing OrElse SelectedAlternateModels.Count = 0 OrElse DoMarkup OrElse PutInBubbles OrElse DoPushback OrElse SlideInsert <> "" OrElse DoChart > 0 Then

                        LLMResult = Await AwaitWordModelRequestAsync(Function() LLM(SysCommand & If(String.IsNullOrWhiteSpace(BubblesText), "", " " & SP_Add_BubblesExtract) & If(DoTPMarkup, " " & SP_Add_Revisions, "") & " " & If(SlideDeck = "", If(NoFormatting, "", If(KeepFormat, " " & SP_Add_KeepHTMLIntact, " " & SP_Add_KeepInlineIntact & MarkdownInstruction)), " " & SP_Add_Slides) & If(DoMyStyle, " " & MyStyleInsert, "") & If(DoChart > 0, " " & SP_Add_Chart & If(DoChart = 2, " " & SP_Add_Chart_App, ""), ""), If(NoSelectedText, If(AddDocs, " " & InsertDocs & " ", "") & SlideInsert, "<TEXTTOPROCESS>" & SelectedText & "</TEXTTOPROCESS>" & If(AddDocs, " " & InsertDocs & " ", "") & SlideInsert & " " & BubblesText & NumberingUser), "", "", 0, UseSecondAPI, False, OtherPromptUnfilled, FileObject))
                        Await EnsureUIThread()

                    Else

                        For Each mc As ModelConfig In SelectedAlternateModels
                            Dim err As Boolean = False
                            ApplyModelConfig(_context, mc, err)

                            LLMResult += mc.ModelDescription & ":" & vbCrLf & vbCrLf & Await AwaitWordModelRequestAsync(Function() LLM(SysCommand & If(String.IsNullOrWhiteSpace(BubblesText), "", " " & SP_Add_BubblesExtract) & If(DoTPMarkup, " " & SP_Add_Revisions, "") & " " & If(SlideDeck = "", If(NoFormatting, "", If(KeepFormat, " " & SP_Add_KeepHTMLIntact, " " & SP_Add_KeepInlineIntact & MarkdownInstruction)), " " & SP_Add_Slides) & If(DoMyStyle, " " & MyStyleInsert, ""), If(NoSelectedText, If(AddDocs, " " & InsertDocs & " ", "") & SlideInsert, "<TEXTTOPROCESS>" & SelectedText & "</TEXTTOPROCESS>" & If(AddDocs, " " & InsertDocs & " ", "") & SlideInsert & " " & BubblesText & NumberingUser), "", "", 0, UseSecondAPI, False, OtherPromptUnfilled, FileObject)) & vbCrLf
                            Await EnsureUIThread()

                        Next

                    End If
                End If

                OtherPrompt = ""
                OtherPromptUnfilled = ""

                LLMResult = LLMResult.Replace("<TEXTTOPROCESS>", "").Replace("</TEXTTOPROCESS>", "")

                If Not String.IsNullOrEmpty(LLMResult) Then
                    LLMResult = Await AwaitWordModelRequestAsync(Function() PostCorrection(LLMResult, UseSecondAPI))
                    Await EnsureUIThread()
                End If

                If swissProse AndAlso Not DoTPMarkup AndAlso System.String.IsNullOrEmpty(SlideDeck) AndAlso DoChart = 0 AndAlso Not CreatePodcast Then
                    LLMResult = Global.SharedLibrary.SharedLibrary.SharedMethods.SwissDraft(LLMResult, rich:=True)
                End If

                ' Freestyle prose policy is scoped by a runtime marker, not by model/provider.
                ' Keep intact source lines byte-identical when a chunk is returned unchanged.
                If SysCommand.IndexOf("RED_INK_FREESTYLE_TYPOGRAPHY_R22", System.StringComparison.Ordinal) >= 0 AndAlso
                   Not System.String.IsNullOrEmpty(LLMResult) AndAlso
                   Not DoTPMarkup AndAlso
                   System.String.IsNullOrEmpty(SlideDeck) AndAlso DoChart = 0 AndAlso Not CreatePodcast Then
                    Dim typingQuotes = Global.SharedLibrary.SharedLibrary.SharedMethods.TypingQuotes.ForRange(rng, mail:=False)
                    LLMResult = typingQuotes.FormatProse(LLMResult, rich:=True, original:=SelectedText)
                    Dim generatedLines As System.String() = System.Text.RegularExpressions.Regex.Split(LLMResult, "(?<=\n)|(?<=\r)(?!\n)")
                    For lineNumber As Integer = 0 To generatedLines.Length - 1
                        Dim originalLine As System.String = generatedLines(lineNumber).TrimEnd(ChrW(13), ChrW(10))
                        If Not DoMarkup AndAlso Not System.String.IsNullOrEmpty(originalLine) AndAlso
                           (System.String.IsNullOrEmpty(SelectedText) OrElse
                            SelectedText.IndexOf(originalLine, System.StringComparison.Ordinal) < 0) Then
                            generatedLines(lineNumber) = Global.SharedLibrary.SharedLibrary.SharedMethods.NormalizeGeneratedAbbreviations(generatedLines(lineNumber))
                        End If
                    Next
                    LLMResult = System.String.Concat(generatedLines)
                End If

                Debug.WriteLine($"LLMResult 0 = '{LLMResult}'")

                ' Remove horizontal whitespace (incl. NBSP) between real newline tokens (CRLF/CR/LF)
                LLMResult = System.Text.RegularExpressions.Regex.Replace(LLMResult, "(\r\n|\r|\n)[^\S\r\n]+(\r\n|\r|\n)", "$1$2")

                Debug.WriteLine($"LLMResult 1 = '{LLMResult}'")

                If ParaFormatInline Then LLMResult = CorrectPFORMarkers(LLMResult)

                Debug.WriteLine($"LLMResult 2 = '{LLMResult}'")

                If DoTPMarkup Then LLMResult = RemoveMarkupTags(LLMResult)

                If Not trailingCR AndAlso LLMResult.EndsWith(ControlChars.CrLf) Then LLMResult = LLMResult.TrimEnd(ControlChars.CrLf)
                If Not trailingCR AndAlso LLMResult.EndsWith(ControlChars.Lf) Then LLMResult = LLMResult.TrimEnd(ControlChars.Lf)
                If Not trailingCR AndAlso LLMResult.EndsWith(ControlChars.Cr) Then LLMResult = LLMResult.TrimEnd(ControlChars.Cr)

                If trailingCR Then
                    LLMResult = LLMResult.TrimEnd({ControlChars.Cr, ControlChars.Lf})
                    If trailingCRcount > 1 Then
                        LLMResult &= String.Concat(Enumerable.Repeat(vbCrLf, trailingCRcount - 1))
                    End If
                End If

                If Not String.IsNullOrEmpty(SelectedText) AndAlso Not String.IsNullOrEmpty(LLMResult) Then
                    LLMResult = ReprojectOriginalBreakCharacters(SelectedText, LLMResult)
                End If

                Debug.WriteLine($"LLMResult 3 = '{LLMResult}'")
                Debug.WriteLine($"TrailingCR = {trailingCR} Count = {trailingCRcount}")

                Debug.WriteLine($"6Range Start = {rng.Start} Selection Start = {selection.Start}")
                Debug.WriteLine($"Range End = {rng.End} Selection End = {selection.End}")
                Debug.WriteLine(vbCrLf & Left(rng.Text, 400) & vbCrLf)

                ' Re-bind Word's live Selection to the processing target before any writeback,
                ' but preserve whatever Word window the user selected while the model was working.
                If Not BeginProcessingFocusLease(
                    application,
                    rng,
                    writebackRestoreWindow,
                    writebackRestoreSelection,
                    writebackOriginalScreenUpdating,
                    writebackFocusLeaseActive) Then
                    Throw New System.InvalidOperationException("The Word document pinned for this Freestyle operation is no longer available for writeback.")
                End If
                selection = application.Selection
                rng = selection.Range

                ' The writeback starts at this captured document coordinate, not at the
                ' live Word cursor after a subsequent focus/selection restoration.
                Dim writebackStart As System.Int32 = rng.Start

                If Not String.IsNullOrEmpty(LLMResult) Then


                    Debug.WriteLine(
                                vbCrLf & "PutInClipboard=" & PutInClipboard &
                                vbCrLf & "DoSilent=" & DoSilent &
                                vbCrLf & "DoMarkup=" & DoMarkup &
                                vbCrLf & "MarkupMethod=" & MarkupMethod &
                                vbCrLf & "DoPane=" & DoPane &
                                vbCrLf & "DoNewDoc=" & DoNewDoc &
                                vbCrLf & "PutInBubbles=" & PutInBubbles &
                                vbCrLf & "NoSelectedText=" & NoSelectedText &
                                vbCrLf & "ParaFormatInline=" & ParaFormatInline &
                                vbCrLf & "NoFormatting=" & NoFormatting &
                                vbCrLf & "NoFormatAndFieldSaving=" & NoFormatAndFieldSaving &
                                vbCrLf & "KeepFormat=" & KeepFormat &
                                vbCrLf & "Inplace=" & InPlace
                            )

                    Dim ClipPaneText1 As String = "The LLM has provided the following result (you can edit it)"
                    Dim ClipText2 As String = "You can choose whether you want to have the original text put into the clipboard Or your text with any changes you have made (without formatting), Or you can directly insert the original text in your document. If you select Cancel, nothing will be put into the clipboard."
                    Dim PaneText2 As String = "Choose to put your edited Or original text in the clipboard, Or inserted the original with formatting; the pane will close. You can also copy & paste from the pane."

                    Dim ModelName As String
                    If UseSecondAPI Then
                        Dim isAlternateModel As Boolean = originalConfigLoaded AndAlso
                            Not String.IsNullOrWhiteSpace(LastAlternateModel) AndAlso
                            Not String.Equals(INI_Model_2, originalConfig.Model, StringComparison.OrdinalIgnoreCase)
                        If isAlternateModel Then
                            ' (b2) Alternate model temporarily applied to secondary slot
                            ModelName = LastAlternateModel
                        Else
                            ' (b1) Default secondary model
                            ModelName = INI_Model_2 & " (as secondary model)"
                        End If
                    Else
                        ' (a) Primary model
                        ModelName = INI_Model & " (as primary model)"
                    End If

                    If DoPushback Then

                        Dim app As Microsoft.Office.Interop.Word.Application = Globals.ThisAddIn.Application
                        Dim callbackDocumentName As String = If(rng Is Nothing OrElse rng.Document Is Nothing, "", rng.Document.Name)
                        Dim callbackDocumentFullName As String = If(rng Is Nothing, "", GetSafeWordDocumentFullName(rng.Document))
                        Dim callbackStart As Integer = If(rng Is Nothing, -1, rng.Start)
                        Dim callbackEnd As Integer = If(rng Is Nothing, -1, rng.End)
                        Dim replyAction As System.Action =
                            Sub()
                                RunPinnedProcessingSelectionAction(
                                    app,
                                    callbackDocumentName,
                                    callbackDocumentFullName,
                                    callbackStart,
                                    callbackEnd,
                                    Sub(uiSel) ReplyBubbles(LLMResult, uiSel, DoSilent))
                            End Sub
                        If _uiContext IsNot Nothing Then
                            _uiContext.Post(Sub(s) replyAction(), Nothing)
                        Else
                            replyAction()
                        End If

                    ElseIf CreatePodcast AndAlso Not DoSilent Then
                        Dim TTSAvailable As Boolean = False

                        DetectTTSEngines()

                        If Not TTS_googleAvailable AndAlso Not TTS_openAIAvailable Then
                            TTSAvailable = False
                        Else
                            TTSAvailable = True
                        End If

                        LLMResult = NormalizeHostGuestConversation(LLMResult)

                        If TTSAvailable Then
                            Dim FinalText = ShowCustomWindow("The LLM has created the following podcast script for you (you can edit it; you do Not have to manually remove the SSML codes, if you do Not Like them)", LLMResult, "The next step Is the production of an audio file. You can choose whether you want to use the original text or your text with any changes you have made. The text will also be put in the clipboard. If you select Cancel, the original text will only be put into the clipboard.", AN, True)

                            If FinalText = "" Then
                                SLib.PutInClipboard(MarkdownToRtfConverter.Convert(LLMResult))
                            Else
                                FinalText = FinalText.Trim()
                                SLib.PutInClipboard(FinalText)
                                If FinalText.Contains("H: ") AndAlso FinalText.Contains("G: ") Then ReadPodcast(FinalText)
                            End If
                        Else
                            Dim FinalText = ShowCustomWindow("The LLM has created the following podcast script for you (you can edit it; you do Not have to manually remove the SSML codes, if you do Not Like them)", LLMResult, $"The next step Is the production of an audio file. Since you have not configured {AN} for Google, you unfortunately cannot do that here. However, you can choose whether you want the original text Or the text with your changes to put in the clipboard for further use. If you select Cancel, no text will be put in the clipboard.", AN, True)

                            If FinalText <> "" Then
                                SLib.PutInClipboard(MarkdownToRtfConverter.Convert(LLMResult))
                            Else
                                FinalText = FinalText.Trim()
                                SLib.PutInClipboard(FinalText)
                            End If
                        End If

                    ElseIf DoChart > 0 Then

                        ProcessChartResult(LLMResult)

                    ElseIf SlideInsert <> "" Then

                        Dim Jsonstring As String = CleanJsonString(LLMResult)

                        Debug.WriteLine("JsonString=" & Jsonstring)

                        If Not String.IsNullOrEmpty(Jsonstring) Then

                            If ApplyPlanToPresentation(SlideDeck, Jsonstring) Then

                                Dim TokenErrorResponse As String = ValidatePptx(SlideDeck)

                                If TokenErrorResponse = "" Then
                                    ShowCustomMessageBox($"Your slide deck at '{SlideDeck}' has been amended as per the AI's instruction. Check it out.")
                                Else
                                    ShowCustomMessageBox($"Your slide deck at '{SlideDeck}' has been amended as per the AI's instruction, but the file may show certain problems and may require a repair (internal error: {TokenErrorResponse}).")
                                End If
                            End If

                        Else
                            ShowCustomMessageBox($"There was a problem converting the AI response. You may want to retry.")
                        End If


                    ElseIf DoPane AndAlso Not DoSilent Then

                        If DoShowModel Then LLMResult = $"Model: {ModelName}" & vbCrLf & vbCrLf & LLMResult

                        If _uiContext IsNot Nothing Then  ' Make sure we run in the UI Thread
                            _uiContext.Post(Sub(s)
                                                SP_MergePrompt_Cached = SP_MergePrompt
                                                ShowPaneAsync(
                                        ClipPaneText1,
                                        LLMResult,
                                        PaneText2,
                                        AN,
                                        noRTF:=False,
                                        insertMarkdown:=True
                                        )
                                            End Sub, Nothing)
                        Else

                            SP_MergePrompt_Cached = SP_MergePrompt
                            ShowPaneAsync(ClipPaneText1, LLMResult, PaneText2, AN, noRTF:=False, insertMarkdown:=True)
                        End If

                    ElseIf DoNewDoc AndAlso Not DoSilent Then

                        If DoShowModel Then LLMResult = $"Model: {ModelName}" & vbCrLf & vbCrLf & LLMResult

                        Dim newDoc As Word.Document = Globals.ThisAddIn.Application.Documents.Add()
                        newDoc.Activate()
                        Dim newSelection As Word.Selection = Globals.ThisAddIn.Application.Selection
                        InsertTextWithMarkdown(newSelection, LLMResult, True, True)
                        Dim pattern As String = "\{\{(WFLD|WENT|WFNT):.*?\}\}"
                        rng = wordApp.Selection.Range
                        If Regex.IsMatch(LLMResult, pattern) Then
                            RestoreSpecialTextElements(rng)
                            rng.Document.Fields.Update()
                        End If

                    ElseIf PutInClipboard AndAlso Not DoSilent Then

                        If DoShowModel Then LLMResult = $"Model: {ModelName}" & vbCrLf & vbCrLf & LLMResult

                        Dim dialogResult As String = ""
                        Dim clipboardTargetDocumentName As String = If(rng Is Nothing OrElse rng.Document Is Nothing, "", rng.Document.Name)
                        Dim clipboardTargetDocumentFullName As String = If(rng Is Nothing, "", GetSafeWordDocumentFullName(rng.Document))
                        Dim clipboardTargetStart As Integer = If(rng Is Nothing, -1, rng.Start)
                        Dim clipboardTargetEnd As Integer = If(rng Is Nothing, -1, rng.End)

                        If _uiContext IsNot Nothing Then
                            Dim doneEvent As New ManualResetEventSlim(False)            ' Make sure we run in the UI Thread

                            _uiContext.Post(Sub(state)
                                                Try

                                                    Dim wordHwnd As IntPtr = GetWordMainWindowHandle()

                                                    dialogResult = ShowCustomWindow(ClipPaneText1,
                                                                            LLMResult,
                                                                            ClipText2,
                                                                            AN,
                                                                            NoRTF:=False,
                                                                            Getfocus:=False,
                                                                            InsertMarkdown:=True,
                                                                            TransferToPane:=True,
                                                                            parentWindowHwnd:=wordHwnd)

                                                    If dialogResult <> "" And dialogResult <> "Pane" Then
                                                        If dialogResult = "Markdown" Then

                                                            Dim NewDocChoice As Integer = ShowCustomYesNoBox("Do you want to insert the text into a new Word document (if you cancel, it will be in the clipboard with formatting)?", "Yes, new", "No, into my existing doc")

                                                            If NewDocChoice = 1 Then
                                                                Dim newDoc As Word.Document = Globals.ThisAddIn.Application.Documents.Add()
                                                                Dim currentSelection As Word.Selection = newDoc.Application.Selection
                                                                currentSelection.Collapse(Word.WdCollapseDirection.wdCollapseEnd)
                                                                InsertTextWithMarkdown(currentSelection, LLMResult, True, True)
                                                                Dim pattern As String = "\{\{(WFLD|WENT|WFNT):.*?\}\}"
                                                                If Regex.IsMatch(LLMResult, pattern) Then
                                                                    rng = currentSelection.Range
                                                                    RestoreSpecialTextElements(rng)
                                                                    rng.Document.Fields.Update()
                                                                End If
                                                            ElseIf NewDocChoice = 2 Then
                                                                RunPinnedProcessingSelectionAction(
                                                                    Globals.ThisAddIn.Application,
                                                                    clipboardTargetDocumentName,
                                                                    clipboardTargetDocumentFullName,
                                                                    clipboardTargetStart,
                                                                    clipboardTargetEnd,
                                                                    Sub(targetSelection)
                                                                        targetSelection.Collapse(Word.WdCollapseDirection.wdCollapseEnd)
                                                                        targetSelection.TypeParagraph()
                                                                        targetSelection.TypeParagraph()
                                                                        InsertTextWithMarkdown(targetSelection, vbCrLf & LLMResult, False)
                                                                        Dim pattern As String = "\{\{(WFLD|WENT|WFNT):.*?\}\}"
                                                                        If Regex.IsMatch(LLMResult, pattern) Then
                                                                            Dim insertedRange As Word.Range = targetSelection.Range
                                                                            Try
                                                                                RestoreSpecialTextElements(insertedRange)
                                                                                insertedRange.Document.Fields.Update()
                                                                            Finally
                                                                                Try : System.Runtime.InteropServices.Marshal.ReleaseComObject(insertedRange) : Catch : End Try
                                                                            End Try
                                                                        End If
                                                                    End Sub)
                                                            Else
                                                                ShowCustomMessageBox("No text was inserted (but included in the clipboard as RTF).")
                                                                SLib.PutInClipboard(MarkdownToRtfConverter.Convert((LLMResult)))
                                                            End If
                                                        Else
                                                            SLib.PutInClipboard(dialogResult)
                                                        End If
                                                    ElseIf dialogResult = "Pane" Then
                                                        SP_MergePrompt_Cached = SP_MergePrompt
                                                        ShowPaneAsync(
                                                                            ClipPaneText1,
                                                                            LLMResult,
                                                                            PaneText2,
                                                                            AN,
                                                                            noRTF:=False,
                                                                            insertMarkdown:=True
                                                                            )
                                                    End If

                                                Finally
                                                    doneEvent.Set()
                                                End Try
                                            End Sub, Nothing)


                        Else
                            dialogResult = ShowCustomWindow(
                                            ClipPaneText1,
                                            LLMResult,
                                            ClipText2,
                                            AN,
                                            NoRTF:=False,
                                            Getfocus:=False,
                                            InsertMarkdown:=True,
                                            TransferToPane:=True)

                            If dialogResult <> "" And dialogResult <> "Pane" Then
                                If dialogResult = "Markdown" Then

                                    Dim NewDocChoice As Integer = ShowCustomYesNoBox("Do you want to insert the text into a new Word document (if you cancel, it will be in the clipboard with formatting)?", "Yes, new", "No, into my existing doc")

                                    If NewDocChoice = 1 Then
                                        Dim newDoc As Word.Document = Globals.ThisAddIn.Application.Documents.Add()
                                        Dim currentSelection As Word.Selection = newDoc.Application.Selection
                                        currentSelection.Collapse(Word.WdCollapseDirection.wdCollapseEnd)
                                        InsertTextWithMarkdown(currentSelection, LLMResult, True, True)
                                        Dim pattern As String = "\{\{(WFLD|WENT|WFNT):.*?\}\}"
                                        If Regex.IsMatch(LLMResult, pattern) Then
                                            rng = currentSelection.Range
                                            RestoreSpecialTextElements(rng)
                                            rng.Document.Fields.Update()
                                        End If
                                    ElseIf NewDocChoice = 2 Then
                                        RunPinnedProcessingSelectionAction(
                                            Globals.ThisAddIn.Application,
                                            clipboardTargetDocumentName,
                                            clipboardTargetDocumentFullName,
                                            clipboardTargetStart,
                                            clipboardTargetEnd,
                                            Sub(targetSelection)
                                                targetSelection.Collapse(Word.WdCollapseDirection.wdCollapseEnd)
                                                targetSelection.TypeParagraph()
                                                targetSelection.TypeParagraph()
                                                InsertTextWithMarkdown(targetSelection, LLMResult, False)
                                                Dim pattern As String = "\{\{(WFLD|WENT|WFNT):.*?\}\}"
                                                If Regex.IsMatch(LLMResult, pattern) Then
                                                    Dim insertedRange As Word.Range = targetSelection.Range
                                                    Try
                                                        RestoreSpecialTextElements(insertedRange)
                                                        insertedRange.Document.Fields.Update()
                                                    Finally
                                                        Try : System.Runtime.InteropServices.Marshal.ReleaseComObject(insertedRange) : Catch : End Try
                                                    End Try
                                                End If
                                            End Sub)
                                    Else
                                        ShowCustomMessageBox("No text was inserted (but included in the clipboard as RTF).")
                                        SLib.PutInClipboard(MarkdownToRtfConverter.Convert((LLMResult)))
                                    End If
                                Else
                                    SLib.PutInClipboard(dialogResult)
                                End If
                            ElseIf dialogResult = "Pane" Then
                                SP_MergePrompt_Cached = SP_MergePrompt
                                ShowPaneAsync(
                                                    ClipPaneText1,
                                                    LLMResult,
                                                    PaneText2,
                                                    AN,
                                                    noRTF:=False,
                                                    insertMarkdown:=True
                                                    )
                            End If

                        End If

                    ElseIf PutInBubbles Then

                        Dim app As Microsoft.Office.Interop.Word.Application = Globals.ThisAddIn.Application
                        Dim callbackDocumentName As String = If(rng Is Nothing OrElse rng.Document Is Nothing, "", rng.Document.Name)
                        Dim callbackDocumentFullName As String = If(rng Is Nothing, "", GetSafeWordDocumentFullName(rng.Document))
                        Dim callbackStart As Integer = If(rng Is Nothing, -1, rng.Start)
                        Dim callbackEnd As Integer = If(rng Is Nothing, -1, rng.End)
                        Dim bubbleAction As System.Action =
                            Sub()
                                RunPinnedProcessingSelectionAction(
                                    app,
                                    callbackDocumentName,
                                    callbackDocumentFullName,
                                    callbackStart,
                                    callbackEnd,
                                    Sub(uiSel) SetBubbles(LLMResult, uiSel, DoSilent))
                            End Sub
                        If _uiContext IsNot Nothing Then
                            _uiContext.Post(Sub(s) bubbleAction(), Nothing)
                        Else
                            bubbleAction()
                        End If

                    ElseIf MarkupMethod = 4 Then

                        If DoShowModel Then LLMResult = $"Model: {ModelName}" & vbCrLf & vbCrLf & LLMResult

                        RequireRegexSelection(regexTarget, selection.Range)
                        If Not System.String.Equals(regexTarget.Text, regexSource, System.StringComparison.Ordinal) Then
                            Throw New System.InvalidOperationException("The selected text changed during the request. Select it again before using markup.")
                        End If
                        EndProcessingFocusLease(
                            application,
                            writebackRestoreWindow,
                            writebackRestoreSelection,
                            writebackOriginalScreenUpdating,
                            writebackFocusLeaseActive)

                        Dim RegexResult = Await AwaitWordModelRequestAsync(Function() LLM(SP_MarkupRegex, "<ORIGINALTEXT>" & SelectedText & "</ORIGINALTEXT> /n <NEWTEXT>" & LLMResult & "</NEWTEXT>", "", "", 0, False))
                        Await EnsureUIThread()

                        If Not BeginProcessingFocusLease(
                            application,
                            regexTarget,
                            writebackRestoreWindow,
                            writebackRestoreSelection,
                            writebackOriginalScreenUpdating,
                            writebackFocusLeaseActive) Then
                            Throw New System.InvalidOperationException("The Word document pinned for this Freestyle operation is no longer available for writeback.")
                        End If
                        selection = application.Selection
                        RequireRegexSelection(regexTarget, selection.Range)
                        If Not System.String.Equals(regexTarget.Text, regexSource, System.StringComparison.Ordinal) Then
                            Throw New System.InvalidOperationException("The selected text changed during the request. Select it again before using markup.")
                        End If
                        rng = regexTarget
                        MarkupSelectedTextWithRegex(RegexResult)

                    ElseIf NoSelectedText Then

                        If DoShowModel Then LLMResult = $"Model: {ModelName}" & vbCrLf & vbCrLf & LLMResult

                        InsertTextWithMarkdown(selection, vbCrLf & LLMResult, trailingCR, True)
                        Dim pattern As String = "\{\{(WFLD|WENT|WFNT):.*?\}\}"
                        If Regex.IsMatch(LLMResult, pattern) Then
                            rng = wordApp.Selection.Range
                            RestoreSpecialTextElements(rng)
                            rng.Document.Fields.Update()
                        End If

                        ' End Extended Selection Mode
                        Globals.ThisAddIn.Application.Selection.Collapse(Word.WdCollapseDirection.wdCollapseEnd)

                    ElseIf KeepFormat AndAlso Not NoFormatting Then

                        If DoShowModel Then LLMResult = $"Model: {ModelName}" & vbCrLf & vbCrLf & LLMResult

                        ' ── use serialized text for diff-based markup methods; visible text otherwise ──
                        Dim revCountLate As Integer = 0
                        Dim visibleSelectedText As String = ""
                        Try : revCountLate = rng.Revisions.Count : Catch : End Try
                        If revCountLate > 0 Then
                            visibleSelectedText = GetVisibleText(rng)
                        Else
                            visibleSelectedText = selection.Text
                        End If

                        If DoMarkup AndAlso (MarkupMethod = 2 OrElse MarkupMethod = 3 OrElse MarkupMethod = 6) Then
                            SelectedText = SerializedSelectedText
                        Else
                            SelectedText = visibleSelectedText
                        End If

                        Debug.WriteLine("==== SelectedText used for markup compare ====")
                        Debug.WriteLine(SelectedText.Replace(" ", "·").Replace(vbCr, "\r").Replace(vbLf, "\n"))


                        SLib.InsertTextWithFormat(LLMResult, rng, InPlace)
                        If DoMarkup Then
                            LLMResult = SLib.RemoveHTML(LLMResult)
                            If MarkupMethod = 5 Or MarkupMethod = 3 Then
                                Dim SaveRng As Range = rng.Duplicate
                                CompareAndInsert(SelectedText, LLMResult, rng, MarkupMethod = 3, "This is the markup of the text inserted:", trailingCR)
                                If Not ParaFormatInline AndAlso Not NoFormatting AndAlso Not NoFormatAndFieldSaving Then
                                    ApplyParagraphFormat(rng)
                                End If
                                Dim pattern As String = "\{\{(WFLD|WENT|WFNT):.*?\}\}"
                                If Not NoFormatAndFieldSaving Or Regex.IsMatch(LLMResult, pattern) Then
                                    RestoreSpecialTextElements(SaveRng)
                                    SaveRng.Document.Fields.Update()
                                End If
                            ElseIf MarkupMethod = 2 Then
                                Dim SaveRng As Range = rng.Duplicate
                                CompareAndInsertSurgical(SelectedText, LLMResult, rng, trailingCR)
                                Dim pattern As String = "\{\{(WFLD|WENT|WFNT):.*?\}\}"
                                If Not NoFormatAndFieldSaving Or Regex.IsMatch(LLMResult, pattern) Then
                                    RestoreSpecialTextElements(SaveRng)
                                    SaveRng.Document.Fields.Update()
                                End If
                            Else
                                CompareAndInsertComparedoc(SelectedText, LLMResult, rng, ParaFormatInline, NoFormatting)
                                Dim pattern As String = "\{\{(WFLD|WENT|WFNT):.*?\}\}"
                                If Not NoFormatAndFieldSaving Or Regex.IsMatch(LLMResult, pattern) Then
                                    RestoreSpecialTextElements(rng)
                                    rng.Document.Fields.Update()
                                End If
                            End If
                        End If

                        ' End Extended Selection Mode
                        Globals.ThisAddIn.Application.Selection.Collapse(Word.WdCollapseDirection.wdCollapseEnd)

                    Else

                        If DoShowModel Then LLMResult = $"Model: {ModelName}" & vbCrLf & vbCrLf & LLMResult

                        wordApp.ScreenUpdating = False

                        ' ── use serialized text for diff-based markup methods; visible text otherwise ──
                        Dim revCountLate As Integer = 0
                        Dim visibleSelectedText As String = ""
                        Try : revCountLate = rng.Revisions.Count : Catch : End Try
                        If revCountLate > 0 Then
                            visibleSelectedText = GetVisibleText(rng)
                        Else
                            visibleSelectedText = selection.Text
                        End If

                        If DoMarkup AndAlso (MarkupMethod = 2 OrElse MarkupMethod = 3 OrElse MarkupMethod = 5) Then
                            SelectedText = SerializedSelectedText
                        Else
                            SelectedText = visibleSelectedText
                        End If

                        Debug.WriteLine("==== SelectedText used for markup compare ====")
                        Debug.WriteLine(SelectedText.Replace(" ", "·").Replace(vbCr, "\r").Replace(vbLf, "\n"))

                        Debug.WriteLine($"7Range Start = {rng.Start} Selection Start = {selection.Start}")
                        Debug.WriteLine($"Range End = {rng.End} Selection End = {selection.End}")
                        Debug.WriteLine(vbCrLf & Left(rng.Text, 400) & vbCrLf)

                        If InPlace Then
                            If DoMarkup Then
                                If MarkupMethod = 6 Or MarkupMethod = 3 Then
                                    If MarkupMethod = 3 Then
                                        InsertTextWithMarkdown(selection, LLMResult, trailingCR)
                                        'If INI_MarkdownConvert Then LLMResult = RemoveMarkdownFormatting(LLMResult)
                                        rng = selection.Range
                                    Else
                                        If INI_MarkdownConvert Then LLMResult = RemoveMarkdownFormatting(LLMResult)
                                    End If
                                    Dim SaveRng As Range = rng.Duplicate
                                    CompareAndInsert(SelectedText, LLMResult, rng, MarkupMethod = 3, "This is the markup of the text inserted:", trailingCR)
                                    If Not ParaFormatInline AndAlso Not NoFormatting AndAlso Not NoFormatAndFieldSaving Then
                                        ApplyParagraphFormat(rng, PreserveRenderedFormatting:=True)
                                    ElseIf listFormatSnapshot IsNot Nothing Then
                                        ApplyListFormattingIfCompatible(rng, listFormatSnapshot)
                                    End If
                                    Dim pattern As String = "\{\{(WFLD|WENT|WFNT):.*?\}\}"
                                    If Not NoFormatAndFieldSaving Or Regex.IsMatch(LLMResult, pattern) Then
                                        RestoreSpecialTextElements(SaveRng)
                                        SaveRng.Document.Fields.Update()
                                    End If
                                ElseIf MarkupMethod = 2 Then
                                    Dim SaveRng As Range = rng.Duplicate
                                    CompareAndInsertSurgical(SelectedText, LLMResult, rng, trailingCR)
                                    Debug.WriteLine($"DOWNSTREAM after Surgical: '{SaveRng.Document.Range(System.Math.Max(0, SaveRng.Start), System.Math.Min(SaveRng.End, SaveRng.Document.Content.End)).Text.Replace(" ", "·")}'")
                                    Dim pattern As String = "\{\{(WFLD|WENT|WFNT):.*?\}\}"
                                    If Not NoFormatAndFieldSaving Or Regex.IsMatch(LLMResult, pattern) Then
                                        RestoreSpecialTextElements(SaveRng)
                                        Debug.WriteLine($"DOWNSTREAM after RestoreSpecialTextElements: '{SaveRng.Document.Range(System.Math.Max(0, SaveRng.Start), System.Math.Min(SaveRng.End, SaveRng.Document.Content.End)).Text.Replace(" ", "·")}'")
                                        SaveRng.Document.Fields.Update()
                                        Debug.WriteLine($"DOWNSTREAM after Fields.Update: '{SaveRng.Document.Range(System.Math.Max(0, SaveRng.Start), System.Math.Min(SaveRng.End, SaveRng.Document.Content.End)).Text.Replace(" ", "·")}'")
                                    End If
                                Else
                                    If INI_MarkdownConvert Then LLMResult = RemoveMarkdownFormatting(LLMResult)
                                    CompareAndInsertComparedoc(SelectedText, LLMResult, rng, ParaFormatInline, NoFormatting)
                                    Dim pattern As String = "\{\{(WFLD|WENT|WFNT):.*?\}\}"
                                    If Not NoFormatAndFieldSaving Or Regex.IsMatch(LLMResult, pattern) Then
                                        RestoreSpecialTextElements(rng)
                                        rng.Document.Fields.Update()
                                    End If

                                End If
                            Else
                                InsertTextWithMarkdown(selection, LLMResult, trailingCR)

                                Debug.WriteLine($"8Range Start = {rng.Start} Selection Start = {selection.Start}")
                                Debug.WriteLine($"Range End = {rng.End} Selection End = {selection.End}")
                                Debug.WriteLine(vbCrLf & Left(rng.Text, 400) & vbCrLf)

                                rng = selection.Range
                                Dim SaveRng As Range = rng.Duplicate
                                If Not ParaFormatInline AndAlso Not NoFormatting AndAlso Not NoFormatAndFieldSaving Then
                                    Debug.WriteLine($"9Range Start = {rng.Start} Selection Start = {selection.Start}")
                                    Debug.WriteLine($"Range End = {rng.End} Selection End = {selection.End}")
                                    Debug.WriteLine(vbCrLf & Left(rng.Text, 400) & vbCrLf)

                                    ApplyParagraphFormat(rng, PreserveRenderedFormatting:=True)
                                ElseIf listFormatSnapshot IsNot Nothing Then
                                    ApplyListFormattingIfCompatible(rng, listFormatSnapshot)
                                End If

                                Debug.WriteLine($"10Range Start = {rng.Start} Selection Start = {selection.Start}")
                                Debug.WriteLine($"Range End = {rng.End} Selection End = {selection.End}")

                                Debug.WriteLine($"SaveRange Start = {SaveRng.Start} Selection Start = {selection.Start}")
                                Debug.WriteLine($"SaveRange End = {SaveRng.End} Selection End = {selection.End}")

                                Dim pattern As String = "\{\{(WFLD|WENT|WFNT):.*?\}\}"
                                If Not NoFormatAndFieldSaving Or Regex.IsMatch(LLMResult, pattern) Then
                                    RestoreSpecialTextElements(SaveRng)
                                    SaveRng.Document.Fields.Update()
                                End If
                            End If

                        Else
                            selection.Collapse(Word.WdCollapseDirection.wdCollapseEnd)
                            selection.TypeText(vbCrLf)
                            selection.Collapse(Word.WdCollapseDirection.wdCollapseEnd)
                            rng = selection.Range
                            If DoMarkup Then
                                If MarkupMethod = 6 Or MarkupMethod = 3 Then
                                    Dim Pattern As String = ""
                                    If MarkupMethod = 3 Then
                                        Pattern = "\{\{.*?\}\}"
                                        If System.Text.RegularExpressions.Regex.IsMatch(LLMResult, Pattern) Then
                                            SLib.InsertTextWithBoldMarkers(selection, LLMResult)
                                            'If INI_MarkdownConvert Then LLMResult = RemoveMarkdownFormatting(LLMResult)
                                        Else
                                            InsertTextWithMarkdown(selection, LLMResult, trailingCR, True)
                                            'If INI_MarkdownConvert Then LLMResult = RemoveMarkdownFormatting(LLMResult)
                                        End If
                                        rng = selection.Range
                                    End If
                                    Dim SaveRng As Range = rng.Duplicate
                                    CompareAndInsert(SelectedText, LLMResult, rng.Duplicate, MarkupMethod = 3, "This is the markup of the text inserted:", trailingCR)
                                    If Not ParaFormatInline AndAlso Not NoFormatting AndAlso Not NoFormatAndFieldSaving Then
                                        ApplyParagraphFormat(rng, PreserveRenderedFormatting:=True)
                                    End If
                                    Pattern = "\{\{(WFLD|WENT|WFNT):.*?\}\}"
                                    If Not NoFormatAndFieldSaving Or Regex.IsMatch(LLMResult, Pattern) Then
                                        RestoreSpecialTextElements(SaveRng)
                                        SaveRng.Document.Fields.Update()
                                    End If
                                ElseIf MarkupMethod = 2 Then
                                    Dim SaveRng As Range = rng.Duplicate
                                    CompareAndInsertSurgical(SelectedText, LLMResult, rng, trailingCR)
                                    Dim pattern As String = "\{\{(WFLD|WENT|WFNT):.*?\}\}"
                                    If Not NoFormatAndFieldSaving Or Regex.IsMatch(LLMResult, pattern) Then
                                        RestoreSpecialTextElements(SaveRng)
                                        SaveRng.Document.Fields.Update()
                                    End If
                                Else
                                    If INI_MarkdownConvert Then LLMResult = RemoveMarkdownFormatting(LLMResult)
                                    CompareAndInsertComparedoc(SelectedText, LLMResult, rng, ParaFormatInline, NoFormatting)
                                    Dim pattern As String = "\{\{(WFLD|WENT|WFNT):.*?\}\}"
                                    If Not NoFormatAndFieldSaving Or Regex.IsMatch(LLMResult, pattern) Then
                                        RestoreSpecialTextElements(rng)
                                        rng.Document.Fields.Update()
                                    End If
                                End If
                            Else
                                Dim pattern As String = "\{\{.*?\}\}"
                                If System.Text.RegularExpressions.Regex.IsMatch(LLMResult, pattern) Then
                                    SLib.InsertTextWithBoldMarkers(selection, LLMResult & vbCrLf)
                                    'If INI_MarkdownConvert Then LLMResult = RemoveMarkdownFormatting(LLMResult)
                                Else
                                    InsertTextWithMarkdown(selection, LLMResult, trailingCR, True)
                                    'If INI_MarkdownConvert Then LLMResult = RemoveMarkdownFormatting(LLMResult)
                                End If
                                rng = selection.Range
                                Dim SaveRng As Range = rng.Duplicate
                                If Not ParaFormatInline AndAlso Not NoFormatting AndAlso Not NoFormatAndFieldSaving Then
                                    ApplyParagraphFormat(rng, PreserveRenderedFormatting:=True)
                                End If
                                If Not NoFormatting Then
                                    pattern = "\{\{(WFLD|WENT|WFNT):.*?\}\}"
                                    If Not NoFormatAndFieldSaving Or Regex.IsMatch(LLMResult, pattern) Then
                                        RestoreSpecialTextElements(SaveRng)
                                        SaveRng.Document.Fields.Update()
                                    End If
                                End If
                            End If

                        End If

                        ' End Extended Selection Mode
                        Globals.ThisAddIn.Application.Selection.Collapse(Word.WdCollapseDirection.wdCollapseEnd)

                        wordApp.ScreenUpdating = True

                    End If

                    ' Notify interested callers while Word still has the genuine
                    ' post-writeback selection, BEFORE the focus lease is restored.
                    ' Only document-editing paths invoke the callback. Ordinary
                    ' processing has no callback and retains its existing behavior.
                    If onDocumentWriteback IsNot Nothing AndAlso Not (PutInClipboard OrElse DoPane OrElse PutInBubbles OrElse DoNewDoc OrElse NoSelectedText) Then
                        ' A missing committed range is a command-level failure, not a
                        ' general document-processing failure. Report it to the caller
                        ' rather than poisoning unrelated processing/INI state.
                        Dim committedRange As Microsoft.Office.Interop.Word.Range = Nothing
                        Try
                            Dim committedSelection As Microsoft.Office.Interop.Word.Range = application.Selection.Range
                            If IsSameProcessingDocument(committedSelection.Document, currentdoc) Then
                                Dim committedEnd As System.Int32 = committedSelection.End
                                If committedEnd <= writebackStart Then
                                    committedEnd = rng.End
                                End If
                                Dim documentEnd As System.Int32 = currentdoc.Content.End
                                If committedEnd > writebackStart AndAlso committedEnd <= documentEnd Then
                                    committedRange = currentdoc.Range(writebackStart, committedEnd)
                                End If
                            End If
                        Catch exCapture As System.Exception
                            System.Diagnostics.Debug.WriteLine("Could not capture the revised Word range: " & exCapture.ToString())
                        End Try
                        onDocumentWriteback(committedRange)
                    End If

                Else
                    If Not DoSilent Then ShowCustomMessageBox("The LLM did not return any content to process.")
                End If

                If NoSelectedText Or ChunkSize = 0 Then
                    Exit Do
                End If

                Try
                    If currentdoc.Bookmarks.Exists("NextStart") Then
                        Try
                            currentdoc.Bookmarks("NextStart").Delete()
                        Catch ex As System.Exception
                            '
                        End Try
                    End If

                    'nextStartBm = currentdoc.Bookmarks.Add(
                    'Name:="NextStart",
                    'Range:=currentdoc.Range(Start:=selection.End, End:=selection.End))

                    Dim totalEndPos As Integer = If(currentdoc.Bookmarks.Exists("TotalEnd"), currentdoc.Bookmarks("TotalEnd").Range.Start, selection.End)
                    Dim clampPos As Integer = System.Math.Min(selection.End, totalEndPos)
                    nextStartBm = currentdoc.Bookmarks.Add(
                            Name:="NextStart",
                            Range:=currentdoc.Range(Start:=clampPos, End:=clampPos))


                    nextStartBm.Range.Collapse(WdCollapseDirection.wdCollapseEnd)

                    If nextStartBm Is Nothing OrElse Not currentdoc.Bookmarks.Exists("NextStart") Then
                        Exit Do
                    End If

                Catch ex As System.Exception
                    Exit Do
                End Try

            Loop

        Catch ex As System.Exception When IsWordCommandCancellation(ex)
            ' Propagate to the command boundary so no later chunk/cell/model runs.
            ' Finally still restores focus and removes temporary bookmarks.
            Throw
        Catch ex As WordCommandNoticeException
            ' A diagnosed model-service failure is not an INI/configuration error.
            LogWordCommandDiagnostic("TrueProcessSelectedText", ex.ToString())
            Throw
        Catch ex As System.Exception
            LogWordCommandDiagnostic("TrueProcessSelectedText", ex.ToString())
            INIloaded = False
            Throw
        Finally
            ' A fault/cancellation can bypass the Await that normally restores UI
            ' affinity. Keep the complete COM cleanup on the captured Office STA.
            Dim cleanupIsDeferred As System.Boolean = Not SharedMethods.IsOnHostUiThread
            Dim cleanup As System.Action =
                Sub()
                    If cleanupHostToken.IsCancellationRequested OrElse
                       cleanupGeneration <> System.Threading.Volatile.Read(_wordProcessingCleanupGeneration) Then Return

                    If Not cleanupIsDeferred Then
                        EndProcessingFocusLease(
                            application,
                            writebackRestoreWindow,
                            writebackRestoreSelection,
                            writebackOriginalScreenUpdating,
                            writebackFocusLeaseActive)
                    Else
                        ' A delayed callback must not activate a previous window or
                        ' select a previous range after the user has moved on.
                        Try
                            If writebackFocusLeaseActive Then application.ScreenUpdating = writebackOriginalScreenUpdating
                        Catch ex As System.Exception
                            System.Diagnostics.Debug.WriteLine("Deferred processing screen cleanup: " & ex.Message)
                        Finally
                            If writebackRestoreSelection IsNot Nothing Then
                                Try
                                    System.Runtime.InteropServices.Marshal.ReleaseComObject(writebackRestoreSelection)
                                Catch ex As System.Exception
                                    System.Diagnostics.Debug.WriteLine("Deferred processing range cleanup: " & ex.Message)
                                End Try
                            End If
                            writebackRestoreSelection = Nothing
                            writebackRestoreWindow = Nothing
                            writebackFocusLeaseActive = False
                        End Try
                    End If

                    ' Use only the bookmarks created by this invocation. Never find
                    ' similarly named bookmarks in a newer command/active document.
                    For Each bookmark As Word.Bookmark In New Word.Bookmark() {totalEndBm, nextStartBm}
                        If bookmark Is Nothing Then Continue For
                        Try
                            If System.Object.ReferenceEquals(bookmark.Range.Document, currentdoc) Then bookmark.Delete()
                        Catch ex As System.Exception
                            System.Diagnostics.Debug.WriteLine("Processing bookmark cleanup: " & ex.Message)
                        End Try
                    Next
                End Sub

            If SharedMethods.IsOnHostUiThread Then
                cleanup.Invoke()
            ElseIf Not cleanupHostToken.IsCancellationRequested Then
                Dim pendingCleanup As System.Threading.Tasks.Task = SharedMethods.PostToHostUiAsync(cleanup)
                Dim observeCleanup As System.Threading.Tasks.Task = pendingCleanup.ContinueWith(
                    Sub(completed As System.Threading.Tasks.Task)
                        System.Diagnostics.Debug.WriteLine("Deferred processing cleanup: " & completed.Exception.GetBaseException().Message)
                    End Sub,
                    System.Threading.CancellationToken.None,
                    System.Threading.Tasks.TaskContinuationOptions.OnlyOnFaulted,
                    System.Threading.Tasks.TaskScheduler.Default)
            End If
        End Try

        Return ""

    End Function


    ''' <summary>
    ''' Processes text in the active footnote or endnote story by sending either the current selection (when non-empty)
    ''' or the entire note text to the LLM, then replacing that same scope with the LLM result using the standard
    ''' Markdown-to-Word insertion pipeline.
    ''' </summary>
    ''' <param name="sysCommand">System prompt used for the LLM call.</param>
    ''' <param name="checkMaxToken">When true, estimates token count for the input text and warns if the configured output limit may be exceeded.</param>
    ''' <param name="useSecondApi">When true, routes the LLM call to the configured secondary API.</param>
    ''' <param name="selectionMandatory">When true, shows an error when the resolved input text is empty.</param>
    ''' <param name="fileObject">Optional file object parameter forwarded to the LLM call.</param>
    ''' <returns>Always returns an empty string; errors are reported via message boxes.</returns>
    ''' <remarks>
    ''' This routine is invoked when <see cref="Microsoft.Office.Interop.Word.Selection.StoryType"/> is
    ''' <see cref="Microsoft.Office.Interop.Word.WdStoryType.wdFootnotesStory"/> or
    ''' <see cref="Microsoft.Office.Interop.Word.WdStoryType.wdEndnotesStory"/>.
    ''' </remarks>
    Private Async Function ProcessSelectedTextInActiveFootnote(
    ByVal sysCommand As String,
    ByVal checkMaxToken As Boolean,
    ByVal useSecondApi As Boolean,
    ByVal selectionMandatory As Boolean,
    Optional ByVal fileObject As String = ""
) As Task(Of String)

        Try
            Await EnsureUIThread()
            Dim app As Word.Application = Globals.ThisAddIn.Application
            If app Is Nothing OrElse app.Selection Is Nothing OrElse app.Selection.Range Is Nothing Then Return ""

            Dim sel As Word.Range = app.Selection.Range

            Dim doc As Word.Document = Nothing
            Try : doc = sel.Document : Catch : doc = Nothing : End Try
            If doc Is Nothing Then Return ""

            ' Must be inside footnote or endnote story.
            Dim st As Word.WdStoryType
            Try : st = sel.StoryType : Catch : Return "" : End Try

            Dim inFootnote As Boolean = (st = Word.WdStoryType.wdFootnotesStory)
            Dim inEndnote As Boolean = (st = Word.WdStoryType.wdEndnotesStory)

            If Not inFootnote AndAlso Not inEndnote Then
                ShowCustomMessageBox("Place the cursor inside a footnote/endnote (or select footnote text), then retry.")
                Return ""
            End If

            ' 1) Resolve owning note object
            Dim owningFootnote As Word.Footnote = Nothing
            Dim owningEndnote As Word.Endnote = Nothing

            If inFootnote Then
                Try
                    For Each fn As Word.Footnote In doc.Footnotes
                        Dim r As Word.Range = fn.Range
                        If sel.Start >= r.Start AndAlso sel.End <= r.End Then
                            owningFootnote = fn
                            Exit For
                        End If
                    Next
                Catch
                End Try
            ElseIf inEndnote Then
                Try
                    For Each en As Word.Endnote In doc.Endnotes
                        Dim r As Word.Range = en.Range
                        If sel.Start >= r.Start AndAlso sel.End <= r.End Then
                            owningEndnote = en
                            Exit For
                        End If
                    Next
                Catch
                End Try
            End If

            Dim noteRange As Word.Range = Nothing
            Try
                If owningFootnote IsNot Nothing Then noteRange = owningFootnote.Range.Duplicate
                If owningEndnote IsNot Nothing Then noteRange = owningEndnote.Range.Duplicate
            Catch
                noteRange = Nothing
            End Try

            If noteRange Is Nothing Then
                ShowCustomMessageBox("Cursor is in footnote/endnote story, but no owning note could be resolved.")
                Return ""
            End If

            ' 2) Decide whether the user actually has a meaningful selection
            Dim hasRealSelection As Boolean = False
            Try
                hasRealSelection = (sel.Start < sel.End AndAlso Not String.IsNullOrWhiteSpace(SafeRangeText(sel)))
            Catch
                hasRealSelection = False
            End Try

            ' 3) Input range: selection if meaningful, else whole note
            Dim inputRange As Word.Range = If(hasRealSelection, sel.Duplicate, noteRange.Duplicate)

            ' Best-effort: exclude trailing marker
            Try
                If inputRange.End > inputRange.Start Then inputRange.End -= 1
            Catch
            End Try

            Dim inputText As String = SafeRangeText(inputRange)
            If String.IsNullOrWhiteSpace(inputText) Then
                If selectionMandatory Then ShowCustomMessageBox("The footnote/endnote contains no text to process.")
                Return ""
            End If

            ' 4) Optional token warning
            If checkMaxToken Then
                Dim maxTok As Integer = If(useSecondApi, INI_MaxOutputToken_2, INI_MaxOutputToken)
                If maxTok > 0 Then
                    Dim est As Integer = EstimateTokenCount(inputText)
                    If est > maxTok Then
                        ShowCustomMessageBox($"Your footnote/endnote text may exceed the model output limits ({maxTok} tokens).")
                    End If
                End If
            End If

            ' 5) Call LLM
            Dim llmResult As String =
            Await AwaitWordModelRequestAsync(Function() LLM(
                promptSystem:=sysCommand,
                promptUser:="<TEXTTOPROCESS>" & inputText & "</TEXTTOPROCESS>",
                Model:="",
                Temperature:="",
                Timeout:=0,
                UseSecondAPI:=useSecondApi,
                Hidesplash:=False,
                AddUserPrompt:=OtherPromptUnfilled,
                FileObject:=fileObject
            ))
            Await EnsureUIThread()

            llmResult = llmResult.Replace("<TEXTTOPROCESS>", "").Replace("</TEXTTOPROCESS>", "")

            If Not String.IsNullOrEmpty(llmResult) Then
                llmResult = Await AwaitWordModelRequestAsync(Function() PostCorrection(llmResult, useSecondApi))
                Await EnsureUIThread()
            End If

            If String.IsNullOrWhiteSpace(llmResult) Then
                ShowCustomMessageBox("The LLM did not return any content to process.")
                Return ""
            End If

            ' 6) Write back: selection or whole note
            Dim targetRange As Word.Range = If(hasRealSelection, sel.Duplicate, noteRange.Duplicate)

            Try
                If targetRange.End > targetRange.Start Then targetRange.End -= 1
            Catch
            End Try

            ' Clear + insert (footnotes accept formatted insertion like main doc text)
            Try
                targetRange.Text = ""
            Catch
            End Try

            ' Insert formatted content into footnote/endnote text (use the main document markdown pipeline)
            Dim trSel As Word.Selection = app.Selection
            trSel.SetRange(targetRange.Start, targetRange.End)
            trSel.Select()

            ' Reuse your main inserter (HTML/Markdown -> Word)
            InsertTextWithMarkdown(trSel, llmResult, TrailingCR:=False, AddTrailingIfNeeded:=True)

            Return ""

        Catch ex As System.Exception When IsWordCommandCancellation(ex)
            Throw
        Catch ex As System.Exception
            ReportWordCommandFailure("ProcessFootnote", ex, "Inky could not update this footnote or endnote. Please try again.")
            Return ""
        End Try
    End Function


    ''' <summary>
    ''' Builds compact, read-only context describing paragraph numbering for the range.
    ''' Emits up to two independent blocks:
    '''   &lt;PARAGRAPHNUMBERS&gt; — automatic paragraph numbering as exposed by Word
    '''       (ListFormat.ListString, e.g. "I.", "a)", "1.1", "1"), each entry prefixed
    '''       with its outline/list level (L1..L9 where available) so the model can
    '''       distinguish levels instead of flattening them.
    '''   &lt;MARGINNUMBERS&gt;    — the subset of paragraph numbers that Word renders in a
    '''       left-margin position (Randziffern / marginal numbers), reported separately
    '''       from the general paragraph numbering. Word SEQ fields remain a fallback path.
    ''' Each entry is paired with a short snippet of the paragraph start so the LLM can
    ''' correlate the number with its paragraph. Returns an empty string when the range
    ''' carries neither. The numbering is passed as separate context and is never inserted
    ''' into the reinsertable TEXTTOPROCESS.
    ''' </summary>
    Public Shared Function BuildParagraphNumberingContext(ByVal rng As Word.Range,
                                                         Optional ReadRangeText As System.Func(Of Microsoft.Office.Interop.Word.Range, System.String) = Nothing,
                                                         Optional includeHeadings As System.Boolean = False) As String
        Return ParagraphNumberingData(rng, ReadRangeText, includeHeadings, False)
    End Function

    ' Word chat needs the labels actually rendered in the supplied scope.
    ' Whether a stream identifies headings, paragraphs, captions or something
    ' else is a question about the text, not a consequence of indentation.
    Friend Shared Function BuildChatNumberingContext(rng As Microsoft.Office.Interop.Word.Range,
            ReadRangeText As System.Func(Of Microsoft.Office.Interop.Word.Range, System.String),
            Optional includeHeadings As System.Boolean = False) As System.String
        Return ParagraphNumberingData(rng, ReadRangeText, includeHeadings, True)
    End Function

    Private Shared Function ParagraphNumberingData(rng As Microsoft.Office.Interop.Word.Range,
            ReadRangeText As System.Func(Of Microsoft.Office.Interop.Word.Range, System.String),
            includeHeadings As System.Boolean, chat As System.Boolean) As System.String
        Try
            If rng Is Nothing Then Return ""

            Dim paras As Word.Paragraphs = rng.Paragraphs
            If paras Is Nothing OrElse paras.Count = 0 Then Return ""

            ' Local helper: normalize and cap a paragraph-start snippet.
            Dim MakeSnippet As Func(Of String, String) =
                Function(raw As String) As String
                    Dim s As String = If(raw, "")
                    s = s.Replace(vbCr, " ").Replace(vbLf, " ").Replace(vbTab, " ").Trim()
                    If s.Length > 60 Then s = s.Substring(0, 60)
                    Return s
                End Function

            Dim incomplete As System.Boolean = False
            Dim rangeStart As System.Int32 = rng.Start
            Dim rangeEnd As System.Int32 = rng.End
            Dim sbList As New System.Text.StringBuilder()
            Dim sbMargin As New System.Text.StringBuilder()
            Dim counters As New System.Text.StringBuilder()
            Dim headings As New System.Text.StringBuilder()
            Dim titles As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            If includeHeadings Then
                Try
                    titles.Add(rng.Document.Styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleTitle).NameLocal)
                    titles.Add(rng.Document.Styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleSubtitle).NameLocal)
                Catch ex As System.Exception
                    SharedLibrary.SharedLibrary.RiCrashLogger.Breadcrumb("WordChat", "Title styles unavailable - " & ex.Message)
                End Try
            End If
            Dim headingLimit As System.Boolean = False

            ' Assign a stable, deterministic stream id to each distinct numbering source.
            ' Every automatic number is generated by a specific Word list (and SEQ
            ' numbers by their sequence name). Each native list instance identifies a
            ' same continuous sequence. We expose this as "S1", "S2", ... so the model
            ' can tell independent streams apart (e.g. a body outline vs. a continuous
            ' Randziffer sequence) WITHOUT any name- or geometry-based guessing.
            Dim streamIds As New Dictionary(Of String, String)(StringComparer.Ordinal)
            Dim StreamIdFor As Func(Of String, String) =
                Function(key As String) As String
                    Dim id As String = Nothing
                    If Not streamIds.TryGetValue(key, id) Then
                        id = "S" & (streamIds.Count + 1)
                        streamIds(key) = id
                    End If
                    Return id
                End Function

            For Each p As Word.Paragraph In paras
                Try
                    Dim pr As Word.Range = p.Range
                    Dim excerpt As Word.Range = pr.Duplicate
                    Dim first As System.Int32 = System.Math.Max(rangeStart, pr.Start)
                    Dim finish As System.Int32 = System.Math.Min(rangeEnd, pr.End)
                    If first >= finish Then Continue For
                    excerpt.SetRange(first, finish)
                    Dim snippet As System.String = Nothing

                    ' Use the same clipped excerpt and final text as the numbering metadata.
                    If includeHeadings AndAlso Not headingLimit Then
                        Try
                            Dim level As System.Int32 = CInt(p.OutlineLevel)
                            Dim nativeStyle As Microsoft.Office.Interop.Word.Style = TryCast(p.Style, Microsoft.Office.Interop.Word.Style)
                            Dim styleLabel As System.String = If(nativeStyle?.NameLocal, System.String.Empty)
                            If (level >= 1 AndAlso level <= 9) OrElse titles.Contains(styleLabel) Then
                                Dim headingText As System.String = MakeSnippet(If(ReadRangeText Is Nothing, excerpt.Text, ReadRangeText(excerpt)))
                                If headingText.Length > 0 Then headings.Append(styleLabel).Append(vbTab).AppendLine(headingText)
                                If headings.Length >= 12000 Then
                                    headingLimit = True
                                    SharedLibrary.SharedLibrary.RiCrashLogger.Breadcrumb("WordChat", "Heading context reached the metadata limit.")
                                End If
                            End If
                        Catch ex As System.Exception
                            SharedLibrary.SharedLibrary.RiCrashLogger.Breadcrumb("WordChat", "Heading metadata unavailable - " & ex.Message)
                        End Try
                    End If

                    ' ── Automatic list numbering: keep only numbered elements in PARAGRAPHNUMBERS ──
                    Dim lf As Word.ListFormat = pr.ListFormat
                    If lf.ListType <> Word.WdListType.wdListNoNumbering Then
                        Dim ls As String = Nothing
                        Try
                            ls = If(chat, ReferenceListLabel(lf), lf.ListString)
                        Catch
                            If chat Then incomplete = True
                            ls = Nothing
                        End Try

                        Dim isNumberedElement As Boolean = False

                        Try
                            If lf.ListType <> Word.WdListType.wdListBullet AndAlso
                               lf.ListType <> Word.WdListType.wdListPictureBullet AndAlso
                               Not String.IsNullOrEmpty(ls) Then

                                Dim trimmed As String = ls.Trim()

                                If trimmed <> "" Then
                                    isNumberedElement = chat OrElse
                                        System.Text.RegularExpressions.Regex.IsMatch(trimmed, "[\p{L}\p{N}]")
                                End If
                            End If
                        Catch
                            isNumberedElement = False
                        End Try

                        If isNumberedElement Then
                            snippet = MakeSnippet(If(ReadRangeText Is Nothing, excerpt.Text, ReadRangeText(excerpt)))
                            If ReadRangeText IsNot Nothing AndAlso snippet.Length = 0 Then Continue For
                            Dim lvl As Integer = 0
                            Try
                                lvl = lf.ListLevelNumber
                            Catch
                                lvl = 0
                            End Try

                            Dim tmplKey As String = "unknown:" & pr.Start.ToString(System.Globalization.CultureInfo.InvariantCulture)
                            Try
                                Dim sourceList As Microsoft.Office.Interop.Word.List = lf.List
                                If sourceList IsNot Nothing Then tmplKey = "list:" & sourceList.Range.Start.ToString(System.Globalization.CultureInfo.InvariantCulture)
                            Catch
                                ' No confirmed list identity. Keep this paragraph separate.
                            End Try

                            Dim streamId As String = StreamIdFor(tmplKey)

                            sbList.Append(streamId).Append(vbTab).
                                   Append("L").Append(lvl).Append(vbTab).
                                   Append(ls).Append(vbTab).
                                   Append(snippet).Append(vbLf)

                            If Not chat Then
                                ' Marginal numbers / Randziffern:
                                ' identify them from Word's own list-level positioning, not from
                                ' hard-coded indent values.
                                Try
                                    Dim numberPosition As System.Single = System.Single.NaN
                                    Dim textPosition As System.Single = System.Single.NaN

                                    Try
                                        If lvl >= 1 AndAlso lvl <= 9 Then
                                            Dim lt As Word.ListTemplate = lf.ListTemplate
                                            If lt IsNot Nothing Then
                                                Dim ll As Word.ListLevel = lt.ListLevels(lvl)
                                                If ll IsNot Nothing Then
                                                    numberPosition = ll.NumberPosition
                                                    textPosition = ll.TextPosition
                                                End If
                                            End If
                                        End If
                                    Catch
                                        numberPosition = System.Single.NaN
                                        textPosition = System.Single.NaN
                                    End Try

                                    Dim isMarginNumber As System.Boolean =
                                        (lf.ListType = Word.WdListType.wdListSimpleNumbering OrElse
                                         (lf.ListType = Word.WdListType.wdListOutlineNumbering AndAlso p.OutlineLevel = Word.WdOutlineLevel.wdOutlineLevelBodyText)) AndAlso
                                        Not System.Single.IsNaN(numberPosition) AndAlso
                                        Not System.Single.IsNaN(textPosition) AndAlso
                                        numberPosition <= 0.0F AndAlso
                                        textPosition > numberPosition

                                    If isMarginNumber Then
                                        sbMargin.Append(streamId).Append(vbTab).
                                                 Append(ls).Append(vbTab).
                                                 Append(snippet).Append(vbLf)
                                    End If
                                Catch
                                    ' Best-effort: ignore margin-number classification failures.
                                End Try
                            End If
                        End If
                    End If

                    ' ── Additional fallback for documents that realize margin numbers as SEQ fields ──
                    Try
                        Dim flds As Word.Fields = excerpt.Fields
                        If flds IsNot Nothing AndAlso flds.Count > 0 Then
                            For Each fld As Word.Field In flds
                                Dim isCounter As System.Boolean = If(chat, ReferenceCounter(fld), fld.Type = Word.WdFieldType.wdFieldSequence)
                                If isCounter AndAlso
                                   fld.Result.Start >= first AndAlso fld.Result.End <= finish Then
                                    Dim num As String = Nothing
                                    Try
                                        num = If(ReadRangeText Is Nothing, fld.Result.Text, ReadRangeText(fld.Result))
                                    Catch
                                        If chat Then incomplete = True
                                        num = Nothing
                                    End Try
                                    If Not String.IsNullOrWhiteSpace(num) Then
                                        If snippet Is Nothing Then snippet = MakeSnippet(If(ReadRangeText Is Nothing, excerpt.Text, ReadRangeText(excerpt)))
                                        Dim seqKey As System.String = If(chat, "field:" & fld.Result.Start.ToString(System.Globalization.CultureInfo.InvariantCulture), "seq:?")
                                        Try
                                            Dim code As String = fld.Code.Text
                                            Dim identifier = System.Text.RegularExpressions.Regex.Match(If(code, ""), "^\s*SEQ\s+(?:""(?<id>[^""]+)""|(?<id>[^\s\\]+))", System.Text.RegularExpressions.RegexOptions.IgnoreCase Or System.Text.RegularExpressions.RegexOptions.CultureInvariant)
                                            If identifier.Success Then seqKey = "seq:" & identifier.Groups("id").Value.ToUpperInvariant()
                                        Catch
                                            If chat Then incomplete = True
                                        End Try
                                        If chat Then
                                            counters.Append(StreamIdFor(seqKey)).Append(vbTab).Append(fld.Type.ToString()).Append(vbTab).
                                                Append(num.Trim()).Append(vbTab).Append(snippet).Append(vbLf)
                                            Continue For
                                        End If
                                        sbMargin.Append(StreamIdFor(seqKey)).Append(vbTab).
                                                 Append(num.Trim()).Append(vbTab).
                                                 Append(snippet).Append(vbLf)
                                    End If
                                End If
                            Next
                        End If
                    Catch ex As System.Exception
                        incomplete = True
                        System.Diagnostics.Debug.WriteLine("Word numbering field: " & ex.Message)
                    End Try
                Catch ex As System.Exception
                    incomplete = True
                    System.Diagnostics.Debug.WriteLine("Word paragraph numbering: " & ex.Message)
                End Try
            Next

            Dim result As New System.Text.StringBuilder()

            If chat AndAlso (sbList.Length > 0 OrElse counters.Length > 0) Then
                result.AppendLine("Read-only Word numbering in document order. Each row identifies a numbering source, its list level or counter type, the displayed label and the start of the corresponding paragraph. Source IDs are local metadata. A counter of unknown provenance has its own ID.").
                    AppendLine("Infer the role of each stream from its passages and heading structure. Check the full target text, including the extent of any continuation, before rewriting a reference. Numbering metadata is not searchable body text. Cite the actual target label when requested. If a target cannot be verified, flag it.")
                If sbList.Length > 0 Then result.AppendLine("<PARAGRAPHNUMBERS>").Append(sbList.ToString()).AppendLine("</PARAGRAPHNUMBERS>")
                If counters.Length > 0 Then result.AppendLine("<WORDCOUNTERS>").Append(counters.ToString()).AppendLine("</WORDCOUNTERS>")
            ElseIf sbList.Length > 0 Then
                result.Append("<PARAGRAPHNUMBERS>").Append(vbCrLf).
                       Append("The following are the automatic paragraph/heading numbers (as shown to the reader) for the numbered paragraphs in TEXTTOPROCESS. They are provided for your understanding only and are NOT part of the editable text. Each line contains: a numbering-stream id (e.g. S1, S2 — numbers sharing the same stream id belong to the same continuous, independent sequence, while different stream ids are unrelated sequences that may run in parallel), a tab, the outline level (L1 is the top level, L2 a sub-level, and so on), a tab, the number as shown, a tab, and the beginning of the corresponding paragraph. Treat numbers at different levels or in different streams as distinct (e.g. ""I."", ""a)"" and ""1."" are different). Cite the displayed labels in review findings. Keep generated labels out of editable replacement text; preserve numbering levels and streams.").Append(vbCrLf).
                       Append(sbList.ToString()).
                       Append("</PARAGRAPHNUMBERS>")
            End If

            If sbMargin.Length > 0 Then
                If result.Length > 0 Then result.Append(vbCrLf)
                result.Append("<MARGINNUMBERS>").Append(vbCrLf).
                       Append("The following are margin-positioned paragraph labels or displayed SEQ field results in TEXTTOPROCESS. A SEQ field can also number a caption; check its paragraph before treating it as a reference target. They are provided separately from the general paragraph numbering and are NOT part of the editable text. Each line contains: a stream id, a tab, the number as shown, a tab, and the beginning of the corresponding paragraph. Cite the applicable label when discussing a reference. Keep generated labels out of replacement text.").Append(vbCrLf).
                       Append(sbMargin.ToString()).
                       Append("</MARGINNUMBERS>")
            End If

            If Not chat AndAlso result.Length > 0 Then
                result.AppendLine().Append("For internal cross-references, match the cited label to the paragraph snippet in this document. Check the target text and relative order for above/below references. Use both numbering blocks. Report ambiguity or a target outside the supplied excerpt as unverified.")
            End If
            If headings.Length > 0 Then
                result.AppendLine().AppendLine("Read-only native heading styles and opening snippets in order. Use exact anchors from the original text only.").
                    Append(headings.ToString())
                If headingLimit Then result.AppendLine("This heading list is partial.")
            End If
            If incomplete Then result.AppendLine().Append("Word could not read all numbering metadata for this range. Treat unmatched references as unverified.")
            Return result.ToString()

        Catch ex As System.Exception
            If ReadRangeText IsNot Nothing Then Throw
            Debug.WriteLine($"BuildParagraphNumberingContext error: {ex.Message}")
            Return ""
        End Try
    End Function

    ' UTF-16 offsets in Text map to actual Word positions, not offsets in Range.Text.
    ' One native reference occupies an opaque token of any textual length. These tokens
    ' are transport only; neither the note body nor the displayed number is serialized.
    Friend NotInheritable Class ChatNoteProjection
        Friend ReadOnly Boundaries As New System.Collections.Generic.List(Of System.Int32)()
        Friend ReadOnly Flat As New System.Text.StringBuilder()
        Friend Text As System.String
        Friend ReadOnly Starts As New System.Collections.Generic.List(Of System.Int32)()
        Friend ReadOnly Finishes As New System.Collections.Generic.List(Of System.Int32)()
        Friend ReadOnly References As New System.Collections.Generic.List(Of (First As System.Int32, Finish As System.Int32, Token As System.String))()
    End Class

    Friend Shared Function ReadChatNoteProjection(src As Microsoft.Office.Interop.Word.Range) As ChatNoteProjection
        Dim splits As System.Int32 = 0
        Return ReadWordStory(src, True, splits)
    End Function

    ' A verified document map can also provide the cursor window. Never cut
    ' through a note token or a character sharing one physical position.
    Friend Shared Function ChatCursorWindow(map As ChatNoteProjection, cursor As System.Int32, radius As System.Int32) As System.String
        If map Is Nothing OrElse map.Text Is Nothing OrElse map.Starts.Count <> map.Text.Length OrElse
            map.Finishes.Count <> map.Text.Length OrElse radius < 0 Then Throw New System.IO.InvalidDataException("Invalid document position map.")
        Dim first As System.Int32 = 0
        While first < map.Starts.Count AndAlso map.Starts(first) < cursor - radius
            first += 1
        End While
        Dim cut As System.Int32 = first
        While cut < map.Finishes.Count AndAlso map.Finishes(cut) <= cursor
            cut += 1
        End While
        Dim last As System.Int32 = cut
        While last < map.Finishes.Count AndAlso map.Finishes(last) <= CLng(cursor) + radius
            last += 1
        End While
        Return map.Text.Substring(first, cut - first) & "[cursor is here]" & map.Text.Substring(cut, last - cut)
    End Function

    ' Preserve the original projection on both sides. A large range can fail
    ' Word's revision/XML coordinate check even when both halves are provable.
    ' Do not fall back to raw Range.Text or omit an unreadable paragraph.
    Private Shared Function ReadWordStory(src As Microsoft.Office.Interop.Word.Range, withNotes As System.Boolean,
                                          ByRef splits As System.Int32) As ChatNoteProjection
        Try
            If withNotes Then
                Dim mapped = ReadWordStoryPart(src)
                If mapped.Starts.Count <> mapped.Text.Length OrElse mapped.Finishes.Count <> mapped.Text.Length OrElse
                    mapped.References.Count <> mapped.Boundaries.Count Then Throw New System.IO.InvalidDataException("Incomplete Word position map.")
                Return mapped
            End If
            Return New ChatNoteProjection With {.Text = ReadVisibleProjection(src, Nothing, chatSource:=True)}
        Catch ex As System.Exception When (TypeOf ex Is System.IO.InvalidDataException OrElse
                                          TypeOf ex Is System.Runtime.InteropServices.COMException OrElse
                                          TypeOf ex Is System.Xml.XmlException)
            If src Is Nothing OrElse splits >= 64 OrElse src.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory Then Throw
            Dim first As System.Int32 = src.Start
            Dim last As System.Int32 = src.End
            If last - first < 2 Then Throw
            Dim at As System.Int32 = first + (last - first) \ 2
            Dim part = src.Duplicate
            part.SetRange(at, at)
            Dim paragraph = part.Paragraphs.First.Range
            ' Either edge can be inside a multi-paragraph field. Only use
            ' a complete paragraph boundary outside all protected envelopes.
            Dim boundary As System.Int32 = -1
            For Each candidate As System.Int32 In {paragraph.Start, paragraph.End}
                If candidate <= first OrElse candidate >= last Then Continue For
                Dim safe As System.Boolean = True
                For Each field As Microsoft.Office.Interop.Word.Field In src.Fields
                    If field.Code.Start - 1 < candidate AndAlso field.Result.End + 1 > candidate Then
                        safe = False
                        Exit For
                    End If
                Next
                If Not safe Then Continue For
                For Each shape As Microsoft.Office.Interop.Word.InlineShape In src.InlineShapes
                    Dim mark = shape.Range
                    If mark.Start < candidate AndAlso mark.End > candidate Then
                        safe = False
                        Exit For
                    End If
                Next
                If safe Then
                    boundary = candidate
                    Exit For
                End If
            Next
            If boundary < 0 Then Throw
            at = boundary
            splits += 1
            Dim info As System.String = "Verified range retry " & first.ToString() & ".." & last.ToString() &
                " at=" & at.ToString() & " cause=" & ex.GetType().Name & " " & ex.HResult.ToString("X8")
            System.Diagnostics.Trace.WriteLine("WordChat." & info)
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.Breadcrumb("WordChat", info)
            Dim rightRange = src.Duplicate
            part.SetRange(first, at)
            rightRange.SetRange(at, last)
            If part.Start <> first OrElse part.End <> at OrElse rightRange.Start <> at OrElse rightRange.End <> last Then Throw
            Dim left = ReadWordStory(part, withNotes, splits)
            Dim right = ReadWordStory(rightRange, withNotes, splits)
            If src.Start <> first OrElse src.End <> last OrElse part.Start <> first OrElse part.End <> at OrElse
                rightRange.Start <> at OrElse rightRange.End <> last Then Throw
            If withNotes Then
                If left.Starts.Count <> left.Text.Length OrElse left.Finishes.Count <> left.Text.Length OrElse
                    right.Starts.Count <> right.Text.Length OrElse right.Finishes.Count <> right.Text.Length OrElse
                    (left.Finishes.Count > 0 AndAlso left.Finishes(left.Finishes.Count - 1) > at) OrElse
                    (right.Starts.Count > 0 AndAlso right.Starts(0) < at) Then Throw
                For Each offset As System.Int32 In right.Boundaries
                    left.Boundaries.Add(left.Flat.Length + offset)
                Next
                left.Flat.Append(right.Flat.ToString())
                left.References.AddRange(right.References)
                left.Starts.AddRange(right.Starts)
                left.Finishes.AddRange(right.Finishes)
            End If
            left.Text &= right.Text
            Return left
        End Try
    End Function

    Private Shared Function ReadWordStoryPart(src As Microsoft.Office.Interop.Word.Range) As ChatNoteProjection
        Dim result As New ChatNoteProjection()
        If src.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory Then
            Throw New System.InvalidOperationException("Word note anchors require the main text story.")
        End If
        ' Iterate the DOCUMENT collections: numbering restarts and a selection starting
        ' at the second note must not renumber tokens. Read the actual Reference ranges,
        ' including custom reference marks; never identify notes by a printed digit.
        Dim first As System.Int32 = src.Start
        Dim finish As System.Int32 = src.End
        If src.Footnotes.Count > 0 Then
            For Each item As Microsoft.Office.Interop.Word.Footnote In src.Document.Footnotes
                AddChatNoteReference(result, first, finish, item.Reference, "FN", item.Index)
            Next
        End If
        If src.Endnotes.Count > 0 Then
            For Each item As Microsoft.Office.Interop.Word.Endnote In src.Document.Endnotes
                AddChatNoteReference(result, first, finish, item.Reference, "EN", item.Index)
            Next
        End If
        result.References.Sort(Function(a, b) a.First.CompareTo(b.First))
        result.Text = ReadVisibleProjection(src, result, chatSource:=True)
        Return result
    End Function

    Private Shared Sub AddChatNoteReference(output As ChatNoteProjection, first As System.Int32, finish As System.Int32,
                                             mark As Microsoft.Office.Interop.Word.Range, kind As System.String, index As System.Int32)
        Dim a As System.Int32 = mark.Start
        Dim b As System.Int32 = mark.End
        If b <= first OrElse a >= finish Then Return
        If a < first OrElse b > finish OrElse a >= b Then Throw New System.InvalidOperationException("The selection cuts through a native note reference.")
        output.References.Add((a, b, "[[RI-" & kind & ":" & index.ToString(System.Globalization.CultureInfo.InvariantCulture) & "]]"))
    End Sub

    ''' <summary>
    ''' Returns the final source projection without deleted/move-from revisions or field codes.
    ''' Uses physical ranges without changing the document's revision view.
    ''' Mapping failures are surfaced rather than returning ghost deletion text.
    ''' </summary>
    ''' <param name="src">Word range to extract visible text from.</param>
    ''' <returns>Text with deletions omitted and insertions preserved.</returns>
    Public Function GetVisibleText(ByVal src As Microsoft.Office.Interop.Word.Range) As System.String
        Return ReadVisibleProjection(src, Nothing)
    End Function

    Friend Shared ReadOnly ChatInlineObjectCharacter As System.Char = Microsoft.VisualBasic.ChrW(&HFFFC)

    Friend Shared Function HasChatInlineObject(src As Microsoft.Office.Interop.Word.Range) As System.Boolean
        If src.Start >= src.End Then Return False
        For Each shape As Microsoft.Office.Interop.Word.InlineShape In src.InlineShapes
            Dim mark As Microsoft.Office.Interop.Word.Range = shape.Range
            If mark.Start < src.End AndAlso src.Start < mark.End Then Return True
        Next
        Return False
    End Function

    Friend Shared Function GetChatVisibleText(src As Microsoft.Office.Interop.Word.Range) As System.String
        Dim splits As System.Int32 = 0
        Return ReadWordStory(src, False, splits).Text
    End Function

    ' Project a single note body in its own story. Field envelopes are atomic
    ' tokens, including their codes, results, separators and end markers.
    Friend Shared Function ReadChatBodyProjection(src As Microsoft.Office.Interop.Word.Range) As ChatNoteProjection
        If src.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdFootnotesStory AndAlso
           src.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdEndnotesStory Then Throw New System.InvalidOperationException("Expected a note body.")
        Dim result As New ChatNoteProjection()
        result.Text = ReadVisibleProjection(src, result, chatSource:=True, maskFields:=True)
        Return result
    End Function

    ' Apply exclusions in Word positions BEFORE reading any strings. A tracked deletion,
    ' a field code or an object need not contribute its physical length to Range.Text.
    Private Shared Function ReadVisibleProjection(src As Microsoft.Office.Interop.Word.Range, map As ChatNoteProjection,
                                                  Optional chatSource As System.Boolean = False, Optional maskFields As System.Boolean = False) As System.String
        If src Is Nothing OrElse src.Start >= src.End Then Return System.String.Empty
        Dim first As System.Int32 = src.Start
        Dim finish As System.Int32 = src.End
        Dim excluded = BuildSurgicalTrackedDeletionSpans(src)
        For Each field As Microsoft.Office.Interop.Word.Field In src.Fields
            If maskFields Then
                Dim start As System.Int32 = field.Code.Start - 1
                Dim last As System.Int32 = field.Result.End + 1
                If start < first OrElse last > finish OrElse start >= last OrElse
                   map.References.Any(Function(item) item.First < last AndAlso start < item.Finish) Then
                    Throw New System.InvalidOperationException("This note contains a partial or nested field.")
                End If
                map.References.Add((start, last, "[[RI-XR:" & (map.References.Count + 1).ToString(System.Globalization.CultureInfo.InvariantCulture) & "]]"))
            Else
                excluded.Add(New SurgicalPositionSpan With {.StartPos = field.Code.Start - 1, .EndPos = field.Result.Start})
                excluded.Add(New SurgicalPositionSpan With {.StartPos = field.Result.End, .EndPos = field.Result.End + 1})
            End If
        Next
        excluded.Sort(Function(a, b) a.StartPos.CompareTo(b.StartPos))

        Dim marks As New System.Collections.Generic.List(Of (First As System.Int32, Finish As System.Int32, Token As System.String))()
        If map IsNot Nothing Then
            marks.AddRange(map.References)
            map.References.Clear() ' Repopulate only with notes that survive the exclusions.
        End If
        If chatSource Then
            For Each shape As Microsoft.Office.Interop.Word.InlineShape In src.InlineShapes
                Dim mark As Microsoft.Office.Interop.Word.Range = shape.Range
                If mark.Start < finish AndAlso first < mark.End Then
                    marks.Add((mark.Start, mark.End, ChatInlineObjectCharacter.ToString()))
                End If
            Next
        End If
        marks.Sort(Function(a, b) a.First.CompareTo(b.First))

        Dim piece As Microsoft.Office.Interop.Word.Range = src.Duplicate
        ' Read retained physical spans regardless of the review display. ShowAll applies
        ' to this duplicate, and the range retrieval mode below controls hidden/field text.
        If chatSource Then piece.ShowAll = True
        piece.TextRetrievalMode.IncludeHiddenText = Not chatSource
        piece.TextRetrievalMode.IncludeFieldCodes = Not chatSource
        Dim visible As New System.Text.StringBuilder()
        Dim cursor As System.Int32 = first
        Dim nextMark As System.Int32 = 0
        ' The final empty exclusion flushes the text after the last deletion/field.
        excluded.Add(New SurgicalPositionSpan With {.StartPos = finish, .EndPos = finish})
        For Each span As SurgicalPositionSpan In excluded
            Dim limit As System.Int32 = System.Math.Min(finish, span.StartPos)
            While cursor < limit AndAlso nextMark < marks.Count AndAlso marks(nextMark).First < limit
                Dim mark = marks(nextMark)
                nextMark += 1
                If mark.Finish <= cursor Then Continue While
                ' An InlineShape can span the field envelope of an embedded object.
                ' Emit it once at its first retained position and skip its opaque extent.
                ' Note references still require a complete, verifiable anchor.
                If mark.Token = ChatInlineObjectCharacter.ToString() Then
                    mark.First = System.Math.Max(cursor, mark.First)
                    mark.Finish = System.Math.Min(finish, mark.Finish)
                End If
                If mark.Token <> ChatInlineObjectCharacter.ToString() AndAlso (mark.First < cursor OrElse mark.Finish > limit) Then Throw New System.IO.InvalidDataException("A Word revision, field or range boundary splits a native reference.")
                AppendVisibleWordRange(piece, cursor, mark.First, visible, map, chatSource)
                visible.Append(mark.Token)
                If map IsNot Nothing Then
                    If mark.Token = ChatInlineObjectCharacter.ToString() Then
                        map.Flat.Append(mark.Token)
                    Else
                        map.Boundaries.Add(map.Flat.Length)
                        map.References.Add(mark)
                    End If
                    For i As System.Int32 = 1 To mark.Token.Length
                        map.Starts.Add(mark.First)
                        map.Finishes.Add(mark.Finish)
                    Next
                End If
                cursor = mark.Finish
            End While
            AppendVisibleWordRange(piece, cursor, limit, visible, map, chatSource)
            cursor = System.Math.Max(cursor, span.EndPos)
        Next
        Return visible.ToString()
    End Function

    Private Shared Sub AppendVisibleWordRange(piece As Microsoft.Office.Interop.Word.Range,
                                              first As System.Int32, finish As System.Int32,
                                              visible As System.Text.StringBuilder, map As ChatNoteProjection, chatSource As System.Boolean)
        If first >= finish Then Return
        piece.SetRange(first, finish)
        Dim value As System.String = If(piece.Text, System.String.Empty)
        If chatSource Then
            ' Word may expose an object as a text control, including a floating
            ' drawing anchor (0x08). Keep one UTF-16 unit with the same physical bounds.
            value = value.Replace(Microsoft.VisualBasic.ChrW(1), ChatInlineObjectCharacter).
                          Replace(Microsoft.VisualBasic.ChrW(8), ChatInlineObjectCharacter)
        End If
        If map Is Nothing Then
            visible.Append(value)
            Return
        End If
        ' Locate skew only in the affected part (hidden text, supplementary characters,
        ' Word controls). All UTF-16 units from a single Word position share its bounds.
        Dim width As System.Int32 = finish - first
        If width > 1 AndAlso value.Length > 0 AndAlso
           (value.Length <> width OrElse piece.Font.Hidden = Microsoft.Office.Interop.Word.WdConstants.wdUndefined) Then
            Dim middle As System.Int32 = first + width \ 2
            AppendVisibleWordRange(piece, first, middle, visible, map, chatSource)
            AppendVisibleWordRange(piece, middle, finish, visible, map, chatSource)
            Return
        End If
        If value.IndexOf(Microsoft.VisualBasic.ChrW(2)) >= 0 Then Throw New System.IO.InvalidDataException("Unmapped native note reference in the Word source.")
        visible.Append(value)
        map.Flat.Append(value)
        For i As System.Int32 = 0 To value.Length - 1
            Dim position As System.Int32 = If(width = 1, first, first + i)
            map.Starts.Add(position)
            map.Finishes.Add(position + 1)
        Next
    End Sub

    ''' <summary>
    ''' Merges overlapping or adjacent integer intervals, returning a sorted list of non-overlapping ranges.
    ''' </summary>
    ''' <param name="intervals">List of start/end tuples to merge.</param>
    ''' <returns>Merged intervals.</returns>
    Private Function MergeIntervals(ByVal intervals As List(Of (s As Integer, e As Integer))) _
    As List(Of (s As Integer, e As Integer))

        Dim result As New List(Of (s As Integer, e As Integer))()
        If intervals.Count = 0 Then
            Return result
        End If

        intervals.Sort(Function(a, b) a.s.CompareTo(b.s))
        Dim cur = intervals(0)

        For i As Integer = 1 To intervals.Count - 1
            Dim nxt = intervals(i)
            If nxt.s <= cur.e Then
                cur.e = System.Math.Max(cur.e, nxt.e)
            Else
                result.Add(cur)
                cur = nxt
            End If
        Next

        result.Add(cur)
        Return result
    End Function


    ''' <summary>
    ''' Applies regex-based find/replace pairs from the LLM to the selected text with tracked changes.
    ''' Shows progress and handles cancellation; reports errors if patterns fail.
    ''' </summary>
    ''' <param name="regexResult">String containing pattern/replacement pairs from LLM.</param>
    Public Sub MarkupSelectedTextWithRegex(regexResult As String)
        Dim regexList As List(Of (Pattern As String, Replacement As String)) = ParseRegexString(regexResult)

        If regexList.Count = 0 Then
            ShowCustomMessageBox("The Regex markup method did Not work, As the the LLM delivered no valid regex patterns. You may want To retry.")
            Return
        End If

        Dim document As Microsoft.Office.Interop.Word.Document = Nothing
        Dim restoreTracking As System.Boolean = False
        Dim originalTracking As System.Boolean
        Dim progressStarted As System.Boolean = False
        Dim failure As System.String = Nothing
        Try
            Dim app As Microsoft.Office.Interop.Word.Application = Globals.ThisAddIn.Application
            Dim selectedRange As Microsoft.Office.Interop.Word.Range = app.Selection.Range.Duplicate
            RequireRegexSelection(selectedRange, app.Selection.Range)
            document = selectedRange.Document
            Dim marker As System.String = RegexMarkupMarker(selectedRange.Text, regexResult)
            originalTracking = document.TrackRevisions
            progressStarted = True
            ShowProgressBarInSeparateThread($"{AN} Regex Markup", "Applying changes...")
            ProgressBarModule.CancelOperation = False
            restoreTracking = True
            document.TrackRevisions = True
            GlobalProgressMax = regexList.Count + 1
            Using BeginMarkupAuthorScope(app)
                Try
                    Dim index As System.Int32 = 0
                    For Each pair As (Pattern As System.String, Replacement As System.String) In regexList
                        System.Windows.Forms.Application.DoEvents()
                        If (GetAsyncKeyState(VK_ESCAPE) And &H8001) <> 0 Then Exit For
                        If selectedRange.Start >= selectedRange.End Then Exit For
                        If app.ActiveDocument IsNot document Then Throw New System.InvalidOperationException("The active Word document changed.")
                        If Not SearchAndReplace(pair.Pattern, pair.Replacement, selectedRange, marker) Then Exit For
                        index += 1
                        GlobalProgressValue = index
                        GlobalProgressLabel = $"Search & Replace command {index} of {regexList.Count}"
                    Next
                Finally
                    ' Escape and errors must not leave internal characters in the user's text.
                    RemoveRegexMarkers(selectedRange, marker)
                End Try
            End Using
            If app.ActiveDocument Is document Then selectedRange.Collapse(Microsoft.Office.Interop.Word.WdCollapseDirection.wdCollapseEnd)
            If app.ActiveDocument Is document Then selectedRange.Select()
        Catch ex As System.Exception
            failure = "Word stopped the markup. Check the original selection. " & ex.Message
        Finally
            If restoreTracking Then
                Try
                    document.TrackRevisions = originalTracking
                Catch ex As System.Exception
                    failure &= System.Environment.NewLine & "Check Track Changes in the original document. " & ex.Message
                End Try
            End If
            If progressStarted Then
                Try
                    ProgressBarModule.CancelOperation = True
                Catch ex As System.Exception
                    System.Diagnostics.Trace.TraceWarning("Word markup progress cleanup failed. {0}", ex.Message)
                End Try
            End If
        End Try
        If Not System.String.IsNullOrEmpty(failure) Then
            System.Diagnostics.Trace.TraceWarning("Regex markup. {0}", failure)
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox(failure.Trim(), "Error")
        End If
    End Sub

    ''' <summary>
    ''' Parses regex result string into pattern/replacement tuples. Splits by RegexSeparator2, then by RegexSeparator1.
    ''' Deduplicates identical pairs.
    ''' </summary>
    ''' <param name="input">Raw LLM regex output.</param>
    ''' <returns>List of pattern/replacement pairs.</returns>
    Private Function ParseRegexString(input As String) As List(Of (String, String))
        Dim result As New List(Of (String, String))
        Dim entries() As String = input.Split(New String() {RegexSeparator2}, StringSplitOptions.RemoveEmptyEntries)

        For Each entry In entries
            Dim parts() As String = entry.Split(New String() {RegexSeparator1}, StringSplitOptions.None)

            If parts.Length = 2 Then
                Dim key As String = parts(0).Trim()
                Dim value As String = parts(1).Trim()

                ' Only add if the tuple does not yet exist in result
                If Not result.Any(Function(item) item.Item1 = key AndAlso item.Item2 = value) Then
                    result.Add((key, value))
                End If
            End If
        Next

        Return result
    End Function

    Private Shared Sub RequireRegexSelection(expected As Microsoft.Office.Interop.Word.Range, actual As Microsoft.Office.Interop.Word.Range)
        If expected Is Nothing OrElse actual Is Nothing OrElse expected.Start >= expected.End OrElse
           expected.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory OrElse
           expected.Document IsNot actual.Document OrElse actual.StoryType <> expected.StoryType OrElse
           actual.Start <> expected.Start OrElse actual.End <> expected.End OrElse System.String.IsNullOrEmpty(actual.Text) Then
            Throw New System.InvalidOperationException("Select the original main text before using regex markup.")
        End If
    End Sub

    Private Shared Function RegexMarkupMarker(source As System.String, pairs As System.String) As System.String
        ' Use one complete, unused code point. A surrogate can also be part of an emoji.
        For value As System.Int32 = &HE000I To &HF8FFI
            Dim candidate As System.Char = Microsoft.VisualBasic.ChrW(value)
            If source.IndexOf(candidate) < 0 AndAlso pairs.IndexOf(candidate) < 0 Then Return candidate.ToString()
        Next
        Throw New System.InvalidOperationException("A temporary markup marker could not be reserved.")
    End Function

    Private Shared Sub RemoveRegexMarkers(scope As Microsoft.Office.Interop.Word.Range, marker As System.String)
        Dim limit As System.Int32 = scope.End
        While limit > scope.Start
            Dim hit As Microsoft.Office.Interop.Word.Range = scope.Duplicate
            hit.SetRange(scope.Start, limit)
            With hit.Find
                .ClearFormatting()
                .Text = marker
                .Forward = False
                .MatchWildcards = False
                .MatchWholeWord = False
                .Wrap = Microsoft.Office.Interop.Word.WdFindWrap.wdFindStop
                If Not .Execute() Then Exit While
            End With
            If hit.Start < scope.Start OrElse hit.End > limit OrElse hit.Start >= hit.End OrElse
               hit.StoryType <> scope.StoryType OrElse hit.Document IsNot scope.Document OrElse
               Not System.String.Equals(hit.Text, marker, System.StringComparison.Ordinal) Then
                Throw New System.InvalidOperationException("Word could not verify the markup marker inside the selection.")
            End If
            limit = hit.Start
            hit.Text = System.String.Empty
        End While
    End Sub

    ' A collapsed range means "continue to the end" to the general search helper.
    ' Never pass one from a selection-only operation.
    Private Function SearchAndReplace(oldText As System.String, newText As System.String,
                                      scope As Microsoft.Office.Interop.Word.Range, marker As System.String) As System.Boolean
        If System.String.IsNullOrEmpty(oldText) Then Return True
        Dim doc As Microsoft.Office.Interop.Word.Document = scope.Document
        Dim first As System.Int32 = scope.Start
        Dim limit As System.Int32 = scope.End
        Dim cursor As System.Int32 = first
        Dim replacement As System.String = newText
        If replacement.Length > 2 Then
            Dim split As System.Int32 = replacement.Length - 2
            If System.Char.IsLowSurrogate(replacement(split)) Then split -= 1
            replacement = replacement.Insert(split, marker)
        End If
        While cursor < limit
            If doc.Application.ActiveDocument IsNot doc OrElse scope.Start <> first OrElse scope.End <> limit OrElse
               scope.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory Then
                Throw New System.InvalidOperationException("The original Word selection changed during markup.")
            End If
            Dim remaining As Microsoft.Office.Interop.Word.Range = scope.Duplicate
            remaining.SetRange(cursor, limit)
            Dim hit As Microsoft.Office.Interop.Word.Range = Nothing
            If Not WordSearchHelper.FindLongTextAnchoredFastRange(remaining, oldText, hit, skipDeleted:=True,
                    viewOverride:=doc.Application.ActiveWindow.View) Then Exit While
            If (GetAsyncKeyState(VK_ESCAPE) And &H8001) <> 0 Then Return False
            If hit Is Nothing OrElse hit.Document IsNot doc OrElse hit.StoryType <> scope.StoryType OrElse
               hit.Start < cursor OrElse hit.End > limit OrElse hit.End <= hit.Start OrElse doc.Application.ActiveDocument IsNot doc OrElse
               scope.Start <> first OrElse scope.End <> limit Then
                Throw New System.InvalidOperationException("Word returned a match outside the original selection.")
            End If
            Dim deleted As System.Boolean = False
            For Each revision As Microsoft.Office.Interop.Word.Revision In hit.Revisions
                If revision.Type = Microsoft.Office.Interop.Word.WdRevisionType.wdRevisionDelete Then
                    deleted = True
                    Exit For
                End If
            Next
            cursor = hit.End
            If deleted Then Continue While
            Dim before As System.Int32 = doc.Content.End
            Dim matchStart As System.Int32 = hit.Start
            hit.Text = replacement
            ' Tracked deletions can keep their physical positions. Use the actual story delta.
            Dim delta As System.Int32 = doc.Content.End - before
            limit += delta
            cursor += delta
            If cursor < matchStart OrElse cursor > limit OrElse limit > doc.Content.End Then
                Throw New System.InvalidOperationException("Word could not verify the new selection boundary.")
            End If
            scope.SetRange(first, limit)
        End While
        Return True
    End Function


    ''' <summary>
    ''' Emits deterministic diagnostics for the Word-side Markdown conversion/paragraph-format
    ''' restore boundary. Diagnostic-only: never mutates the document.
    ''' </summary>
    Private Shared Sub DebugDumpMarkdownConversionParagraph(
        ByVal stage As System.String,
        ByVal paragraph As Microsoft.Office.Interop.Word.Paragraph,
        Optional ByVal note As System.String = Nothing
    )
        If paragraph Is Nothing Then
            System.Diagnostics.Debug.WriteLine("[MDLIST] " & stage & " paragraph=(null)")
            Return
        End If

        Dim paragraphRange As Microsoft.Office.Interop.Word.Range = paragraph.Range
        Dim paragraphText As System.String = System.String.Empty
        Try
            paragraphText = If(paragraphRange.Text, System.String.Empty)
            paragraphText = paragraphText.Replace(vbCr, "\r").Replace(vbLf, "\n")
            If paragraphText.Length > 220 Then paragraphText = paragraphText.Substring(0, 220) & "..."
        Catch exText As System.Exception
            paragraphText = "<text-error:" & exText.Message & ">"
        End Try

        Dim listTypeText As System.String = "<unavailable>"
        Dim listLevelText As System.String = "<unavailable>"
        Dim listStringText As System.String = "<unavailable>"
        Dim styleText As System.String = "<unavailable>"
        Dim leftIndentText As System.String = "<unavailable>"
        Dim firstLineIndentText As System.String = "<unavailable>"
        Dim rightIndentText As System.String = "<unavailable>"

        Try
            Dim listType As Microsoft.Office.Interop.Word.WdListType = paragraphRange.ListFormat.ListType
            listTypeText = CInt(listType).ToString(System.Globalization.CultureInfo.InvariantCulture) & ":" & listType.ToString()
        Catch exListType As System.Exception
            listTypeText = "<error:" & exListType.Message & ">"
        End Try

        Try
            listLevelText = paragraphRange.ListFormat.ListLevelNumber.ToString(System.Globalization.CultureInfo.InvariantCulture)
        Catch exLevel As System.Exception
            listLevelText = "<error:" & exLevel.Message & ">"
        End Try

        Try
            listStringText = System.Convert.ToString(paragraphRange.ListFormat.ListString, System.Globalization.CultureInfo.InvariantCulture).Replace(vbCr, "\r").Replace(vbLf, "\n")
        Catch exListString As System.Exception
            listStringText = "<error:" & exListString.Message & ">"
        End Try

        Try
            styleText = CType(paragraphRange.Style, Microsoft.Office.Interop.Word.Style).NameLocal
        Catch exStyle As System.Exception
            styleText = "<error:" & exStyle.Message & ">"
        End Try

        Try
            leftIndentText = paragraphRange.ParagraphFormat.LeftIndent.ToString(System.Globalization.CultureInfo.InvariantCulture)
            firstLineIndentText = paragraphRange.ParagraphFormat.FirstLineIndent.ToString(System.Globalization.CultureInfo.InvariantCulture)
            rightIndentText = paragraphRange.ParagraphFormat.RightIndent.ToString(System.Globalization.CultureInfo.InvariantCulture)
        Catch exIndent As System.Exception
            leftIndentText = "<error:" & exIndent.Message & ">"
        End Try

        System.Diagnostics.Debug.WriteLine(
            "[MDLIST] " & stage &
            If(System.String.IsNullOrEmpty(note), System.String.Empty, " note=" & note) &
            " range=" & paragraphRange.Start.ToString(System.Globalization.CultureInfo.InvariantCulture) &
            "-" & paragraphRange.End.ToString(System.Globalization.CultureInfo.InvariantCulture) &
            " listType=" & listTypeText &
            " level=" & listLevelText &
            " listString='" & listStringText & "'" &
            " style='" & styleText & "'" &
            " left=" & leftIndentText &
            " first=" & firstLineIndentText &
            " right=" & rightIndentText &
            " text='" & paragraphText & "'")
    End Sub

    Private Shared Sub DebugDumpMarkdownConversionSelection(
        ByVal stage As System.String,
        ByVal selection As Microsoft.Office.Interop.Word.Selection
    )
        If selection Is Nothing Then
            System.Diagnostics.Debug.WriteLine("[MDLIST] " & stage & " selection=(null)")
            Return
        End If

        Dim paragraphIndex As System.Int32 = 0
        For Each paragraph As Microsoft.Office.Interop.Word.Paragraph In selection.Range.Paragraphs
            paragraphIndex += 1
            DebugDumpMarkdownConversionParagraph(
                stage,
                paragraph,
                "paragraphIndex=" & paragraphIndex.ToString(System.Globalization.CultureInfo.InvariantCulture))
        Next
    End Sub

    ''' <summary>
    ''' Word can expose indentation copied into a document as U+00A0 rather than U+0020.
    ''' Markdig does not treat U+00A0 as Markdown indentation, so a visually indented child
    ''' list can otherwise become plain text. Keep this normalization deliberately local to
    ''' ConvertMarkdownToWord and deliberately narrow: only leading whitespace containing at
    ''' least one U+00A0 is normalized, and only when the first non-whitespace token is a
    ''' syntactically valid unordered or ordered Markdown list marker. Inline/typographic NBSPs
    ''' and indentation on every other kind of line remain byte-for-byte unchanged.
    ''' </summary>
    Private Shared Function NormalizeWordSelectionListIndentationForMarkdown(ByVal markdown As System.String) As System.String
        If System.String.IsNullOrEmpty(markdown) Then Return If(markdown, System.String.Empty)

        ' Word.Selection.Text uses paragraph marks (Chr(13)) rather than LF-only line breaks.
        ' Do not rely on RegexOptions.Multiline/^ here: .NET's multiline anchor is LF-oriented.
        ' Consume and preserve the exact line separator so the normalization works for CR, CRLF,
        ' LF, and the beginning of the selection without changing any other whitespace.
        Dim pattern As System.String =
            "(?<prefix>\A|\r\n|\r|\n)(?<indent>[ \t\u00A0]*\u00A0[ \t\u00A0]*)(?<marker>(?:[-+*]|\d{1,9}[.)]))(?=[ \t])"

        Dim replacements As System.Int32 = 0
        Dim normalized As System.String = System.Text.RegularExpressions.Regex.Replace(
            markdown,
            pattern,
            Function(match As System.Text.RegularExpressions.Match) As System.String
                Dim indent As System.String = match.Groups("indent").Value
                If indent.IndexOf(ChrW(&HA0)) < 0 Then Return match.Value

                replacements += 1
                Return match.Groups("prefix").Value &
                       indent.Replace(ChrW(&HA0), " "c) &
                       match.Groups("marker").Value
            End Function,
            System.Text.RegularExpressions.RegexOptions.CultureInvariant)

        If replacements > 0 Then
            System.Diagnostics.Debug.WriteLine(
                "[MDLIST] NORMALIZE_WORD_LIST_INDENTATION replacements=" &
                replacements.ToString(System.Globalization.CultureInfo.InvariantCulture))
        End If

        Return normalized
    End Function

    ''' <summary>
    ''' Normalizes the narrow Pandoc-flavoured constructs that commonly survive copy/paste into
    ''' the Word "Convert Markdown" helper but are not understood by Markdig's GFM-oriented
    ''' advanced extensions. This routine is deliberately local to ConvertMarkdownToWord so it
    ''' cannot change Markdown semantics in chat, Outlook, or other shared rendering surfaces.
    '''
    ''' Supported here:
    '''  - Pandoc raw-HTML fenced blocks: ```{=html} ... ```
    '''  - Pandoc raw inline HTML: `<br>`{=html} (plus the small HTML tag allow-list below)
    '''  - Pandoc "simple tables" with a dashed separator row and two or more columns.
    '''
    ''' Everything else is returned unchanged.
    ''' </summary>
    Private Shared Function NormalizePandocMarkdownForWordConversion(ByVal markdown As System.String) As System.String
        If System.String.IsNullOrEmpty(markdown) Then Return If(markdown, System.String.Empty)

        Dim result As System.String = NormalizePandocRawHtmlForWordConversion(markdown)
        result = NormalizePandocSimpleTablesForWordConversion(result)
        Return result
    End Function

    Private Shared Function NormalizePandocRawHtmlForWordConversion(ByVal markdown As System.String) As System.String
        If System.String.IsNullOrEmpty(markdown) Then Return If(markdown, System.String.Empty)

        Dim blockReplacements As System.Int32 = 0
        Dim inlineReplacements As System.Int32 = 0

        ' Word.Selection.Text normally separates paragraphs with CR-only characters. Do not use
        ' RegexOptions.Multiline/^ here: .NET multiline anchors are LF-oriented and therefore did
        ' not recognize Pandoc fences after Word paragraph marks. Parse lines explicitly instead.
        ' Only an exact Pandoc raw-HTML info string is unwrapped; ordinary fenced code remains code.
        Dim sourceLines As System.String() = System.Text.RegularExpressions.Regex.Split(markdown, "\r\n|\r|\n")
        Dim blockOutput As New System.Collections.Generic.List(Of System.String)(sourceLines.Length)
        Dim sourceIndex As System.Int32 = 0

        While sourceIndex < sourceLines.Length
            Dim openingFence As System.String = sourceLines(sourceIndex).Trim()
            If openingFence = "```{=html}" OrElse openingFence = "~~~{=html}" Then
                Dim fenceCharacter As System.Char = openingFence.Chars(0)
                Dim closingFence As System.String = New System.String(fenceCharacter, 3)
                Dim closingIndex As System.Int32 = sourceIndex + 1

                While closingIndex < sourceLines.Length AndAlso
                      sourceLines(closingIndex).Trim() <> closingFence
                    closingIndex += 1
                End While

                If closingIndex < sourceLines.Length Then
                    For htmlLineIndex As System.Int32 = sourceIndex + 1 To closingIndex - 1
                        blockOutput.Add(sourceLines(htmlLineIndex))
                    Next
                    blockReplacements += 1
                    sourceIndex = closingIndex + 1
                    Continue While
                End If
            End If

            blockOutput.Add(sourceLines(sourceIndex))
            sourceIndex += 1
        End While

        Dim result As System.String = System.String.Join(vbLf, blockOutput)

        ' Pandoc raw inline HTML syntax. Keep the allow-list intentionally aligned with HTML
        ' elements the existing Word insertion path already understands and transports safely.
        Dim rawInlinePattern As System.String =
            "`(?<html></?(?:br|strong|em|code|table|thead|tbody|tr|th|td|ul|ol|li|blockquote)\b[^`<>]*?/?>)`\{=html\}"

        result = System.Text.RegularExpressions.Regex.Replace(
            result,
            rawInlinePattern,
            Function(match As System.Text.RegularExpressions.Match) As System.String
                inlineReplacements += 1
                Return match.Groups("html").Value
            End Function,
            System.Text.RegularExpressions.RegexOptions.IgnoreCase Or
            System.Text.RegularExpressions.RegexOptions.CultureInvariant)

        If blockReplacements > 0 OrElse inlineReplacements > 0 Then
            System.Diagnostics.Debug.WriteLine(
                "[MDTABLE] PANDOC_RAW_HTML blockReplacements=" &
                blockReplacements.ToString(System.Globalization.CultureInfo.InvariantCulture) &
                " inlineReplacements=" &
                inlineReplacements.ToString(System.Globalization.CultureInfo.InvariantCulture))
        End If

        Return result
    End Function

    Private Shared Function TryGetPandocSimpleTableSeparatorStarts(
        ByVal line As System.String,
        ByRef columnStarts As System.Collections.Generic.List(Of System.Int32)) As System.Boolean

        columnStarts = Nothing
        If line Is Nothing Then Return False

        ' A simple-table separator must consist solely of structural whitespace and at least two
        ' runs of three-or-more dashes. Word may represent repeated ordinary spaces as NBSP in
        ' Selection.Text, so U+00A0 is accepted here only as table-structural whitespace. This
        ' strict shape still prevents prose rules / horizontal rules from being mistaken for tables.
        If Not System.Text.RegularExpressions.Regex.IsMatch(
            line,
            "^[ \t\u00A0]*-{3,}(?:[ \t\u00A0]+-{3,})+[ \t\u00A0]*$",
            System.Text.RegularExpressions.RegexOptions.CultureInvariant) Then
            Return False
        End If

        Dim dashRuns As System.Text.RegularExpressions.MatchCollection =
            System.Text.RegularExpressions.Regex.Matches(
                line,
                "-{3,}",
                System.Text.RegularExpressions.RegexOptions.CultureInvariant)

        If dashRuns.Count < 2 Then Return False

        ' Keep the intentionally ambiguous minimal shape "--- ---" as ordinary text. It is
        ' indistinguishable from prose made of short rules and is explicitly present in the
        ' regression corpus as a fast/invalid table. Real simple-table separators have at least
        ' one column rule wider than the Markdown minimum.
        Dim hasWideColumnRule As System.Boolean = False
        For Each dashRun As System.Text.RegularExpressions.Match In dashRuns
            If dashRun.Length >= 4 Then
                hasWideColumnRule = True
                Exit For
            End If
        Next
        If Not hasWideColumnRule Then Return False

        columnStarts = New System.Collections.Generic.List(Of System.Int32)(dashRuns.Count)
        For Each dashRun As System.Text.RegularExpressions.Match In dashRuns
            columnStarts.Add(dashRun.Index)
        Next

        Return True
    End Function

    Private Shared Function IsPandocSimpleTableOuterRule(ByVal line As System.String) As System.Boolean
        If line Is Nothing Then Return False
        Return System.Text.RegularExpressions.Regex.IsMatch(
            line,
            "^[ \t\u00A0]*-{3,}[ \t\u00A0]*$",
            System.Text.RegularExpressions.RegexOptions.CultureInvariant)
    End Function

    Private Shared Function ParsePandocSimpleTableRow(
        ByVal line As System.String,
        ByVal columnStarts As System.Collections.Generic.List(Of System.Int32)) As System.Collections.Generic.List(Of System.String)

        Dim cells As New System.Collections.Generic.List(Of System.String)()
        If columnStarts Is Nothing OrElse columnStarts.Count = 0 Then Return cells

        Dim safeLine As System.String = If(line, System.String.Empty)

        ' Prefer Pandoc's semantic column separator: two-or-more structural whitespace
        ' characters. Word can expose repeated source spaces as U+00A0 in Selection.Text, so
        ' treat NBSP like a separator only inside an already-recognized strict table candidate.
        ' This avoids changing NBSP semantics in ordinary prose. Use this path only when it yields
        ' the exact expected number of cells.
        Dim trimmedLine As System.String = safeLine.Trim()
        If trimmedLine.Length > 0 Then
            Dim splitCells As System.String() = System.Text.RegularExpressions.Regex.Split(
                trimmedLine,
                "[ \t\u00A0]{2,}",
                System.Text.RegularExpressions.RegexOptions.CultureInvariant)

            If splitCells.Length = columnStarts.Count Then
                For Each splitCell As System.String In splitCells
                    cells.Add(splitCell.Trim())
                Next
                Return cells
            End If
        End If

        ' Fallback to the separator-rule column starts. This preserves intentionally empty
        ' leading/middle cells and compact tables whose first columns contain only one space
        ' between values (for example "ID Name     Status").
        For columnIndex As System.Int32 = 0 To columnStarts.Count - 1
            Dim startPosition As System.Int32 = columnStarts(columnIndex)
            Dim endPosition As System.Int32 = If(
                columnIndex + 1 < columnStarts.Count,
                columnStarts(columnIndex + 1),
                safeLine.Length)

            If startPosition >= safeLine.Length Then
                cells.Add(System.String.Empty)
                Continue For
            End If

            endPosition = System.Math.Min(System.Math.Max(endPosition, startPosition), safeLine.Length)
            cells.Add(safeLine.Substring(startPosition, endPosition - startPosition).Trim())
        Next

        Return cells
    End Function

    Private Shared Function EscapeMarkdownPipeTableCell(ByVal value As System.String) As System.String
        If System.String.IsNullOrEmpty(value) Then Return If(value, System.String.Empty)

        Dim output As New System.Text.StringBuilder(value.Length + 8)
        For index As System.Int32 = 0 To value.Length - 1
            Dim currentCharacter As System.Char = value(index)
            If currentCharacter = "|"c Then
                Dim precedingBackslashes As System.Int32 = 0
                Dim lookBehind As System.Int32 = index - 1
                While lookBehind >= 0 AndAlso value(lookBehind) = "\"c
                    precedingBackslashes += 1
                    lookBehind -= 1
                End While

                If precedingBackslashes Mod 2 = 0 Then output.Append("\"c)
            End If

            output.Append(currentCharacter)
        Next

        Return output.ToString()
    End Function

    Private Shared Function BuildMarkdownPipeTableRow(ByVal cells As System.Collections.Generic.List(Of System.String)) As System.String
        Dim output As New System.Text.StringBuilder()
        output.Append("| ")

        For cellIndex As System.Int32 = 0 To cells.Count - 1
            If cellIndex > 0 Then output.Append(" | ")
            output.Append(EscapeMarkdownPipeTableCell(cells(cellIndex)))
        Next

        output.Append(" |")
        Return output.ToString()
    End Function

    Private Shared Function NormalizePandocSimpleTablesForWordConversion(ByVal markdown As System.String) As System.String
        If System.String.IsNullOrEmpty(markdown) Then Return If(markdown, System.String.Empty)

        ' Work line-wise using all line-ending forms Word/clipboard text can contain. We only
        ' rebuild the string if at least one strict simple-table block is recognized.
        Dim lines As System.String() = System.Text.RegularExpressions.Regex.Split(markdown, "\r\n|\r|\n")
        Dim outputLines As New System.Collections.Generic.List(Of System.String)(lines.Length)
        Dim convertedTables As System.Int32 = 0
        Dim lineIndex As System.Int32 = 0
        Dim activeFenceCharacter As System.Char = ChrW(0)
        Dim activeFenceLength As System.Int32 = 0

        While lineIndex < lines.Length
            ' Never reinterpret ordinary fenced code as a table. Pandoc {=html} fences were
            ' intentionally removed by NormalizePandocRawHtmlForWordConversion before this
            ' routine runs; all remaining backtick/tilde fences are opaque Markdown code.
            Dim trimmedCurrentLine As System.String = lines(lineIndex).TrimStart()
            Dim fenceMatch As System.Text.RegularExpressions.Match =
                System.Text.RegularExpressions.Regex.Match(
                    trimmedCurrentLine,
                    "^(?<fence>`{3,}|~{3,})",
                    System.Text.RegularExpressions.RegexOptions.CultureInvariant)

            If activeFenceLength > 0 Then
                outputLines.Add(lines(lineIndex))
                If fenceMatch.Success AndAlso
                   fenceMatch.Groups("fence").Value.Chars(0) = activeFenceCharacter AndAlso
                   fenceMatch.Groups("fence").Value.Length >= activeFenceLength Then
                    activeFenceCharacter = ChrW(0)
                    activeFenceLength = 0
                End If
                lineIndex += 1
                Continue While
            ElseIf fenceMatch.Success Then
                activeFenceCharacter = fenceMatch.Groups("fence").Value.Chars(0)
                activeFenceLength = fenceMatch.Groups("fence").Value.Length
                outputLines.Add(lines(lineIndex))
                lineIndex += 1
                Continue While
            End If

            Dim hasOuterRule As System.Boolean = False
            Dim headerIndex As System.Int32 = lineIndex
            Dim separatorIndex As System.Int32 = lineIndex + 1
            Dim columnStarts As System.Collections.Generic.List(Of System.Int32) = Nothing

            If lineIndex + 2 < lines.Length AndAlso
               IsPandocSimpleTableOuterRule(lines(lineIndex)) AndAlso
               TryGetPandocSimpleTableSeparatorStarts(lines(lineIndex + 2), columnStarts) Then
                hasOuterRule = True
                headerIndex = lineIndex + 1
                separatorIndex = lineIndex + 2
            ElseIf separatorIndex < lines.Length AndAlso
                   TryGetPandocSimpleTableSeparatorStarts(lines(separatorIndex), columnStarts) Then
                hasOuterRule = False
            Else
                outputLines.Add(lines(lineIndex))
                lineIndex += 1
                Continue While
            End If

            If System.String.IsNullOrWhiteSpace(lines(headerIndex)) Then
                outputLines.Add(lines(lineIndex))
                lineIndex += 1
                Continue While
            End If

            Dim headerCells As System.Collections.Generic.List(Of System.String) =
                ParsePandocSimpleTableRow(lines(headerIndex), columnStarts)

            Dim meaningfulHeaderCells As System.Int32 = 0
            For Each headerCell As System.String In headerCells
                If Not System.String.IsNullOrWhiteSpace(headerCell) Then meaningfulHeaderCells += 1
            Next

            If headerCells.Count < 2 OrElse meaningfulHeaderCells = 0 Then
                outputLines.Add(lines(lineIndex))
                lineIndex += 1
                Continue While
            End If

            Dim bodyRows As New System.Collections.Generic.List(Of System.Collections.Generic.List(Of System.String))()
            Dim scanIndex As System.Int32 = separatorIndex + 1
            Dim consumedClosingRule As System.Boolean = False

            While scanIndex < lines.Length
                Dim candidateLine As System.String = lines(scanIndex)

                If hasOuterRule AndAlso IsPandocSimpleTableOuterRule(candidateLine) Then
                    consumedClosingRule = True
                    scanIndex += 1
                    Exit While
                End If

                If System.String.IsNullOrWhiteSpace(candidateLine) Then
                    ' Pandoc's ruled simple-table form may contain visually blank separator
                    ' lines between rows; keep scanning until the closing rule. The unruled form
                    ' uses a blank line as the table terminator.
                    If hasOuterRule Then
                        scanIndex += 1
                        Continue While
                    End If
                    Exit While
                End If

                If candidateLine.TrimStart().StartsWith("#", System.StringComparison.Ordinal) Then Exit While

                Dim rowCells As System.Collections.Generic.List(Of System.String) =
                    ParsePandocSimpleTableRow(candidateLine, columnStarts)

                If rowCells.Count <> headerCells.Count Then Exit While
                bodyRows.Add(rowCells)
                scanIndex += 1
            End While

            If bodyRows.Count = 0 Then
                outputLines.Add(lines(lineIndex))
                lineIndex += 1
                Continue While
            End If

            outputLines.Add(BuildMarkdownPipeTableRow(headerCells))

            Dim separatorCells As New System.Collections.Generic.List(Of System.String)(headerCells.Count)
            For separatorCellIndex As System.Int32 = 0 To headerCells.Count - 1
                separatorCells.Add("---")
            Next
            outputLines.Add(BuildMarkdownPipeTableRow(separatorCells))

            For Each bodyRow As System.Collections.Generic.List(Of System.String) In bodyRows
                outputLines.Add(BuildMarkdownPipeTableRow(bodyRow))
            Next

            convertedTables += 1
            lineIndex = scanIndex

            If hasOuterRule AndAlso Not consumedClosingRule Then
                System.Diagnostics.Debug.WriteLine(
                    "[MDTABLE] SIMPLE_TABLE missing closing rule near sourceLine=" &
                    (headerIndex + 1).ToString(System.Globalization.CultureInfo.InvariantCulture))
            End If
        End While

        If convertedTables = 0 Then Return markdown

        System.Diagnostics.Debug.WriteLine(
            "[MDTABLE] SIMPLE_TABLE converted=" &
            convertedTables.ToString(System.Globalization.CultureInfo.InvariantCulture))

        ' Markdig accepts LF regardless of Word's original paragraph-mark representation. Only
        ' recognized table blocks reach this rebuild path; untouched Markdown semantics are
        ' otherwise unchanged.
        Return System.String.Join(vbLf, outputLines)
    End Function

    ''' <summary>
    ''' Converts Markdown text to Word formatting in the current selection, preserving original paragraph styles where possible.
    ''' </summary>
    Public Shared Sub ConvertMarkdownToWord()
        Dim app As Word.Application = Globals.ThisAddIn.Application
        Dim sel As Word.Selection = app.Selection

        ' Capture a single representative "base" paragraph style + format from the current
        ' selection. This is the body style we want to preserve for plain paragraphs that the
        ' Markdown conversion leaves at the document default. It must NOT be forced back onto
        ' paragraphs that the conversion legitimately turns into headings or list items.
        Dim baseStyle As Object = Nothing
        Dim baseFormat As Word.ParagraphFormat = Nothing
        Try
            Dim firstPara As Word.Paragraph = sel.Range.Paragraphs(1)
            Try
                baseStyle = firstPara.Range.Style
            Catch
                baseStyle = Nothing
            End Try
            Try
                baseFormat = firstPara.Range.ParagraphFormat.Duplicate
            Catch
                baseFormat = Nothing
            End Try
        Catch
        End Try

        ' Resolve the document's default paragraph style name so we can distinguish paragraphs
        ' the conversion left "unstyled" (document default) from those it promoted to a heading,
        ' a list style, etc. Only default, non-list paragraphs receive the base style/format.
        Dim defaultStyleName As String = Nothing
        Try
            defaultStyleName = CType(app.ActiveDocument.Styles(Word.WdBuiltinStyle.wdStyleNormal), Word.Style).NameLocal
        Catch
            defaultStyleName = Nothing
        End Try

        ' Perform the conversion
        Dim selectedText As String = sel.Text
        Dim trailingCR As Boolean = (selectedText.EndsWith(vbCrLf) OrElse selectedText.EndsWith(vbLf) OrElse selectedText.EndsWith(vbCr))

        ' Word may expose leading indentation as U+00A0 even when the source text used normal
        ' spaces. Normalize only list-leading indentation before Markdig sees the selection.
        selectedText = NormalizeWordSelectionListIndentationForMarkdown(selectedText)

        ' Accept the narrow Pandoc-flavoured table/raw-HTML forms commonly produced by
        ' document converters. Keep this local to the Word command to avoid changing other
        ' Markdown surfaces that deliberately follow the existing shared Markdig contract.
        selectedText = NormalizePandocMarkdownForWordConversion(selectedText)

        InsertTextWithMarkdown(sel, selectedText, trailingCR, True)

        System.Diagnostics.Debug.WriteLine("[MDLIST] CONVERT_AFTER_INSERT before paragraph-format restore")
        DebugDumpMarkdownConversionSelection("CONVERT_AFTER_INSERT", sel)

        ' Re-apply the captured base style + format ONLY to paragraphs that the conversion left
        ' at the document default style AND without list formatting. Paragraphs that received a
        ' heading style, a list style, or automatic list numbering keep what the conversion
        ' produced, so titles and numbered/bulleted lists are no longer reset.
        Dim newParas As Word.Paragraphs = sel.Range.Paragraphs

        For Each p As Word.Paragraph In newParas
            Try
                Dim hasListFormat As Boolean = False
                Try
                    hasListFormat = (p.Range.ListFormat.ListType <> Word.WdListType.wdListNoNumbering)
                Catch
                    hasListFormat = False
                End Try

                Dim isDefaultStyle As System.Boolean = False
                Try
                    Dim curStyleName As System.String =
                        CType(p.Range.Style, Microsoft.Office.Interop.Word.Style).NameLocal
                    isDefaultStyle =
                        defaultStyleName IsNot Nothing AndAlso
                        System.String.Equals(
                            curStyleName,
                            defaultStyleName,
                            System.StringComparison.Ordinal)
                Catch
                    isDefaultStyle = False
                End Try

                ' Word can import a nested HTML <ol>/<ul> item as an ordinary paragraph that
                ' still carries the correct hanging indent but has ListType=wdListNoNumbering.
                ' Do not overwrite that structural indentation with the captured base paragraph
                ' format. The shared HTML renderer normally upgrades such a paragraph to a native
                ' Word list before we get here; this guard is the controlled fallback if Word
                ' refused that semantic repair.
                Dim hasImportedHangingIndent As System.Boolean = False
                Try
                    Dim currentLeftIndent As System.Single = p.Range.ParagraphFormat.LeftIndent
                    Dim currentFirstLineIndent As System.Single = p.Range.ParagraphFormat.FirstLineIndent
                    hasImportedHangingIndent =
                        currentLeftIndent > 0.5F AndAlso
                        currentFirstLineIndent < -0.5F
                Catch
                    hasImportedHangingIndent = False
                End Try

                ' Skip conversion-produced structure (headings/native lists) and preserve a
                ' structurally indented list fallback; restore base only to genuine plain body text.
                Dim restoreDecision As System.String
                If hasListFormat Then
                    restoreDecision = "SKIP_NATIVE_LIST"
                ElseIf hasImportedHangingIndent Then
                    restoreDecision = "SKIP_HANGING_INDENT_FALLBACK"
                ElseIf Not isDefaultStyle Then
                    restoreDecision = "SKIP_NON_DEFAULT_STYLE"
                Else
                    restoreDecision = "RESTORE_BASE_STYLE_AND_FORMAT"
                End If

                DebugDumpMarkdownConversionParagraph("CONVERT_BEFORE_RESTORE_DECISION", p, restoreDecision)

                If hasListFormat OrElse hasImportedHangingIndent OrElse Not isDefaultStyle Then Continue For

                If baseStyle IsNot Nothing Then p.Range.Style = baseStyle
                If baseFormat IsNot Nothing Then p.Range.ParagraphFormat = baseFormat
                DebugDumpMarkdownConversionParagraph("CONVERT_AFTER_BASE_RESTORE", p, restoreDecision)
            Catch
            End Try
        Next

        System.Diagnostics.Debug.WriteLine("[MDLIST] CONVERT_AFTER_RESTORE completed")
        DebugDumpMarkdownConversionSelection("CONVERT_AFTER_RESTORE", sel)
    End Sub

    Private Shared Function BuildMarkdownHeadingMarker(ByVal runId As System.String, ByVal index As System.Int32) As System.String
        Return "RIMDHEADING" & runId & "I" & index.ToString(System.Globalization.CultureInfo.InvariantCulture) & "END"
    End Function

    Private Shared Function GetNativeWordHeadingStyle(ByVal headingLevel As System.Int32) As Word.WdBuiltinStyle
        Select Case headingLevel
            Case 1
                Return Word.WdBuiltinStyle.wdStyleHeading1
            Case 2
                Return Word.WdBuiltinStyle.wdStyleHeading2
            Case 3
                Return Word.WdBuiltinStyle.wdStyleHeading3
            Case 4
                Return Word.WdBuiltinStyle.wdStyleHeading4
            Case 5
                Return Word.WdBuiltinStyle.wdStyleHeading5
            Case Else
                Return Word.WdBuiltinStyle.wdStyleHeading6
        End Select
    End Function

    ''' <summary>
    ''' Converts semantic HTML heading markers inserted by InsertTextWithMarkdown into native
    ''' Word Heading 1..6 paragraph styles. Word's HTML clipboard importer otherwise keeps the
    ''' visual heading formatting as direct formatting while reporting Style=Normal; the later
    ''' base-format restore would then mistake the heading for ordinary body text.
    ''' </summary>
    Private Shared Sub ApplyNativeMarkdownHeadingStylesAndRemoveMarkers(
        ByVal insertedRange As Microsoft.Office.Interop.Word.Range,
        ByVal headingMarkers As System.Collections.Generic.Dictionary(Of System.String, Word.WdBuiltinStyle))

        If insertedRange Is Nothing OrElse headingMarkers Is Nothing OrElse headingMarkers.Count = 0 Then Return

        Dim appliedCount As System.Int32 = 0

        For Each paragraph As Microsoft.Office.Interop.Word.Paragraph In insertedRange.Paragraphs
            Dim paragraphText As System.String = System.String.Empty
            Try
                paragraphText = If(paragraph.Range.Text, System.String.Empty)
            Catch ex As System.Exception
                System.Diagnostics.Debug.WriteLine("[MDLIST] HEADING read failed: " & ex.Message)
                Continue For
            End Try

            For Each markerEntry As System.Collections.Generic.KeyValuePair(Of System.String, Word.WdBuiltinStyle) In headingMarkers
                Dim markerPosition As System.Int32 = paragraphText.IndexOf(markerEntry.Key, System.StringComparison.Ordinal)
                If markerPosition < 0 Then Continue For

                Try
                    ' Apply the semantic Word paragraph style first. This preserves inline
                    ' character formatting while making the paragraph a real Heading instead of
                    ' Normal plus direct formatting.
                    paragraph.Range.Style = markerEntry.Value

                    Dim markerRange As Microsoft.Office.Interop.Word.Range = paragraph.Range.Duplicate
                    markerRange.Start = paragraph.Range.Start + markerPosition
                    markerRange.End = markerRange.Start + markerEntry.Key.Length
                    markerRange.Text = System.String.Empty

                    appliedCount += 1
                    System.Diagnostics.Debug.WriteLine(
                        "[MDLIST] HEADING_NATIVE_STYLE style=" & markerEntry.Value.ToString() &
                        " range=" & paragraph.Range.Start.ToString(System.Globalization.CultureInfo.InvariantCulture) &
                        "-" & paragraph.Range.End.ToString(System.Globalization.CultureInfo.InvariantCulture))
                Catch ex As System.Exception
                    System.Diagnostics.Debug.WriteLine("[MDLIST] HEADING apply failed: " & ex.Message)
                End Try

                Exit For
            Next
        Next

        ' Never leave an internal marker visible in the document, even when Word rejected a
        ' style assignment for one paragraph. Remove any remaining marker text deterministically.
        For Each marker As System.String In headingMarkers.Keys
            For Each paragraph As Microsoft.Office.Interop.Word.Paragraph In insertedRange.Paragraphs
                Try
                    Dim paragraphText As System.String = If(paragraph.Range.Text, System.String.Empty)
                    Dim markerPosition As System.Int32 = paragraphText.IndexOf(marker, System.StringComparison.Ordinal)
                    If markerPosition < 0 Then Continue For

                    Dim markerRange As Microsoft.Office.Interop.Word.Range = paragraph.Range.Duplicate
                    markerRange.Start = paragraph.Range.Start + markerPosition
                    markerRange.End = markerRange.Start + marker.Length
                    markerRange.Text = System.String.Empty
                Catch ex As System.Exception
                    System.Diagnostics.Debug.WriteLine("[MDLIST] HEADING marker cleanup failed: " & ex.Message)
                End Try
            Next
        Next

        If appliedCount <> headingMarkers.Count Then
            System.Diagnostics.Debug.WriteLine(
                "[MDLIST] HEADING_NATIVE_STYLE incomplete expected=" &
                headingMarkers.Count.ToString(System.Globalization.CultureInfo.InvariantCulture) &
                " applied=" & appliedCount.ToString(System.Globalization.CultureInfo.InvariantCulture))
        End If
    End Sub

    Private Shared Function BuildMarkdownOpaqueToken(kind As String, index As Integer) As String
        Return "RIMDOPAQUE" & kind & index.ToString(System.Globalization.CultureInfo.InvariantCulture) & "TOKENEND"
    End Function

    Private Shared Sub EnsureMarkdownOpaqueTokenSurvived(html As String, token As String)
        If String.IsNullOrEmpty(token) Then Return
        If html Is Nothing OrElse html.IndexOf(token, StringComparison.Ordinal) < 0 Then
            Throw New System.Exception("A protected Word placeholder was altered during Markdown/HTML conversion. The insertion was stopped to avoid corrupting fields or notes.")
        End If
    End Sub

    ''' <summary>
    ''' Inserts Markdown-formatted text into the selection, converting it to HTML then Word formatting.
    ''' Handles trailing CR and space preservation around the inserted content.
    ''' </summary>
    ''' <param name="selection">Target Word selection.</param>
    ''' <param name="Result">Markdown text to insert.</param>
    ''' <param name="TrailingCR">Whether original text ended with CR.</param>
    ''' <param name="AddTrailingIfNeeded">Add trailing CR if needed.</param>
    Public Shared Sub InsertTextWithMarkdown(selection As Microsoft.Office.Interop.Word.Selection, Result As String, Optional TrailingCR As Boolean = False, Optional AddTrailingIfNeeded As Boolean = False)

        If selection Is Nothing Then
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error in InsertTextWithMarkdown: The selection object is null", "Error")
            Return
        End If

        ' Extract the range from the selection
        Dim range As Microsoft.Office.Interop.Word.Range = selection.Range

        Dim LeadingTrailingSpace As Boolean = False

        Debug.WriteLine($"IM1-Range Start = {selection.Start}")
        Debug.WriteLine($"Range End = {selection.End}")
        Debug.WriteLine("TrailingCR = " & TrailingCR)
        Debug.WriteLine(selection.Text)

        If range.Start < range.End AndAlso Not TrailingCR Then
            Dim docStart As Integer = range.Document.Content.Start
            Dim docEnd As Integer = range.Document.Content.End

            If range.Start > docStart AndAlso range.End < docEnd Then
                Dim beforerange As Range = range.Document.Range(range.Start - 1, range.Start)
                Dim afterrange As Range = range.Document.Range(range.End - 1, range.End)

                Debug.WriteLine($"Beforetext='{beforerange.Text}'")
                Debug.WriteLine($"Aftertext='{afterrange.Text}'")
                If afterrange.Text.EndsWith(" "c) OrElse afterrange.Text.StartsWith(" "c) Then
                    LeadingTrailingSpace = True
                Else
                    LeadingTrailingSpace = False
                End If
            Else
                LeadingTrailingSpace = False
            End If
        End If

        Dim insertionStart As Integer = selection.Range.Start

        ' Result is already application text at this boundary. Do not apply a generic
        ' C/regex-style unescape here: ordinary prose and filesystem paths may legitimately
        ' contain sequences such as \r, \a, \n or \t, which must remain literal text.
        ' LaTeX normalization is handled later by the shared explicit allow-list only.

        ' IMPORTANT PIPELINE INVARIANT: serialized Word elements and other protected literal
        ' regions are opaque payloads. Mask them BEFORE any line-break, Markdown, LaTeX, or
        ' HTML preprocessing so their contents cannot be rewritten by an unrelated stage.
        Dim curlyPlaceholders As New List(Of String)()
        Dim singleCurlyPlaceholders As New List(Of String)()
        Dim anglePlaceholders As New List(Of String)()

        Result = System.Text.RegularExpressions.Regex.Replace(
            Result,
            "\{\{.*?\}\}",
            Function(m)
                curlyPlaceholders.Add(m.Value)
                Return BuildMarkdownOpaqueToken("C", curlyPlaceholders.Count - 1)
            End Function,
            RegexOptions.Singleline)

        Result = System.Text.RegularExpressions.Regex.Replace(
            Result,
            "\{[^{}]+\}",
            Function(m)
                singleCurlyPlaceholders.Add(m.Value)
                Return BuildMarkdownOpaqueToken("S", singleCurlyPlaceholders.Count - 1)
            End Function,
            RegexOptions.Singleline)

        Result = System.Text.RegularExpressions.Regex.Replace(
            Result,
            "<(?![/]?(?:p|br|div|span|strong|b|i|em|u|a|ul|ol|li|h[1-6]|table|tr|td|th|thead|tbody|img|hr|pre|code|blockquote)[ >/])[^>]+>",
            Function(m)
                anglePlaceholders.Add(m.Value)
                Return BuildMarkdownOpaqueToken("A", anglePlaceholders.Count - 1)
            End Function,
            RegexOptions.IgnoreCase Or RegexOptions.Singleline)

        ' Use exactly the same Markdown-to-HTML contract as Outlook and every other Office
        ' insertion path. Word-specific placeholder masking has already happened above; heading
        ' reconciliation remains Word-specific below the shared conversion boundary.
        Debug.WriteLine("Result=" & Result)

        Dim htmlResult As System.String =
            SLib.ConvertMarkdownToHtmlForWordInsertion(Result).Trim()

        ' Load the HTML into HtmlDocument
        Dim htmlDoc As New HtmlAgilityPack.HtmlDocument()
        Dim fullhtml As String
        htmlDoc.LoadHtml(htmlResult)

        ' Mark semantic HTML headings before the Word clipboard import. The importer keeps the
        ' visual CSS but commonly reports the resulting paragraph as Style=Normal. The marker
        ' lets us deterministically map each h1..h6 back to its Word paragraph after the paste
        ' and assign the native Heading 1..6 style before ConvertMarkdownToWord restores body
        ' paragraph formatting. This is intentionally HTML-semantic rather than font-size based.
        Dim headingMarkers As New System.Collections.Generic.Dictionary(Of System.String, Word.WdBuiltinStyle)(System.StringComparer.Ordinal)
        Dim headingNodes As HtmlAgilityPack.HtmlNodeCollection =
            htmlDoc.DocumentNode.SelectNodes("//h1 | //h2 | //h3 | //h4 | //h5 | //h6")

        If headingNodes IsNot Nothing Then
            Dim headingRunId As System.String = System.Guid.NewGuid().ToString("N")
            Dim headingIndex As System.Int32 = 0

            For Each headingNode As HtmlAgilityPack.HtmlNode In headingNodes
                headingIndex += 1

                Dim headingLevel As System.Int32 = 1
                If headingNode.Name.Length > 1 Then
                    System.Int32.TryParse(
                        headingNode.Name.Substring(1),
                        System.Globalization.NumberStyles.Integer,
                        System.Globalization.CultureInfo.InvariantCulture,
                        headingLevel)
                End If
                headingLevel = System.Math.Max(1, System.Math.Min(6, headingLevel))

                Dim headingMarker As System.String = BuildMarkdownHeadingMarker(headingRunId, headingIndex)
                headingMarkers.Add(headingMarker, GetNativeWordHeadingStyle(headingLevel))
                headingNode.PrependChild(htmlDoc.CreateTextNode(headingMarker))
            Next
        End If

        fullhtml = htmlDoc.DocumentNode.OuterHtml

        ' ============= RESTORE OPAQUE REGIONS AT THE LAST HTML BOUNDARY =============
        ' Keep protected payloads masked through line normalization, LaTeX normalization,
        ' Markdig, newline cleanup, and HtmlAgilityPack parsing. Restore only after the HTML
        ' structure is final, and encode the payload for HTML transport so Word receives the
        ' exact literal placeholder text for RestoreSpecialTextElements.
        For idx As Integer = 0 To curlyPlaceholders.Count - 1
            Dim token As String = BuildMarkdownOpaqueToken("C", idx)
            EnsureMarkdownOpaqueTokenSurvived(fullhtml, token)
            fullhtml = fullhtml.Replace(token, System.Net.WebUtility.HtmlEncode(curlyPlaceholders(idx)))
        Next

        For idx As Integer = 0 To singleCurlyPlaceholders.Count - 1
            Dim token As String = BuildMarkdownOpaqueToken("S", idx)
            EnsureMarkdownOpaqueTokenSurvived(fullhtml, token)
            fullhtml = fullhtml.Replace(token, System.Net.WebUtility.HtmlEncode(singleCurlyPlaceholders(idx)))
        Next

        For idx As Integer = 0 To anglePlaceholders.Count - 1
            Dim token As String = BuildMarkdownOpaqueToken("A", idx)
            EnsureMarkdownOpaqueTokenSurvived(fullhtml, token)
            fullhtml = fullhtml.Replace(token, System.Net.WebUtility.HtmlEncode(anglePlaceholders(idx)))
        Next
        ' ================================================================================

        Debug.WriteLine("HTML1=" & fullhtml)

        SLib.InsertTextWithFormat(fullhtml, range, True, Not TrailingCR)

        ' InsertTextWithFormat leaves Word's Selection collapsed at the end of the inserted
        ' content. Heading reconciliation must therefore use the actual inserted range, not
        ' selection.Range (which is empty at this point).
        Dim insertedHeadingEnd As System.Int32 = selection.Range.Start
        If insertedHeadingEnd > insertionStart AndAlso headingMarkers.Count > 0 Then
            Dim headingStartObject As System.Object = insertionStart
            Dim headingEndObject As System.Object = insertedHeadingEnd
            Dim insertedHeadingRange As Microsoft.Office.Interop.Word.Range =
                selection.Document.Range(Start:=headingStartObject, End:=headingEndObject)

            ApplyNativeMarkdownHeadingStylesAndRemoveMarkers(insertedHeadingRange, headingMarkers)
        End If

        range = range.Application.Selection.Range

        Debug.WriteLine($"IM3-Range Start = {selection.Start}")
        Debug.WriteLine($"Range End = {selection.End}")
        Debug.WriteLine("LeadingTrailingSpace = " & LeadingTrailingSpace)
        Debug.WriteLine("TrailingCR = " & TrailingCR)
        Debug.WriteLine(selection.Text)

        If LeadingTrailingSpace Then
            range.Collapse(WdCollapseDirection.wdCollapseEnd)
            range.InsertAfter(" ")
        End If

        Dim InsertionEnd As Integer = range.End

        Dim doc As Microsoft.Office.Interop.Word.Document = selection.Document
        selection.SetRange(insertionStart, InsertionEnd)
        selection.Select()

        Debug.WriteLine($"IM4-Range Start = {selection.Start}")
        Debug.WriteLine($"Range End = {selection.End}")
        Debug.WriteLine("LeadingTrailingSpace = " & LeadingTrailingSpace)
        Debug.WriteLine("TrailingCR = " & TrailingCR)
        Debug.WriteLine(selection.Text)
    End Sub

    ''' <summary>
    ''' Lightweight structure holding revision metadata (start, end, text, type, author) for efficient processing without repeated COM calls.
    ''' </summary>
    Private Structure RevInfo
        Public Start As Integer
        Public EndPos As Integer  ' Using EndPos instead of End to avoid keyword conflict
        Public Text As String
        Public Type As WdRevisionType
        Public Author As String
    End Structure

    ''' <summary>
    ''' Encodes Word revisions as HTML-style markup tags (ins/del) for LLM consumption.
    ''' Optionally filters by author name. Shows splash screen progress during collection.
    ''' </summary>
    ''' <param name="rng">Range containing revisions.</param>
    ''' <param name="TPMarkupName">Optional author name filter.</param>
    ''' <returns>Text with del/ins tags.</returns>
    Public Function AddMarkupTags(ByVal rng As Range, Optional ByVal TPMarkupName As String = Nothing) As String

        Dim splash As New SLib.SplashScreen("Coding markups...  counting")
        splash.Show()
        splash.Refresh()

        ' Quick exit for ranges without revisions
        Dim revCount As Integer = 0
        Try
            revCount = rng.Revisions.Count
        Catch ex As Exception
            splash.Close()
            Return rng.Text
        End Try

        If revCount = 0 Then
            splash.Close()
            Return rng.Text
        End If

        ' Get range boundaries
        Dim rangeStart As Integer = rng.Start
        Dim rangeEnd As Integer = rng.End
        Dim resultBuilder As New StringBuilder(rng.Text.Length * 2)

        ' Create a collection to hold all revision data in memory
        Dim revInfos As New List(Of RevInfo)(revCount)

        ' Collect all revision data in a single pass to minimize COM calls
        Dim i As Integer = 0
        For Each rev As Revision In rng.Revisions
            i += 1
            splash.UpdateMessage($"Collecting markups... {revCount - i} left")
            Try

                Try
                    Dim revRange As Range = rev.Range

                    Dim revStart As Integer = revRange.Start
                    Dim revEnd As Integer = revRange.End

                    ' Only process revisions that overlap with our range
                    If revEnd > rangeStart AndAlso revStart < rangeEnd Then
                        Dim revText As String = revRange.Text
                        Dim revType As WdRevisionType = rev.Type
                        Dim revAuthor As String = rev.Author

                        ' Create a value type to store data efficiently
                        revInfos.Add(New RevInfo() With {
                        .Start = revStart,
                        .EndPos = revEnd,
                        .Text = revText,
                        .Type = revType,
                        .Author = revAuthor
                    })
                    End If
                Catch ex As Exception
                    ' Skip this revision and continue
                    Continue For
                End Try
            Catch ex As Exception
                Debug.WriteLine($"AddMarkupTags: ERROR with revision {i}: {ex.Message}")
                ' Skip and continue with next revision
                Continue For
            End Try

        Next

        ' Sort revisions by start position
        revInfos.Sort(Function(a, b) a.Start.CompareTo(b.Start))

        ' Process document with minimal COM access
        Dim currentPos As Integer = rangeStart
        Dim ii As Integer = 0

        For Each info In revInfos

            splash.UpdateMessage("Coding markups... " & revInfos.Count - ii & " left")
            ii = ii + 1

            ' Add text before this revision
            If info.Start > currentPos Then
                Try
                    Debug.WriteLine($"AddMarkupTags: Getting text before revision: {currentPos} to {info.Start}")
                    Dim beforeText As String = rng.Document.Range(currentPos, info.Start).Text
                    resultBuilder.Append(beforeText)
                Catch ex As Exception
                    Debug.WriteLine($"AddMarkupTags: Error getting text before revision: {ex.Message}")
                    ' If we can't get the text, just continue
                End Try
            End If

            ' Check if we should include markup
            Dim includeMarkup As Boolean = String.IsNullOrEmpty(TPMarkupName) OrElse
            String.Equals(info.Author, TPMarkupName, StringComparison.OrdinalIgnoreCase)

            ' Add revision text with markup
            If includeMarkup Then
                Select Case info.Type
                    Case WdRevisionType.wdRevisionDelete
                        resultBuilder.Append("<del>").Append(info.Text).Append("</del>")
                        Debug.WriteLine($"AddMarkupTags: Added delete markup: {info.Text.Length} chars")
                    Case WdRevisionType.wdRevisionInsert
                        resultBuilder.Append("<ins>").Append(info.Text).Append("</ins>")
                        Debug.WriteLine($"AddMarkupTags: Added insert markup: {info.Text.Length} chars")
                    Case Else
                        resultBuilder.Append(info.Text)
                End Select
            Else
                resultBuilder.Append(info.Text)
            End If

            ' Update position
            currentPos = info.EndPos
        Next

        ' Add any remaining text
        If currentPos < rangeEnd Then
            Try
                Dim tailText As String = rng.Document.Range(currentPos, rangeEnd).Text
                resultBuilder.Append(tailText)
            Catch ex As Exception
                ' If we can't get the remaining text, just return what we have
            End Try
        End If

        splash.Close()

        Return resultBuilder.ToString()
    End Function

    ''' <summary>
    ''' Strips del/ins markup tags from text using regex, returning plain text.
    ''' </summary>
    ''' <param name="text">Markup-tagged text.</param>
    ''' <returns>Text without tags.</returns>
    Public Function RemoveMarkupTags(text As String) As String
        ' Remove <del>, </del>, <ins>, and </ins> tags using regular expressions
        Dim result As String = System.Text.RegularExpressions.Regex.Replace(text, "<del>|</del>|<ins>|</ins>", String.Empty)
        Return result
    End Function

    ''' <summary>
    ''' Creates tracked-change comparison by using Word's CompareDocuments on temporary docs, then pastes result into target range.
    ''' Compares two hidden scratch documents without creating or minimizing a document window.
    ''' </summary>
    ''' <param name="originalText">Original text.</param>
    ''' <param name="newText">Revised text.</param>
    ''' <param name="targetrange">Destination range for comparison output.</param>
    ''' <param name="paraformatinline">Whether inline paragraph format was used.</param>
    ''' <param name="noformatting">Skip formatting application.</param>
    Private Sub CompareAndInsertComparedoc(originalText As String, newText As String, targetrange As Range, Optional paraformatinline As Boolean = False, Optional noformatting As Boolean = True)

        Dim wordApp As Word.Application = Globals.ThisAddIn.Application
        Dim tempOriginalDoc As Word.Document = Nothing
        Dim tempNewDoc As Word.Document = Nothing
        Dim originalScreenUpdating As Boolean = wordApp.ScreenUpdating
        Dim rng As Word.Range

        ' Track the target document's TrackRevisions state so we can restore it
        Dim targetDoc As Word.Document = targetrange.Document
        Dim originalTrackRevisions As Boolean = targetDoc.TrackRevisions

        Dim splash As New SLib.SplashScreen("Creating markup using the Word compare functionality (ignore any flickering and press 'No' if prompted) ...")
        Try
            splash.Show()
            splash.Refresh()
            ' Keep screen updating disabled until both scratch documents have closed.
            wordApp.ScreenUpdating = False

            tempOriginalDoc = wordApp.Documents.Add(Visible:=False)
            tempNewDoc = wordApp.Documents.Add(Visible:=False)

            ' Insert original text into the first temporary document
            tempOriginalDoc.Content.Text = originalText

            ' Insert new text into the second temporary document
            tempNewDoc.Content.Text = newText

            ' Define the entire newly added text to be the range rng
            rng = tempNewDoc.Content
            If Not paraformatinline And Not noformatting Then
                ApplyParagraphFormat(rng)
            End If

            ' Write revisions into the prepared revised copy, which also carries the paragraph formatting.
            Dim comparisonDoc As Microsoft.Office.Interop.Word.Document = wordApp.CompareDocuments(
                OriginalDocument:=tempOriginalDoc,
                RevisedDocument:=tempNewDoc,
                Destination:=Microsoft.Office.Interop.Word.WdCompareDestination.wdCompareDestinationRevised,
                Granularity:=WdGranularity.wdGranularityWordLevel,
                CompareFormatting:=False,
                CompareCaseChanges:=False,
                CompareWhitespace:=False,
                CompareTables:=False,
                CompareHeaders:=False,
                CompareFootnotes:=False,
                CompareTextboxes:=False,
                CompareFields:=False,
                CompareComments:=False,
                CompareMoves:=False,
                RevisedAuthor:=GetMarkupAuthorOrCurrent(wordApp)
            )

            ' Copy the comparison document's content while keeping the original format
            comparisonDoc.Content.Copy()

            ' Disable TrackRevisions on the target document BEFORE pasting.
            ' If TrackRevisions is on, Word will record the entire paste as
            ' a new tracked insertion ON TOP of the revisions already embedded
            ' in the comparison document — causing the changed parts to appear
            ' both as tracked changes and as plain (duplicated) text.
            targetDoc.TrackRevisions = False

            ' Insert the compared content at the specified range
            targetrange.Paste()

            ' Re-enable TrackRevisions so that the pasted revisions (from the
            ' comparison document) are visible and any subsequent user edits
            ' continue to be tracked.
            targetDoc.TrackRevisions = True

        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error in CompareAndInsertComparedoc: " & ex.Message, "Error")
        Finally
            ' The comparison result is the revised scratch document. Close each scratch document once.
            For Each scratchDoc As Microsoft.Office.Interop.Word.Document In {tempNewDoc, tempOriginalDoc}
                If scratchDoc Is Nothing Then Continue For
                Try
                    scratchDoc.Close(SaveChanges:=Microsoft.Office.Interop.Word.WdSaveOptions.wdDoNotSaveChanges)
                Catch closeError As System.Exception
                    System.Diagnostics.Debug.WriteLine("Word compare scratch document cleanup failed: " & closeError.ToString())
                End Try
            Next
            Try
                targetDoc.TrackRevisions = originalTrackRevisions
            Finally
                Try
                    wordApp.ScreenUpdating = originalScreenUpdating
                Finally
                    splash.Close()
                End Try
            End Try

        End Try
    End Sub


    ''' <summary>
    ''' Generates inline diff markup using shared diff logic, optionally showing the result in a preview window or inserting it into the target range.
    ''' </summary>
    ''' <param name="text1">Original text.</param>
    ''' <param name="text2">Revised text.</param>
    ''' <param name="targetRange">Destination range.</param>
    ''' <param name="ShowInWindow">Display preview before inserting.</param>
    ''' <param name="TextforWindow">Window caption.</param>
    ''' <param name="paraformatinline">Inline paragraph formatting flag.</param>
    ''' <param name="noformatting">Skip formatting.</param>
    Private Sub CompareAndInsert(text1 As String, text2 As String, targetRange As Range, Optional ShowInWindow As Boolean = False, Optional TextforWindow As String = "A text with these changes will be inserted ('Esc' to abort):", Optional paraformatinline As Boolean = False, Optional noformatting As Boolean = True, Optional trailingCR As Boolean = False)
        Try

            Debug.WriteLine("A Text1 = " & text1)
            Debug.WriteLine("A Text2 = " & text2)

            Dim sText As String =
                BuildInlineDiffMarkup(
                    text1,
                    text2,
                    trimTrailingLineBreaksOnRevised:=Not trailingCR)

            Debug.WriteLine("Diff markup = " & sText)

            ' Insert formatted text into the specified range
            If Not ShowInWindow Then
                Debug.WriteLine("Text with tags: " & vbCrLf & "'" & sText & "'" & vbCrLf & vbCrLf)

                ' Trim trailing line breaks that may have been added during diff processing
                sText = sText.TrimEnd(vbCr, vbLf).TrimEnd(vbCr, vbLf)

                InsertMarkupText(sText, targetRange)
            Else
                sText = Regex.Replace(sText, "\{\{.*?\}\}", String.Empty)

                Dim htmlContent As String = ConvertMarkupToRTF(TextforWindow & vbCrLf & vbCrLf & sText)

                System.Threading.Tasks.Task.Run(
                    Sub()
                        ShowRTFCustomMessageBox(htmlContent, RestoreWindow:=True)
                    End Sub)
            End If

        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error in CompareAndInsertText: " & ex.Message, "Error")
        End Try
    End Sub





    ''' <summary>
    ''' Parses markup tags ([INS_START]/[DEL_START]) and applies them to Word with track changes, stripping merge fields from deleted runs.
    ''' Merges contiguous tags, inserts plain text, tracked insertions, and deletions, then cleans duplicate spaces in final view.
    ''' </summary>
    ''' <param name="inputText">Tagged markup string.</param>
    ''' <param name="targetRange">Destination Word range.</param>
    Public Sub InsertMarkupText(ByVal inputText As String, ByVal targetRange As Microsoft.Office.Interop.Word.Range)
        Dim wordApp As Microsoft.Office.Interop.Word.Application = Globals.ThisAddIn.Application
        Dim doc As Microsoft.Office.Interop.Word.Document = targetRange.Document

        Dim originalTrack As Boolean = doc.TrackRevisions
        Dim originalUpdate As Boolean = wordApp.ScreenUpdating
        Dim originalSmartCutPaste As Boolean = wordApp.Options.SmartCutPaste

        ' Declare position variables BEFORE the Try so they are still valid in Finally:
        Dim docStart As Integer
        Dim startPos As Integer
        Dim endPosNoCR As Integer

        Try

            wordApp.ScreenUpdating = False
            doc.TrackRevisions = False

            ' Disable Word's "Smart Cut and Paste" for the duration of the markup application.
            ' When enabled, Range.Delete() on a word-like range makes Word automatically remove an
            ' adjacent space to avoid perceived double spaces, which can glue a surviving word to the
            ' inserted replacement (e.g. "mächtigen Werkzeug" -> "mächtigenWerkzeug"). Restored in Finally.
            wordApp.Options.SmartCutPaste = False

            Using BeginMarkupAuthorScope(wordApp)

                ' A) Preserve the trailing ¶ so the next paragraph never joins in
                docStart = doc.Content.Start
                startPos = targetRange.Start
                endPosNoCR = targetRange.End

                If endPosNoCR > docStart Then
                    Dim checkRange As Microsoft.Office.Interop.Word.Range =
                    doc.Range(endPosNoCR - 1, endPosNoCR)
                    If checkRange.Text = vbCr Then
                        endPosNoCR -= 1
                    End If
                End If

                If endPosNoCR >= startPos Then
                    doc.Range(startPos, endPosNoCR).Delete()
                End If

                targetRange.SetRange(startPos, startPos)

                ' Merge contiguous INS- and DEL-tags with only spaces in between
                Dim txt As String = inputText
                txt = RemoveMergeFormatFromBraces(txt)

                ' Strip merge-fields out of **closed** delete-runs:
                txt = System.Text.RegularExpressions.Regex.Replace(
                txt,
                "\[DEL_START\]([\s\S]*?)\[DEL_END\]",
                Function(m As System.Text.RegularExpressions.Match) As String
                    Return "[DEL_START]" &
                           System.Text.RegularExpressions.Regex.Replace(
                               m.Groups(1).Value,
                               "\{\{(?:WFLD|WFNT|WENT|PFOR):.*?\}\}",
                               String.Empty
                           ) &
                           "[DEL_END]"
                End Function,
                System.Text.RegularExpressions.RegexOptions.Singleline
            )

                ' Strip merge-fields out of **open** delete-runs (no closing tag),
                ' but only if really no [DEL_END] follows:
                txt = System.Text.RegularExpressions.Regex.Replace(
                txt,
                "\[DEL_START\]((?:(?!\[DEL_END\]).)*)$",
                Function(m As System.Text.RegularExpressions.Match) As String
                    Return "[DEL_START]" &
                           System.Text.RegularExpressions.Regex.Replace(
                               m.Groups(1).Value,
                               "\{\{(?:WFLD|WFNT|WENT|PFOR):.*?\}\}",
                               String.Empty
                           )
                End Function,
                System.Text.RegularExpressions.RegexOptions.Singleline
            )

                Debug.WriteLine("Stripped txt1 = " & txt)

                txt = System.Text.RegularExpressions.Regex.Replace(txt, "\[INS_END\](\s*)\[INS_START\]", "$1")
                txt = System.Text.RegularExpressions.Regex.Replace(txt, "\[DEL_END\](\s*)\[DEL_START\]", "$1")

                Debug.WriteLine("Stripped txt2 = " & txt)

                While txt.Length > 0
                    System.Windows.Forms.Application.DoEvents()
                    If (GetAsyncKeyState(VK_ESCAPE) And &H8000) <> 0 Then Exit While

                    ' Locate next opening tag
                    Dim insPos As Integer = txt.IndexOf("[INS_START]", StringComparison.Ordinal)
                    Dim delPos As Integer = txt.IndexOf("[DEL_START]", StringComparison.Ordinal)

                    Dim nextTagPos As Integer
                    Dim tagType As String = Nothing
                    If insPos = -1 AndAlso delPos = -1 Then
                        nextTagPos = -1
                    ElseIf insPos = -1 OrElse (delPos <> -1 AndAlso delPos < insPos) Then
                        nextTagPos = delPos : tagType = "DEL"
                    Else
                        nextTagPos = insPos : tagType = "INS"
                    End If

                    ' Plain text before the next tag
                    If nextTagPos = -1 OrElse nextTagPos > 0 Then
                        Dim plain As String = If(nextTagPos = -1, txt, txt.Substring(0, nextTagPos))
                        If plain.Length > 0 Then
                            doc.TrackRevisions = False
                            targetRange.InsertAfter(plain)
                            targetRange.Collapse(Microsoft.Office.Interop.Word.WdCollapseDirection.wdCollapseEnd)
                        End If
                    End If
                    If nextTagPos = -1 Then Exit While

                    If tagType = "INS" Then
                        ' INSERT block
                        txt = txt.Substring(nextTagPos + "[INS_START]".Length)
                        Dim endIns As Integer = txt.IndexOf("[INS_END]", StringComparison.Ordinal)
                        Dim insText As String = If(endIns = -1, txt, txt.Substring(0, endIns))
                        If endIns <> -1 Then txt = txt.Substring(endIns + "[INS_END]".Length)
                        doc.TrackRevisions = True
                        targetRange.InsertAfter(insText)
                        targetRange.Collapse(Microsoft.Office.Interop.Word.WdCollapseDirection.wdCollapseEnd)
                        doc.TrackRevisions = False

                    Else
                        ' DELETION block
                        txt = txt.Substring(nextTagPos + "[DEL_START]".Length)
                        Dim endDel As Integer = txt.IndexOf("[DEL_END]", StringComparison.Ordinal)
                        Dim delText As String = If(endDel = -1, txt, txt.Substring(0, endDel))
                        If endDel <> -1 Then txt = txt.Substring(endDel + "[DEL_END]".Length)

                        ' Absorb following space/CR
                        If txt.StartsWith(" ") Then
                            delText &= " " : txt = txt.Substring(1)
                        ElseIf txt.StartsWith(vbCrLf) Then
                            delText &= vbCrLf : txt = txt.Substring(2)
                        ElseIf txt.StartsWith(vbCr) Then
                            delText &= vbCr : txt = txt.Substring(1)
                        End If

                        ' a) Insert (silent)
                        doc.TrackRevisions = False
                        targetRange.Text = delText
                        ' b) Delete (with tracking)
                        doc.TrackRevisions = True
                        targetRange.Delete()
                        doc.TrackRevisions = False
                        targetRange.Collapse(Microsoft.Office.Interop.Word.WdCollapseDirection.wdCollapseEnd)
                    End If
                End While

            End Using

        Catch ex As System.Exception
            Debug.WriteLine("InsertMarkupText error: " & ex.Message & vbCrLf & inputText)
        Finally

            ' Final-view replace test (space cleanup)

            ' 2) Activate final view            
            With doc.ActiveWindow.View
                .RevisionsView = Microsoft.Office.Interop.Word.WdRevisionsView.wdRevisionsViewFinal
                .ShowRevisionsAndComments = False
            End With
            ' 3) Replace double spaces
            ' Temporarily turn off revisions so replacements are not logged as changes
            doc.TrackRevisions = False

            Dim endPosInserted2 As Integer = targetRange.End
            Dim insertedRange As Microsoft.Office.Interop.Word.Range =
            doc.Range(startPos, endPosInserted2)

            ' Collapse repeated spaces without using Word wildcard syntax.
            Do
                insertedRange.SetRange(startPos, targetRange.End)

                With insertedRange.Find
                    .ClearFormatting()
                    .Replacement.ClearFormatting()
                    .Text = "  "
                    .Replacement.Text = " "
                    .Forward = True
                    .Wrap = Microsoft.Office.Interop.Word.WdFindWrap.wdFindStop
                    .Format = False
                    .MatchWildcards = False
                End With
            Loop While insertedRange.Find.Execute(Replace:=Microsoft.Office.Interop.Word.WdReplace.wdReplaceAll)

            insertedRange.Find.Execute(Replace:=Microsoft.Office.Interop.Word.WdReplace.wdReplaceAll)

            With doc.ActiveWindow.View
                .RevisionsView = Microsoft.Office.Interop.Word.WdRevisionsView.wdRevisionsViewFinal
                .ShowRevisionsAndComments = True
            End With

            ' Restore tracking to original state
            doc.TrackRevisions = originalTrack

            wordApp.ScreenUpdating = originalUpdate
            wordApp.Options.SmartCutPaste = originalSmartCutPaste

            ' Set range to the full inserted length
            Dim endPosInserted As Integer = targetRange.End
            targetRange.SetRange(startPos, endPosInserted)
            wordApp.Selection.SetRange(targetRange.Start, targetRange.End)
        End Try

    End Sub


    ''' <summary>
    ''' Removes any "\* MERGEFORMAT" switch from inside {{…}} fields.
    ''' </summary>
    ''' <param name="input">Your full diff-markup string.</param>
    ''' <returns>The same string, but with MERGEFORMAT gone from inside all {{…}}.</returns>
    Function RemoveMergeFormatFromBraces(input As String) As String
        ' Process each {{…}} as one chunk
        Return System.Text.RegularExpressions.Regex.Replace(
        input,
        "\{\{(.*?)\}\}",
        Function(m As System.Text.RegularExpressions.Match) As String
            ' m.Groups(1).Value is the interior of the braces
            Dim inner As String = m.Groups(1).Value
            ' remove any \* MERGEFORMAT (case‑insensitive)
            inner = System.Text.RegularExpressions.Regex.Replace(
                inner,
                "\\\*\s*MERGEFORMAT",
                String.Empty,
                System.Text.RegularExpressions.RegexOptions.IgnoreCase
            )
            ' stitch it back together
            Return "{{" & inner & "}}"
        End Function,
        System.Text.RegularExpressions.RegexOptions.Singleline
    )
    End Function

    ' ========================== Chart Processing ==========================

    ' Add this helper enum somewhere in ThisAddIn (same file is fine)
    Private Enum DrawioOpenChoice
        None = 0
        OfflineAfterLoad = 1
        Online = 2
    End Enum

    Private Function AskHowToOpenDrawio(prompt As String, caption As String) As DrawioOpenChoice

        ' If local-only is enforced, do not offer the online option.
        If _context IsNot Nothing AndAlso _context.INI_ForceDrawioLocal Then
            Dim rLocalOnly As Integer = ShowCustomYesNoBox(
                bodyText:=prompt,
                button1Text:="Open draw.io (local processing after load)",
                button2Text:="Do not open",
                header:=caption,
                autoCloseSeconds:=Nothing,
                Defaulttext:="",
                extraButtonText:="",
                extraButtonAction:=Nothing,
                CloseAfterExtra:=True,
                nonModal:=False)

            If rLocalOnly = 1 Then Return DrawioOpenChoice.OfflineAfterLoad
            Return DrawioOpenChoice.None ' 0 abort or 2 do not open
        End If

        ' Default behavior: offer local + online + do-not-open.
        Dim chosen As DrawioOpenChoice = DrawioOpenChoice.None

        ' Two main buttons return 1/2.
        ' Third button is implemented via extraButtonText+extraButtonAction and we set chosen inside.
        Dim r As Integer = ShowCustomYesNoBox(
            bodyText:=prompt,
            button1Text:="Open draw.io (local processing after load)",
            button2Text:="Open draw.io (with internet access)",
            header:=caption,
            autoCloseSeconds:=Nothing,
            Defaulttext:="",
            extraButtonText:="Do not open",
            extraButtonAction:=Sub()
                                   chosen = DrawioOpenChoice.None
                               End Sub,
            CloseAfterExtra:=True,
            nonModal:=False)

        If r = 1 Then Return DrawioOpenChoice.OfflineAfterLoad
        If r = 2 Then Return DrawioOpenChoice.Online
        Return DrawioOpenChoice.None

    End Function

    ''' <summary>
    ''' Processes the LLM chart result by saving it as a draw.io file on the desktop
    ''' and optionally opening draw.io in a WebView2 editor window.
    ''' </summary>
    ''' <param name="xmlContent">The draw.io XML content from the LLM.</param>
    Private Sub ProcessChartResult(ByVal xmlContent As String)
        Try
            If String.IsNullOrWhiteSpace(xmlContent) Then
                ShowCustomMessageBox("The LLM did not return any chart content.")
                Return
            End If

            ' Extract + clean the XML (handles code fences AND extra text around the XML)
            Dim cleanedXml As String = ExtractAndCleanDrawioXml(xmlContent)
            If String.IsNullOrWhiteSpace(cleanedXml) Then
                ShowCustomMessageBox("The chart output did not contain valid draw.io XML.")
                Return
            End If

            ' Minimal validation (avoid writing obviously non-draw.io content)
            Dim looksLikeDrawio As Boolean =
                cleanedXml.IndexOf("<mxfile", StringComparison.OrdinalIgnoreCase) >= 0 OrElse
                cleanedXml.IndexOf("<mxGraphModel", StringComparison.OrdinalIgnoreCase) >= 0

            If Not looksLikeDrawio Then
                ShowCustomMessageBox("The chart output did not look like draw.io XML (missing <mxfile> / <mxGraphModel>).")
                Return
            End If

            ' Get the desktop path
            Dim desktopPath As String = Environment.GetFolderPath(Environment.SpecialFolder.Desktop)

            ' Find the next available file number
            Dim fileCounter As Integer = 1
            Dim filePath As String
            Do
                filePath = IO.Path.Combine(desktopPath, $"AI_Chart_{fileCounter:D3}.drawio")
                If Not IO.File.Exists(filePath) Then Exit Do
                fileCounter += 1
            Loop

            ' Always save the XML content to the file first
            IO.File.WriteAllText(filePath, cleanedXml, System.Text.Encoding.UTF8)

            Dim choice As DrawioOpenChoice =
            AskHowToOpenDrawio(
                prompt:=$"The chart has been saved to your desktop as '{IO.Path.GetFileName(filePath)}'." & vbCrLf & vbCrLf &
                        "How do you want to continue?",
                caption:=$"{AN}")

            Select Case choice
                Case DrawioOpenChoice.OfflineAfterLoad
                    OpenDrawioWithWebView2(cleanedXml, filePath, disableInternetAfterLoad:=True)
                Case DrawioOpenChoice.Online
                    OpenDrawioWithWebView2(cleanedXml, filePath, disableInternetAfterLoad:=False)
                Case Else
                    Return
            End Select

        Catch ex As Exception
            Debug.WriteLine($"ProcessChartResult error: {ex.Message}{vbCrLf}{ex.StackTrace}")
            ShowCustomMessageBox($"Error processing chart result: {ex.Message}")
        End Try
    End Sub

    ''' <summary>
    ''' Opens draw.io in a WebView2-based editor form, loading the XML via postMessage.
    ''' </summary>
    ''' <param name="xmlContent">The draw.io XML content.</param>
    ''' <param name="saveFilePath">Path where the .drawio file is saved.</param>
    ''' <param name="disableInternetAfterLoad">When true, blocks http/https requests after initial load.</param>
    Private Sub OpenDrawioWithWebView2(ByVal xmlContent As String, ByVal saveFilePath As String, Optional ByVal disableInternetAfterLoad As Boolean = False)
        Try
            ' Ensure we're on the UI thread
            If _uiContext IsNot Nothing Then
                _uiContext.Post(
                    Sub(state)
                        If Not IsHostModelessClosing Then
                            ShowDrawioEditor(xmlContent, saveFilePath, disableInternetAfterLoad)
                        End If
                    End Sub, Nothing)
            Else
                ShowDrawioEditor(xmlContent, saveFilePath, disableInternetAfterLoad)
            End If

        Catch ex As Exception
            Debug.WriteLine($"OpenDrawioWithWebView2 error: {ex.Message}")
            If IsHostModelessClosing Then Return
            ShowCustomMessageBox(
                $"Could not open the diagram editor: {ex.Message}{vbCrLf}{vbCrLf}" &
                $"Your diagram has been saved to:{vbCrLf}{saveFilePath}")
        End Try
    End Sub

    ''' <summary>
    ''' Shows the draw.io editor form with WebView2.
    ''' </summary>
    Private Sub ShowDrawioEditor(ByVal xmlContent As String, ByVal saveFilePath As String, ByVal disableInternetAfterLoad As Boolean)
        If IsHostModelessClosing Then Return
        Try
            ' Create standalone HWNDs in a consistent context; restore Office immediately.
            Using dpiScope As System.IDisposable = Global.SharedLibrary.SharedLibrary.WebView2DpiHost.StandaloneWindow()
                Dim editorForm As New DrawioEditorForm(xmlContent, saveFilePath, disableInternetAfterLoad:=disableInternetAfterLoad)

            ' For Custom PDF export on form 
            'AddHandler editorForm.Shown, Sub()            
            '                                editorForm.ExportPdfToDevice()
            '                            End Sub

                ' Show via the registry so the validated Office owner is actually
                ' assigned; registration alone does not establish HWND ownership.
                Try
                    ShowHostModelessForm(editorForm)
                Catch
                    If Not editorForm.IsDisposed Then editorForm.Dispose()
                    Throw
                End Try
            End Using
        Catch ex As System.Exception
            Debug.WriteLine($"ShowDrawioEditor error: {ex.Message}")
            If IsHostModelessClosing Then Return
            ShowCustomMessageBox(
                $"Could not open the diagram editor: {ex.Message}{vbCrLf}{vbCrLf}" &
                $"Your diagram has been saved to:{vbCrLf}{saveFilePath}")
        End Try
    End Sub

    ''' <summary>
    ''' Opens an existing .drawio file using the application's drag & drop picker,
    ''' then asks whether to open draw.io offline-after-load, with internet, or not at all.
    ''' If the user cancels the file picker, offers to create a new empty diagram instead.
    ''' </summary>
    Public Sub OpenExistingDrawioFileForEditing()
        Try
            ' Configure DragDropForm for draw.io files
            Globals.ThisAddIn.DragDropFormFilter = "draw.io files (*.drawio)|*.drawio|All files (*.*)|*.*"
            Globals.ThisAddIn.DragDropFormLabel = "Drop a .drawio file here (or click Browse) to open it in the embedded draw.io editor." & vbCrLf & vbCrLf & "Close this dialog to create a new chart."
            Dim selectedPath As String = Nothing

            Using f As New DragDropForm(DragDropMode.FileOnly)
                Dim __safeDialogOwner3828 As System.Windows.Forms.IWin32Window = SharedLibrary.SharedLibrary.SharedMethods.ResolveSameThreadDialogOwner()
                If If(__safeDialogOwner3828 IsNot Nothing, f.ShowDialog(__safeDialogOwner3828), f.ShowDialog()) <> DialogResult.OK Then
                    ' User cancelled the file picker - ask if they want to create a new empty diagram
                    Dim createNew As String = ShowCustomInputBox(
    "You did not select a file. Do you want to create a new empty diagram instead?" & vbCrLf & vbCrLf &
    "Enter a file name (or full path) for the new diagram (without extension), or leave empty to cancel:",
    $"{AN} - Create New Diagram",
    SimpleInput:=True,
    DefaultValue:="AI_Chart_New")

                    If String.IsNullOrWhiteSpace(createNew) Then
                        Return ' User cancelled or left empty
                    End If

                    Dim newFilePath As String
                    Dim userInput As String = createNew.Trim()

                    ' Check if user provided a full path (contains directory separator or drive letter)
                    If IO.Path.IsPathRooted(userInput) OrElse userInput.Contains(IO.Path.DirectorySeparatorChar) OrElse userInput.Contains(IO.Path.AltDirectorySeparatorChar) Then
                        ' User provided a path - use it directly
                        ' Ensure .drawio extension
                        If Not userInput.EndsWith(".drawio", StringComparison.OrdinalIgnoreCase) Then
                            userInput &= ".drawio"
                        End If

                        ' Validate the directory exists
                        Dim directory As String = IO.Path.GetDirectoryName(userInput)
                        If Not String.IsNullOrWhiteSpace(directory) AndAlso Not IO.Directory.Exists(directory) Then
                            Dim createDir As Integer = ShowCustomYesNoBox(
                                $"The directory '{directory}' does not exist. Create it?",
                                "Yes", "No",
                                $"{AN} - Create Directory")
                            If createDir = 1 Then
                                Try
                                    IO.Directory.CreateDirectory(directory)
                                Catch ex As Exception
                                    ShowCustomMessageBox($"Could not create directory: {ex.Message}")
                                    Return
                                End Try
                            Else
                                Return
                            End If
                        End If

                        newFilePath = userInput
                    Else
                        ' User provided just a file name - save to desktop
                        Dim sanitizedName As String = SanitizeFileName2(userInput)
                        If String.IsNullOrWhiteSpace(sanitizedName) Then
                            ShowCustomMessageBox("Invalid file name. Operation cancelled.")
                            Return
                        End If

                        Dim desktopPath As String = Environment.GetFolderPath(Environment.SpecialFolder.Desktop)
                        newFilePath = IO.Path.Combine(desktopPath, sanitizedName & ".drawio")
                    End If

                    ' Check if file already exists and find unique name
                    Dim counter As Integer = 1
                    Dim basePath As String = IO.Path.Combine(IO.Path.GetDirectoryName(newFilePath), IO.Path.GetFileNameWithoutExtension(newFilePath))
                    While IO.File.Exists(newFilePath)
                        newFilePath = $"{basePath}_{counter:D3}.drawio"
                        counter += 1
                    End While

                    ' Create empty draw.io XML
                    Dim emptyXml As String = CreateEmptyDrawioXml()

                    ' Save the empty file
                    IO.File.WriteAllText(newFilePath, emptyXml, System.Text.Encoding.UTF8)

                    ' Ask how to open
                    Dim choice As DrawioOpenChoice =
                        AskHowToOpenDrawio(
                            prompt:=$"A new empty diagram has been created at '{IO.Path.GetFileName(newFilePath)}'.{vbCrLf}{vbCrLf}" &
                                    "Choose how to open the draw.io editor:",
                            caption:=$"{AN} - New Diagram Created")

                    Select Case choice
                        Case DrawioOpenChoice.OfflineAfterLoad
                            OpenDrawioWithWebView2(emptyXml, newFilePath, disableInternetAfterLoad:=True)

                        Case DrawioOpenChoice.Online
                            OpenDrawioWithWebView2(emptyXml, newFilePath, disableInternetAfterLoad:=False)

                        Case Else
                            ShowCustomMessageBox($"The empty diagram has been saved to:{vbCrLf}{newFilePath}")
                            Return
                    End Select

                    Return
                End If
                selectedPath = f.SelectedFilePath
            End Using

            If String.IsNullOrWhiteSpace(selectedPath) OrElse Not IO.File.Exists(selectedPath) Then
                ShowCustomMessageBox("No valid .drawio file was selected.")
                Return
            End If

            Dim xmlContent As String = IO.File.ReadAllText(selectedPath, System.Text.Encoding.UTF8)

            ' Use the shared 3-button chooser based on ShowCustomYesNoBox(extraButtonText,...)
            Dim choiceExisting As DrawioOpenChoice =
                AskHowToOpenDrawio(
                    prompt:=$"Open '{IO.Path.GetFileName(selectedPath)}' in the embedded draw.io editor?" & vbCrLf & vbCrLf &
                            "Choose the mode:",
                    caption:=$"{AN} Open draw.io")

            Select Case choiceExisting
                Case DrawioOpenChoice.OfflineAfterLoad
                    OpenDrawioWithWebView2(xmlContent, selectedPath, disableInternetAfterLoad:=True)

                Case DrawioOpenChoice.Online
                    OpenDrawioWithWebView2(xmlContent, selectedPath, disableInternetAfterLoad:=False)

                Case Else
                    Return
            End Select

        Catch ex As Exception
            Debug.WriteLine($"OpenExistingDrawioFileForEditing error: {ex.Message}")
            ShowCustomMessageBox($"Could not open the .drawio file: {ex.Message}")
        Finally
            ' Best-effort: reset global drag-drop customization so other uses are unaffected
            Try
                Globals.ThisAddIn.DragDropFormFilter = ""
                Globals.ThisAddIn.DragDropFormLabel = ""
            Catch
            End Try
        End Try
    End Sub

    ''' <summary>
    ''' Creates an empty draw.io XML structure that can be used as a starting point for new diagrams.
    ''' </summary>
    ''' <returns>A valid empty draw.io XML string.</returns>
    Private Function CreateEmptyDrawioXml() As String
        Dim timestamp As String = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ss.fffZ")
        Return $"<?xml version=""1.0"" encoding=""UTF-8""?>
<mxfile host=""embed.diagrams.net"" modified=""{timestamp}"" agent=""{AN}"" version=""21.0.0"" etag=""empty"" type=""device"">
  <diagram name=""Page-1"" id=""page1"">
    <mxGraphModel dx=""800"" dy=""600"" grid=""1"" gridSize=""10"" guides=""1"" tooltips=""1"" connect=""1"" arrows=""1"" fold=""1"" page=""1"" pageScale=""1"" pageWidth=""827"" pageHeight=""1169"" math=""0"" shadow=""0"">
      <root>
        <mxCell id=""0""/>
        <mxCell id=""1"" parent=""0""/>
      </root>
    </mxGraphModel>
  </diagram>
</mxfile>"
    End Function

    ''' <summary>
    ''' Sanitizes a file name by removing invalid characters.
    ''' </summary>
    ''' <param name="fileName">The file name to sanitize.</param>
    ''' <returns>A sanitized file name safe for use in the file system.</returns>
    Private Function SanitizeFileName2(fileName As String) As String
        If String.IsNullOrWhiteSpace(fileName) Then Return String.Empty

        ' Remove invalid file name characters
        Dim invalidChars As Char() = IO.Path.GetInvalidFileNameChars()
        Dim sanitized As String = fileName

        For Each c As Char In invalidChars
            sanitized = sanitized.Replace(c.ToString(), "")
        Next

        ' Also remove any path separators that might have slipped through
        sanitized = sanitized.Replace("/", "").Replace("\", "")

        ' Trim whitespace and dots from start/end
        sanitized = sanitized.Trim().Trim("."c)

        Return sanitized
    End Function

    ''' <summary>
    ''' Extracts draw.io XML from an LLM response and cleans it for saving/opening.
    ''' Handles Markdown code fences and “extra text around the XML” by extracting the first
    ''' <c>&lt;mxfile&gt;...&lt;/mxfile&gt;</c> (or fallback <c>&lt;mxGraphModel&gt;</c>) block.
    ''' </summary>
    ''' <param name="llmResponse">Raw LLM response potentially containing draw.io XML.</param>
    ''' <returns>
    ''' The extracted and trimmed draw.io XML, or an empty string if no suitable XML could be found.
    ''' </returns>
    Private Function ExtractAndCleanDrawioXml(ByVal llmResponse As String) As String
        If String.IsNullOrWhiteSpace(llmResponse) Then Return String.Empty

        Dim s As String = llmResponse.Trim()

        ' 1) Remove markdown fences if they wrap the whole payload.
        ' (This is a best-effort pre-clean; we still do XML extraction below.)
        If s.StartsWith("```xml", StringComparison.OrdinalIgnoreCase) Then
            s = s.Substring(6)
        ElseIf s.StartsWith("```", StringComparison.Ordinal) Then
            s = s.Substring(3)
        End If
        If s.EndsWith("```", StringComparison.Ordinal) Then
            s = s.Substring(0, s.Length - 3)
        End If
        s = s.Trim()

        ' 2) Prefer extracting the full draw.io wrapper (<mxfile>...</mxfile>).
        Dim mxfileMatch As Match = Regex.Match(
            s,
            "<mxfile[\s\S]*?</mxfile>",
            RegexOptions.IgnoreCase Or RegexOptions.Singleline)

        If mxfileMatch.Success Then
            Return mxfileMatch.Value.Trim()
        End If

        ' 3) Fallback: some outputs might contain only the model (<mxGraphModel>...</mxGraphModel>).
        Dim mxGraphMatch As Match = Regex.Match(
            s,
            "<mxGraphModel[\s\S]*?</mxGraphModel>",
            RegexOptions.IgnoreCase Or RegexOptions.Singleline)

        If mxGraphMatch.Success Then
            Return mxGraphMatch.Value.Trim()
        End If

        Return String.Empty
    End Function

    Private Shared Function IsSameProcessingDocument(ByVal first As Word.Document,
                                                     ByVal second As Word.Document) As Boolean
        If first Is Nothing OrElse second Is Nothing Then Return False
        Try
            Dim firstFullName As String = If(first.FullName, "")
            Dim secondFullName As String = If(second.FullName, "")
            If firstFullName <> "" AndAlso secondFullName <> "" Then
                Return String.Equals(firstFullName, secondFullName, StringComparison.OrdinalIgnoreCase)
            End If
        Catch
        End Try
        Try
            Return String.Equals(first.Name, second.Name, StringComparison.OrdinalIgnoreCase)
        Catch
            Return False
        End Try
    End Function

    Private Shared Function GetSafeWordDocumentFullName(ByVal doc As Word.Document) As String
        If doc Is Nothing Then Return ""
        Try
            Return If(doc.FullName, "")
        Catch
            Return ""
        End Try
    End Function

    Private Function ResolvePinnedProcessingDocument(ByVal app As Word.Application,
                                                     ByVal targetDocumentName As String,
                                                     ByVal targetDocumentFullName As String) As Word.Document
        If app Is Nothing Then Return Nothing

        Dim normalizedFullName As String = If(targetDocumentFullName, "").Trim()
        Dim normalizedName As String = If(targetDocumentName, "").Trim()

        Try
            For Each candidate As Word.Document In app.Documents
                If normalizedFullName <> "" Then
                    Dim candidateFullName As String = GetSafeWordDocumentFullName(candidate)
                    If candidateFullName <> "" AndAlso
                       String.Equals(candidateFullName, normalizedFullName, StringComparison.OrdinalIgnoreCase) Then
                        Return candidate
                    End If
                ElseIf normalizedName <> "" Then
                    If String.Equals(candidate.Name, normalizedName, StringComparison.OrdinalIgnoreCase) Then
                        Return candidate
                    End If
                End If
            Next
        Catch ex As System.Exception
            Debug.WriteLine($"ResolvePinnedProcessingDocument failed: {ex.Message}")
        End Try

        If normalizedFullName <> "" OrElse normalizedName <> "" Then Return Nothing

        Try
            Return app.ActiveDocument
        Catch
            Return Nothing
        End Try
    End Function

    Private Sub RunPinnedProcessingSelectionAction(ByVal app As Word.Application,
                                                   ByVal targetDocumentName As String,
                                                   ByVal targetDocumentFullName As String,
                                                   ByVal targetStart As Integer,
                                                   ByVal targetEnd As Integer,
                                                   ByVal action As System.Action(Of Word.Selection))
        If app Is Nothing OrElse action Is Nothing Then Return

        Dim targetDocument As Word.Document = ResolvePinnedProcessingDocument(app, targetDocumentName, targetDocumentFullName)
        If targetDocument Is Nothing Then
            Debug.WriteLine("Pinned Word document is no longer open; selection-based writeback skipped.")
            Return
        End If

        Dim targetRange As Word.Range = Nothing
        Dim restoreWindow As Word.Window = Nothing
        Dim restoreSelection As Word.Range = Nothing
        Dim originalScreenUpdating As Boolean = True
        Dim leaseActive As Boolean = False

        Try
            Dim contentStart As Integer = targetDocument.Content.Start
            Dim contentEnd As Integer = targetDocument.Content.End
            Dim safeStart As Integer = If(targetStart >= 0, System.Math.Max(contentStart, System.Math.Min(targetStart, contentEnd)), contentStart)
            Dim safeEnd As Integer = If(targetEnd >= 0, System.Math.Max(contentStart, System.Math.Min(targetEnd, contentEnd)), safeStart)
            If safeEnd < safeStart Then safeEnd = safeStart
            targetRange = targetDocument.Range(safeStart, safeEnd)

            If Not BeginProcessingFocusLease(
                app,
                targetRange,
                restoreWindow,
                restoreSelection,
                originalScreenUpdating,
                leaseActive) Then
                Debug.WriteLine("Pinned Word document could not be established as the selection writeback target.")
                Return
            End If

            Dim activeDocument As Word.Document = Nothing
            Try : activeDocument = app.ActiveDocument : Catch : End Try
            If Not IsSameProcessingDocument(activeDocument, targetDocument) Then
                Debug.WriteLine("Pinned Word document could not be established as the selection writeback target.")
                Return
            End If

            action(app.Selection)
        Catch ex As System.Exception
            Debug.WriteLine($"RunPinnedProcessingSelectionAction failed: {ex.Message}")
        Finally
            EndProcessingFocusLease(
                app,
                restoreWindow,
                restoreSelection,
                originalScreenUpdating,
                leaseActive)
            If targetRange IsNot Nothing Then
                Try : System.Runtime.InteropServices.Marshal.ReleaseComObject(targetRange) : Catch : End Try
            End If
        End Try
    End Sub

    Private Function BeginProcessingFocusLease(ByVal app As Word.Application,
                                               ByVal targetRange As Word.Range,
                                               ByRef restoreWindow As Word.Window,
                                               ByRef restoreSelection As Word.Range,
                                               ByRef originalScreenUpdating As Boolean,
                                               ByRef leaseActive As Boolean) As Boolean
        EndProcessingFocusLease(app, restoreWindow, restoreSelection, originalScreenUpdating, leaseActive)

        If app Is Nothing OrElse targetRange Is Nothing Then Return False

        Try
            Dim targetDocument As Word.Document = targetRange.Document
            Dim activeDoc As Word.Document = app.ActiveDocument
            If IsSameProcessingDocument(activeDoc, targetDocument) Then
                ActivateProcessingContext(targetRange)
                Dim activeTargetDocumentAfterActivation As Word.Document = Nothing
                Try : activeTargetDocumentAfterActivation = app.ActiveDocument : Catch : End Try
                Return IsSameProcessingDocument(activeTargetDocumentAfterActivation, targetDocument)
            End If

            restoreWindow = app.ActiveWindow
            If app.Selection IsNot Nothing AndAlso app.Selection.Range IsNot Nothing Then
                restoreSelection = app.Selection.Range.Duplicate
            End If
            originalScreenUpdating = app.ScreenUpdating
            app.ScreenUpdating = False
            leaseActive = True
            ActivateProcessingContext(targetRange)

            Dim activeTargetDocumentAfterLease As Word.Document = Nothing
            Try : activeTargetDocumentAfterLease = app.ActiveDocument : Catch : End Try
            Return IsSameProcessingDocument(activeTargetDocumentAfterLease, targetDocument)
        Catch ex As System.Exception
            Debug.WriteLine($"BeginProcessingFocusLease failed: {ex.Message}")
            Return False
        End Try
    End Function

    Private Sub EndProcessingFocusLease(ByVal app As Word.Application,
                                        ByRef restoreWindow As Word.Window,
                                        ByRef restoreSelection As Word.Range,
                                        ByRef originalScreenUpdating As Boolean,
                                        ByRef leaseActive As Boolean)
        If Not leaseActive Then Return

        Try
            If restoreWindow IsNot Nothing Then restoreWindow.Activate()
            If restoreSelection IsNot Nothing Then restoreSelection.Select()
        Catch ex As System.Exception
            Debug.WriteLine($"EndProcessingFocusLease restore failed: {ex.Message}")
        Finally
            Try
                If app IsNot Nothing Then app.ScreenUpdating = originalScreenUpdating
            Catch
            End Try
            If restoreSelection IsNot Nothing Then
                Try : System.Runtime.InteropServices.Marshal.ReleaseComObject(restoreSelection) : Catch : End Try
            End If
            restoreSelection = Nothing
            restoreWindow = Nothing
            leaseActive = False
        End Try
    End Sub

    ''' <summary>
    ''' Restores the user's previous UI window and selection after processing temporarily moved
    ''' focus away from the original editing context.
    ''' </summary>
    ''' <param name="app">Word application instance.</param>
    ''' <param name="savedWindow">Previously active window.</param>
    ''' <param name="savedSelection">Previously active selection range.</param>
    Private Sub RestoreUiContext(ByVal app As Word.Application,
                             ByVal savedWindow As Word.Window,
                             ByVal savedSelection As Word.Range)
        Try
            If savedWindow IsNot Nothing Then
                savedWindow.Activate()
            End If
        Catch ex As Exception
            Debug.WriteLine($"RestoreUiContext(window) failed: {ex.Message}")
        End Try

        Try
            If savedSelection IsNot Nothing Then
                savedSelection.Select()
            End If
        Catch ex As Exception
            Debug.WriteLine($"RestoreUiContext(selection) failed: {ex.Message}")
        End Try
    End Sub

    ''' <summary>
    ''' Reactivates the live Word UI context for the supplied processing range so subsequent
    ''' write-back operations run against the intended document window and selection.
    ''' </summary>
    ''' <param name="targetRange">Range that should become the active processing selection.</param>
    Private Sub ActivateProcessingContext(ByVal targetRange As Word.Range)
        Try
            If targetRange Is Nothing Then Return

            Dim targetWindow As Word.Window = targetRange.Document.ActiveWindow
            If targetWindow IsNot Nothing Then
                targetWindow.Activate()
            End If

            targetRange.Select()
        Catch ex As Exception
            Debug.WriteLine($"ActivateProcessingContext failed: {ex.Message}")
        End Try
    End Sub

    Private Shared Function TryResolveActiveComment(
    ByVal Selection As Word.Selection,
    ByRef activeComment As Word.Comment) As Boolean

        activeComment = Nothing

        If Selection Is Nothing OrElse Selection.Range Is Nothing Then Return False

        Dim doc As Word.Document = Nothing
        Try
            doc = Selection.Range.Document
        Catch
            doc = Nothing
        End Try
        If doc Is Nothing Then Return False

        Try
            If Selection.StoryType = Word.WdStoryType.wdCommentsStory Then
                For Each c As Word.Comment In doc.Comments
                    If Selection.Range.Start >= c.Range.Start AndAlso
                       Selection.Range.End <= c.Range.End Then
                        activeComment = c
                        Return True
                    End If
                Next
            End If
        Catch
        End Try

        ' Only treat a main-text position as "inside a comment" when the user has NOT made a
        ' real text selection. A broad selection (e.g. the entire document) can merely overlap a
        ' comment's anchor/scope; in that case the user is editing the main text, not the comment,
        ' and must not be routed to the comment-processing pipeline. Selections inside the comments
        ' story are already handled by the wdCommentsStory branch above.
        Dim isInsertionPoint As Boolean =
            (Selection.Type = Word.WdSelectionType.wdSelectionIP) OrElse
            (Selection.Range.Start = Selection.Range.End)

        If isInsertionPoint AndAlso Selection.StoryType = Word.WdStoryType.wdMainTextStory Then
            Try
                Dim cursorPos As Integer = Selection.Range.Start

                For Each c As Word.Comment In doc.Comments
                    Dim anchor As Word.Range = Nothing

                    Try
                        anchor = c.Scope
                    Catch
                        Try
                            anchor = c.Reference
                        Catch
                            anchor = Nothing
                        End Try
                    End Try

                    If anchor IsNot Nothing AndAlso
                       cursorPos >= anchor.Start AndAlso
                       cursorPos <= anchor.End Then
                        activeComment = c
                        Return True
                    End If
                Next
            Catch
            End Try
        End If

        Return False
    End Function

End Class
