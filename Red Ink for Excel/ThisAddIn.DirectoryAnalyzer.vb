' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.DirectoryAnalyzer.vb
' Purpose: Provides directory-of-TXT-and-Markdown-files analysis via an LLM and writes
'          structured results into the active Excel worksheet.
'          Reads every .txt or .md file in a chosen folder on demand (streamed),
'          constructs a virtual CSV (Filename + Content), then reuses the
'          classic CSV pipeline. A prompt with an [AnalyzeTXT] definition selects
'          typed, validated per-file results and a separate report workbook.
'
' Architecture:
'   1. Folder Selection: Prompts user to pick a directory.
'   2. File Discovery: Scans one folder or its tree for .txt and .md, then confirms the count.
'   3. Parameter Collection: Prompt, file ceiling, optional model context,
'      file range (start / count), output placement, retries, secondary model.
'   4. Secondary Model Prep: Optionally loads an alternate model configuration.
'   5. Excel Output Prep: Lazily inserts a report header block.
'      Profiles route to RunDirectoryReportAsync before classic worksheet setup.
'   6. Chunk Processing Loop: Streams files on demand (never loads all at once),
'      builds chunk bodies with a synthetic header line, and flushes via
'      ProcessOneChunk. Each file is assigned a numeric index (LineInFile) so
'      that even lightweight LLMs can reliably echo it back.
'   7. Hyperlink Post-Processing: After each chunk, scans newly inserted rows,
'      resolves numeric keys to local TXT/Markdown and optional PDF links.
'   8. Result Insertion: Writes findings or diagnostics to Excel.
'   9. Progress Reporting: Updates a global progress bar; supports cancellation.
'  10. Cleanup: Restores original model config, closes progress UI, reports
'      completion.
'
' Scalability notes (100 000+ files):
'   - File content is read one-at-a-time inside the chunk loop, so memory
'     stays bounded for the input batch. Profiles keep a compact sort index
'     and diagnostics. The protected journal holds the detailed results.
'   - Never cap source length. Try oversized files individually before section recovery.
'   - Progress bar and cancellation remain responsive because the timer-based
'     ProgressForm polls shared state independently.
'   - One sorted path inventory determines stable file numbers for both output modes.
'     Only selected files are read. Excel shows their paths relative to the chosen folder.
' =============================================================================

Option Strict On
Option Explicit On

Imports System.Diagnostics
Imports System.IO
Imports System.Linq
Imports SharedLibrary.SharedLibrary
Imports SharedLibrary.SharedLibrary.SharedMethods
Imports SLib = SharedLibrary.SharedLibrary.SharedMethods

Partial Public Class ThisAddIn

    Private Shared directoryBusy As System.Int32

    ' Paths come from the selected root. Avoid URI conversions or GetFullPath on
    ' deep Windows paths. The model still sees only a file number and the leaf name.
    Private Shared Function DirectorySourceName(root As System.String, fullPath As System.String) As System.String
        Dim prefix = root.TrimEnd(System.IO.Path.DirectorySeparatorChar, System.IO.Path.AltDirectorySeparatorChar) & System.IO.Path.DirectorySeparatorChar
        If Not fullPath.StartsWith(prefix, System.StringComparison.OrdinalIgnoreCase) Then
            Throw New System.IO.InvalidDataException("Unexpected file outside the selected folder.")
        End If
        Return fullPath.Substring(prefix.Length)
    End Function

    Private Shared Function ReadDirectorySource(path As System.String, encoding As System.Text.Encoding) As System.String
        Using reader = Global.SharedLibrary.SharedLibrary.ConversionFiles.Reader(path, encoding)
            Return reader.ReadToEnd()
        End Using
    End Function

    Private Shared Function DirectorySources(root As System.String, search As System.IO.SearchOption,
            skippedLinks As System.Collections.Generic.List(Of System.String),
            token As System.Threading.CancellationToken) As System.String()
        Dim paths = Global.SharedLibrary.SharedLibrary.ConversionFiles.InventoryWithoutLinks(root, search, skippedLinks, token)
        Dim sources As New System.Collections.Generic.List(Of System.String)()
        For Each filePath In paths
            token.ThrowIfCancellationRequested()
            Dim extension = System.IO.Path.GetExtension(filePath)
            If System.String.Equals(extension, ".txt", System.StringComparison.OrdinalIgnoreCase) OrElse
                    System.String.Equals(extension, ".md", System.StringComparison.OrdinalIgnoreCase) Then sources.Add(filePath)
        Next
        sources.Sort(System.StringComparer.OrdinalIgnoreCase)
        token.ThrowIfCancellationRequested()
        Return sources.ToArray()
    End Function

    Private Shared Function CreateDirectoryBudget(maxFiles As Integer, contextTokens As Integer, useSecond As Boolean,
                                                  instructions As String, userInstruction As String, envelope As String,
                                                  commaSeparated As Boolean) As DirectoryBatchBudget
        Return New DirectoryBatchBudget(maxFiles, contextTokens, If(useSecond, INI_MaxOutputToken_2, INI_MaxOutputToken),
                                        instructions, userInstruction, envelope, commaSeparated,
                                        If(useSecond, INI_APICall_2, INI_APICall), If(useSecond, INI_Endpoint_2, INI_Endpoint))
    End Function

    ' Capture the existing validated TXT protocol before writing a single result per source.
    Private Async Function AnalyzeLargeTextAsync(plan As DirectoryBatchBudget, id As System.Int64, body As System.String,
            header As System.String, instructions As System.String, useSecond As System.Boolean,
            attempts As System.Int32) As System.Threading.Tasks.Task(Of System.String)
        Dim response As System.String = Nothing
        Dim problem As System.String = Nothing
        Dim capture As System.Action(Of System.String, System.String) =
            Sub(value, failure)
                response = value
                problem = failure
            End Sub
        If ProgressBarModule.CancelOperation Then Return Nothing
        Await ProcessOneChunk(instructions, body, id, id, useSecond, 1, Nothing, Nothing, Nothing, Nothing, 0, vbTab, header, capture)
        If ProgressBarModule.CancelOperation Then Return Nothing
        If problem Is Nothing Then Return response

        LogDirectoryEvent($"#{id} full request failed. {problem} Trying sections.")
        Dim start = header.Length + System.Environment.NewLine.Length
        Dim contentStart = body.IndexOf(ChrW(9), body.IndexOf(ChrW(9), start) + 1) + 1
        Dim content = body.Substring(contentStart, body.Length - contentStart - System.Environment.NewLine.Length)
        Dim prefix = body.Substring(start, contentStart - start) & "[Document section] "
        Dim encode As System.Func(Of System.String, System.String) = Function(value) prefix & value & System.Environment.NewLine
        Dim results As New System.Collections.Generic.List(Of System.String)()
        Dim count As System.Int32 = 0
        Dim failed As System.Int32 = 0
        Try
            For Each piece In plan.Sections(content, encode)
                If ProgressBarModule.CancelOperation Then Return Nothing
                count += 1
                Dim part = header & System.Environment.NewLine & encode(piece)
                Await ProcessOneChunk(instructions, part, id, id, useSecond, attempts, Nothing, Nothing, Nothing, Nothing, 0, vbTab, header, capture)
                If ProgressBarModule.CancelOperation Then Return Nothing
                If problem IsNot Nothing Then
                    failed += 1
                    results.Add($"[Section {count} failed] {problem}")
                    LogDirectoryEvent($"#{id} section {count} failed.")
                ElseIf Not System.String.IsNullOrEmpty(response) Then
                    results.Add($"[Section {count}] {response}")
                End If
            Next
        Catch ex As System.IO.InvalidDataException
            failed += 1
            results.Add(ex.Message)
        End Try
        LogDirectoryEvent($"#{id} sections={count} failed={failed}")
        If failed > 0 Then results.Insert(0, "[INCOMPLETE] Check section errors.")
        Return System.String.Join(vbLf, results)
    End Function

    ''' <summary>
    ''' Main entry to analyze all .txt and .md files in a user-selected directory using an LLM.
    ''' Each file becomes one virtual CSV row (Filename + Content), processed in chunks,
    ''' with results written to the active Excel worksheet.
    ''' Files are read on demand to keep memory usage constant regardless of directory size.
    ''' The LLM receives numeric line indices (reliable for lightweight models); post-processing
    ''' resolves them to clickable filename hyperlinks in the first column.
    ''' </summary>
    Public Async Sub AnalyzeDirectoryWithLLM()
        If System.Threading.Interlocked.CompareExchange(directoryBusy, 1, 0) <> 0 Then
            ShowCustomMessageBox("An Analyze TXT run is already active.")
            Return
        End If

        Dim UseSecondAPI As Boolean

        Try
            ' 1) Ask for folder
            Dim selectedFolder = SelectDirectoryInput(DragDropMode.DirectoryOnly, "Choose the folder with TXT and Markdown files. Choose the search depth in the next step.")
            If selectedFolder Is Nothing Then Return

            ' 2) Confirm scope before any recursive walk. Do not read document contents here.
            Dim scope = ShowCustomYesNoBox("Where should Analyze TXT look for .txt and .md files?" & vbCrLf & selectedFolder,
                                           "Include subfolders", "This folder only", $"{AN} Text File Analyzer")
            If scope <> 1 AndAlso scope <> 2 Then Return
            Dim search = If(scope = 1, System.IO.SearchOption.AllDirectories, System.IO.SearchOption.TopDirectoryOnly)
            Dim skippedLinks As New System.Collections.Generic.List(Of System.String)()
            Dim txtFiles As System.String() = {}
            Dim scanFailure As System.Exception = Nothing
            Try
                Using progress As New SLib.OcrChunkStatusDialog("Analyze TXT", System.String.Empty),
                      scan As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(HostWindowLifetimeToken, progress.CancellationToken)
                    Dim token = scan.Token
                    Await progress.ShowAsync("Looking for TXT and Markdown files...", token)
                    txtFiles = Await System.Threading.Tasks.Task.Run(Function() DirectorySources(selectedFolder, search, skippedLinks, token), token)
                    token.ThrowIfCancellationRequested()
                End Using
            Catch ex As System.OperationCanceledException
                Return
            Catch ex As System.Exception
                scanFailure = ex
            End Try
            Await EnsureUIThread()
            If scanFailure IsNot Nothing Then
                ShowCustomMessageBox("Could not complete the file list. Analysis did not start." & vbCrLf & scanFailure.Message)
                Return
            End If

            Dim scopeText = If(scope = 1, "including subfolders", "in this folder only")
            Dim warning = System.String.Empty
            If skippedLinks.Count > 0 Then
                warning = vbCrLf & $"Skipped {skippedLinks.Count} linked files or folders to stay inside the selected tree." &
                    vbCrLf & System.String.Join(vbCrLf, skippedLinks.Take(5).Select(Function(item) DirectorySourceName(selectedFolder, item)))
                If skippedLinks.Count > 5 Then warning &= vbCrLf & "..."
            End If
            If txtFiles.Length = 0 Then
                ShowCustomMessageBox($"No .txt or .md files found {scopeText}." & warning, $"{AN} Text File Analyzer")
                Return
            End If
            If ShowCustomYesNoBox($"Found {txtFiles.Length:N0} .txt/.md file(s) {scopeText}." & vbCrLf & selectedFolder & warning &
                                  vbCrLf & vbCrLf & "Continue to analysis settings?", "Continue", "Cancel", $"{AN} Text File Analyzer") <> 1 Then Return

            ' 3) Use TAB as the virtual-CSV separator (avoids collisions with file content)
            Dim dirSeparator As String = vbTab

            ' 4) Collect parameters
            Dim promptDefault As String = GetSetting("DIR_Prompt", "")
            Dim chunkDefault As Integer = GetSetting(Of Integer)("DIR_ChunkSize", 10)
            Dim startFileDefault As Integer = GetSetting(Of Integer)("DIR_StartFile", 0)
            Dim fileCountDefault As Integer = GetSetting(Of Integer)("DIR_FileCount", 0)
            Dim resultStartLineDefault As Integer = GetSetting(Of Integer)("DIR_ResultStartLine", 1)
            Dim resultStartColDefault As Integer = GetSetting(Of Integer)("DIR_ResultStartColumn", 1)
            Dim attemptsDefault As Integer = GetSetting(Of Integer)("DIR_Attempts", 2)

            Dim do2ndModel As Boolean? = GetSetting(Of Boolean)("DIR_UseSecondModel", False)
            If Not String.IsNullOrWhiteSpace(INI_AlternateModelPath) Then
                ' keep checkbox available
            ElseIf INI_SecondAPI Then
                ' keep checkbox available
            Else
                do2ndModel = CType(Nothing, Boolean?)
            End If

            Dim p0 As New SLib.InputParameter("Prompt for analysis", promptDefault) With {
                .Multiline = True,
                .MultilineHeight = 150
            }
            Dim p1 As New SLib.InputParameter("Maximum files per model call", chunkDefault)
            Dim contextOptions As System.String() = {"0", "8K", "16K", "32K", "64K", "100K", "128K", "200K", "256K", "400K", "512K", "1M", "2M"}
            Dim savedContext = GetSetting(Of System.Int32)("DIR_ContextTokens", 0)
            Dim contextText = contextOptions.FirstOrDefault(Function(item) DirectoryBatchBudget.ParseContext(item) = savedContext)
            Dim contextField As New SLib.InputParameter("Model context in tokens (0 = fixed file count)",
                If(contextText, savedContext.ToString(System.Globalization.CultureInfo.InvariantCulture)), contextOptions) With {
                .AllowCustomValue = True,
                .ToolTipText = "Choose a preset or type the full usable context. 1M = 1’000’000 tokens. For an exact limit such as 1048576, enter the number directly. Check the saved value when changing models."
            }
            Dim p3 As New SLib.InputParameter("Starting file number (0 = from beginning)", startFileDefault)
            Dim p4 As New SLib.InputParameter("Number of files to process (0 = all)", fileCountDefault)
            Dim p5 As New SLib.InputParameter("Result start line (row in Excel)", resultStartLineDefault)
            Dim p6 As New SLib.InputParameter("Result start column (1 = A)", resultStartColDefault)
            Dim p7 As New SLib.InputParameter("Number of attempts (in case of errors)", attemptsDefault) With {
                .ToolTipText = "For structured reports, use at least 2 attempts so the model can recheck quotations even for a single file or section. Retries use tokens."
            }

            Dim p8 As SLib.InputParameter
            If do2ndModel.HasValue Then
                p8 = New SLib.InputParameter("Use the secondary model", do2ndModel.Value)
                If Not String.IsNullOrWhiteSpace(INI_AlternateModelPath) Then
                    p8 = New SLib.InputParameter("Use a secondary model", do2ndModel.Value)
                End If
            Else
                p8 = New SLib.InputParameter("Use a secondary model", CType(Nothing, Boolean?))
            End If

            p8.ToolTipText = "For report profiles, Resume reuses completed results from other models. Only outstanding or changed files use the selected model. Check its context limit."
            Dim loadReport As New SLib.InputParameter("Load report prompt from file (new workbook)", False) With {
                .ToolTipText = "Choose a profile from Analyze Tools > Analyze TXT Assistant. Use drag and drop or Browse. Report profiles use new sheets starting at A1. Keep the profile outside the source folder. Reports store protected .rirun checkpoints in the text folder."
            }
            Dim linkPdfs As New SLib.InputParameter("Link original PDFs (choose folder)", False) With {
                .ToolTipText = "Choose the PDF root matching the selected text folder. Adds a PDF column. Only file names are checked locally."
            }
            Dim portableLinks As New SLib.InputParameter("Portable links (save workbook in text folder)", False) With {
                .ToolTipText = "Save this workbook inside the selected text folder. Move it together with the files. For independent moves, edit the yellow folder cells."
            }
            Dim prms() As SLib.InputParameter = {p0, p1, contextField, p3, p4, p5, p6, p7, p8, loadReport, linkPdfs, portableLinks}
            If ShowCustomVariableInputForm("Select or type the full model context. Analyze TXT reserves 20% plus space for the prompt and reply. Oversized files are split only if the full request fails.", $"{AN} Text File Analyzer", prms) = False Then
                Return
            End If

            ' Read back + persist
            Dim contextTokens = DirectoryBatchBudget.ParseContext(CStr(contextField.Value))
            Dim inputPrompt As String = If(TryCast(p0.Value, String), "")
            If CBool(loadReport.Value) Then
                Dim promptFile = SelectDirectoryInput(DragDropMode.FileOnly, "Choose an Analyze TXT report profile. Create one under Analyze Tools > Analyze TXT Assistant.")
                If promptFile Is Nothing Then Return
                If txtFiles.Contains(promptFile, System.StringComparer.OrdinalIgnoreCase) Then
                    ShowCustomMessageBox("Move the report prompt outside the folder you want to analyze.")
                    Return
                End If
                inputPrompt = ReadDirectorySource(promptFile, New System.Text.UTF8Encoding(False, True))
            End If
            Dim definition As DirectoryAnalysisProfile = DirectoryAnalysisProfile.Parse(inputPrompt)
            If CBool(loadReport.Value) AndAlso definition Is Nothing Then
                ShowCustomMessageBox("Choose a report prompt that starts with [AnalyzeTXT].")
                Return
            End If
            If definition Is Nothing Then OtherPrompt = inputPrompt
            Dim chunkSize As Integer = Math.Max(1, CInt(SafeToInt(p1.Value, 10)))
            Dim startFile As Integer = Math.Max(0, CInt(SafeToInt(p3.Value, 0)))
            Dim fileCount As Integer = Math.Max(0, CInt(SafeToInt(p4.Value, 0)))
            Dim resultStartLine As Integer = CInt(SafeToInt(p5.Value, 3))
            Dim resultStartCol As Integer = CInt(SafeToInt(p6.Value, 1))
            Dim llmAttempts As Integer = Math.Max(1, CInt(SafeToInt(p7.Value, 2)))

            UseSecondAPI = False
            If TypeOf p8.Value Is Boolean Then
                UseSecondAPI = CBool(p8.Value)
            End If

            If Not CBool(loadReport.Value) Then SaveSetting("DIR_Prompt", inputPrompt)
            SaveSetting("DIR_ChunkSize", chunkSize)
            SaveSetting("DIR_ContextTokens", contextTokens)
            SaveSetting("DIR_StartFile", startFile)
            SaveSetting("DIR_FileCount", fileCount)
            SaveSetting("DIR_ResultStartLine", resultStartLine)
            SaveSetting("DIR_ResultStartColumn", resultStartCol)
            SaveSetting("DIR_Attempts", llmAttempts)
            SaveSetting("DIR_UseSecondModel", UseSecondAPI)
            Try : My.Settings.Save() : Catch : End Try

            If inputPrompt.Trim().Length < 5 Then
                ShowCustomMessageBox("Please provide a more detailed prompt (at least 5 characters).")
                Return
            End If

            ' Compute the file range to process (1-based indices into txtFiles)
            Dim firstFileIdx As Integer = If(startFile > 0, startFile, 1)
            Dim lastFileIdx As Integer = If(fileCount > 0, CInt(Math.Min(CLng(firstFileIdx) + fileCount - 1L, CLng(txtFiles.Length))), txtFiles.Length)

            If firstFileIdx > txtFiles.Length Then
                ShowCustomMessageBox($"Starting file ({firstFileIdx}) exceeds total file count ({txtFiles.Length}).")
                Return
            End If

            Dim pdfRoot As System.String = Nothing
            If CBool(linkPdfs.Value) Then
                If definition IsNot Nothing AndAlso definition.Columns.Length >= 16384 Then
                    ShowCustomMessageBox("The profile leaves no column for PDF links.")
                    Return
                End If
                If definition Is Nothing AndAlso resultStartCol > 16382 Then
                    ShowCustomMessageBox("Choose a starting column with room for the result and PDF link.")
                    Return
                End If
                pdfRoot = SelectDirectoryInput(DragDropMode.DirectoryOnly, "Choose the folder with the original PDFs. For extracted_text, this is usually its parent folder.")
                If pdfRoot Is Nothing Then Return
            End If
            Dim links As New DirectoryLinks(selectedFolder, pdfRoot, CBool(portableLinks.Value))
            If links.WithPdf Then
                Dim conversionRoot = selectedFolder
                If txtFiles.Any(Function(path) System.Text.RegularExpressions.Regex.IsMatch(System.IO.Path.GetFileName(path),
                        "~ri-(?:[0-9a-f]{20}|[0-9a-f]{32})\.pdf\.(?:txt|md)$", System.Text.RegularExpressions.RegexOptions.IgnoreCase Or System.Text.RegularExpressions.RegexOptions.CultureInvariant)) Then
                    conversionRoot = ShowCustomInputBox("Shortened PDF names were found. Confirm the text folder as it was at conversion time. If it has moved, enter its previous full path. No files will be read there.",
                                                        AN & " Text File Analyzer", True, selectedFolder)
                    If System.String.IsNullOrWhiteSpace(conversionRoot) Then Return
                    conversionRoot = conversionRoot.Trim().Trim(System.Convert.ToChar(34)).Replace("/"c, "\"c)
                End If
                Dim pdfSkipped As New System.Collections.Generic.List(Of System.String)()
                Dim pdfFailure As System.Exception = Nothing
                Dim pdfWarning = System.String.Empty
                Try
                    Using progress As New SLib.OcrChunkStatusDialog("Analyze TXT", System.String.Empty),
                          scan As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(HostWindowLifetimeToken, progress.CancellationToken)
                        Dim token = scan.Token
                        Await progress.ShowAsync("Matching original PDF paths...", token)
                        pdfWarning = Await System.Threading.Tasks.Task.Run(
                            Function()
                                links.IndexOriginals(search, conversionRoot, pdfSkipped, token)
                                Return links.CheckPdfSelection(txtFiles, firstFileIdx, lastFileIdx, token)
                            End Function, token)
                        token.ThrowIfCancellationRequested()
                    End Using
                Catch ex As System.OperationCanceledException
                    Return
                Catch ex As System.Exception
                    pdfFailure = ex
                End Try
                Await EnsureUIThread()
                If pdfFailure IsNot Nothing Then
                    ShowCustomMessageBox("Cannot build the PDF file list. Analysis did not start." & vbCrLf & pdfFailure.Message)
                    Return
                End If
                If pdfSkipped.Count > 0 Then pdfWarning &= vbCrLf & $"Skipped {pdfSkipped.Count} linked files or folders when locating PDFs."
                If pdfWarning.Length > 0 AndAlso ShowCustomYesNoBox(pdfRoot & vbCrLf & pdfWarning & vbCrLf & "Continue with this selection?",
                        "Continue", "Cancel", AN & " Text File Analyzer") <> 1 Then Return
            End If

            ' Remember v1 keys before the alternate-model picker replaces the secondary settings.
            Dim legacyKeys As New System.Collections.Generic.Dictionary(Of System.String, System.String)(System.StringComparer.Ordinal)
            If definition IsNot Nothing Then
                Dim contract = definition.SystemInstruction(INI_PreCorrection)
                AddLegacyDirectoryKey(legacyKeys, definition, contract, False)
                AddLegacyDirectoryKey(legacyKeys, definition, contract, True)
            End If

            ' 5) If a second/alternate model is desired, prepare
            If UseSecondAPI Then
                If Not String.IsNullOrWhiteSpace(INI_AlternateModelPath) Then
                    If Not ShowModelSelection(_context, INI_AlternateModelPath) Then
                        originalConfigLoaded = False
                        ShowCustomMessageBox("The secondary model could not be loaded — aborting.")
                        Return
                    End If
                End If
            End If

            If definition IsNot Nothing Then
                Await RunDirectoryReportAsync(definition, links, txtFiles, firstFileIdx, lastFileIdx, chunkSize, contextTokens, llmAttempts, UseSecondAPI, legacyKeys)
                Return
            End If

            ' Build lookup: numeric file index (1-based, as string) -> full path
            ' The LLM receives these integers as LineInFile — trivial to echo back correctly.
            Dim filePathByIndex As New Dictionary(Of String, String)()
            For idx = 0 To txtFiles.Length - 1
                filePathByIndex(CStr(idx + 1)) = txtFiles(idx)
            Next

            ' 6) Build system prompt — temporarily set Separator so {Separator} interpolates to TAB
            Dim originalSeparator As String = Separator
            Dim sysPrompt As String
            Try
                Separator = dirSeparator
                sysPrompt = InterpolateAtRuntime(SP_ParseFile)
            Finally
                Separator = originalSeparator
            End Try

            Dim headerColumns As New List(Of String) From {"Filename", "Content"}
            Dim headerOut As String = BuildChunkHeader("LineInFile", headerColumns, dirSeparator)

            Dim envelope = "<LINESTOPROCESS>" & headerOut & System.Environment.NewLine & "</LINESTOPROCESS>"
            Dim plan = CreateDirectoryBudget(chunkSize, contextTokens, UseSecondAPI, sysPrompt, OtherPrompt, envelope, False)

            ' 7) Prepare Excel output header
            Dim ws As Microsoft.Office.Interop.Excel.Worksheet = CType(Globals.ThisAddIn.Application.ActiveSheet, Microsoft.Office.Interop.Excel.Worksheet)
            Dim outRow As Integer = Math.Max(1, resultStartLine)
            Dim outCol As Integer = Math.Max(1, resultStartCol)

            If Not PromptForFreshWorksheetIfNeeded(ws, outRow, outCol, $"{AN} Text File Analyzer") Then
                Return
            End If

            Dim headerInserted As Boolean = False
            Dim insertedRowsTotal As Integer = 0

            ' Total files in the selected range (for progress reporting)
            Dim totalFiles As Integer = lastFileIdx - firstFileIdx + 1

            Dim InsertHeader As System.Action =
                    Sub()
                        If headerInserted Then Return

                        Dim headerStartRow As Integer = outRow

                        Dim defaultSize As Double
                        Try
                            Dim cellsRange As Excel.Range = CType(ws.Cells, Excel.Range)
                            defaultSize = CDbl(cellsRange.Font.Size)
                        Catch
                            defaultSize = 11
                        End Try

                        ' Title
                        Dim titleCell As Excel.Range = CType(ws.Cells(outRow, outCol), Excel.Range)
                        titleCell.Value = "Text File Analysis Report"
                        With titleCell.Font
                            .Bold = True
                            .Size = defaultSize + 2
                        End With
                        outRow += 1

                        ' Empty line
                        outRow += 1

                        ' One editable base per tree for all linked rows.
                        links.WriteBases(ws, outRow, outCol, False)
                        outRow += If(links.WithPdf, 2, 1)

                        ' File count row
                        CType(ws.Cells(outRow, outCol), Excel.Range).Value = "Files:"
                        CType(ws.Cells(outRow, outCol + 1), Excel.Range).Value = txtFiles.Length.ToString() & If(totalFiles < txtFiles.Length, $" (processing {totalFiles}: #{firstFileIdx}–#{lastFileIdx})", "")
                        outRow += 1

                        ' Date row
                        CType(ws.Cells(outRow, outCol), Excel.Range).Value = "Date:"
                        CType(ws.Cells(outRow, outCol + 1), Excel.Range).Value = DateTime.Now.ToString("G")
                        outRow += 1

                        ' Instruction row
                        CType(ws.Cells(outRow, outCol), Excel.Range).Value = "Prompt:"
                        WriteLiteralCell(CType(ws.Cells(outRow, outCol + 1), Excel.Range), OtherPrompt)
                        Dim promptColumn As Excel.Range = CType(ws.Columns(outCol + 1), Excel.Range)
                        promptColumn.ColumnWidth = 100
                        Dim promptCell As Excel.Range = CType(ws.Cells(outRow, outCol + 1), Excel.Range)
                        promptCell.WrapText = True
                        outRow += 1

                        ' Model row
                        CType(ws.Cells(outRow, outCol), Excel.Range).Value = "Model:"
                        WriteLiteralCell(CType(ws.Cells(outRow, outCol + 1), Excel.Range), If(UseSecondAPI, INI_Model_2, INI_Model))
                        outRow += 1

                        ' Chunksize row
                        CType(ws.Cells(outRow, outCol), Excel.Range).Value = "Chunksize:"
                        CType(ws.Cells(outRow, outCol + 1), Excel.Range).Value = plan.Description
                        outRow += 1

                        ' Input policy
                        CType(ws.Cells(outRow, outCol), Excel.Range).Value = "Input policy:"
                        CType(ws.Cells(outRow, outCol + 1), Excel.Range).Value = "Full text. Oversized files are split only after a failed individual request."
                        outRow += 1

                        ' Empty line
                        outRow += 1

                        ' Data header
                        CType(ws.Cells(outRow, outCol), Excel.Range).Value = "File"
                        CType(ws.Cells(outRow, outCol + 1), Excel.Range).Value = "Result"
                        Dim finalColumn = outCol + If(links.WithPdf, 2, 1)
                        If links.WithPdf Then
                            CType(ws.Cells(outRow, finalColumn), Excel.Range).Value2 = "PDF"
                            CType(ws.Columns(finalColumn), Excel.Range).ColumnWidth = 40
                        End If
                        Dim headerCellsRange As Excel.Range = CType(ws.Range(ws.Cells(outRow, outCol), ws.Cells(outRow, finalColumn)), Excel.Range)
                        headerCellsRange.Font.Bold = True

                        Dim headerEndRow As Integer = outRow
                        Dim headerRange As Excel.Range = CType(ws.Range(ws.Cells(headerStartRow, outCol), ws.Cells(headerEndRow, finalColumn)), Excel.Range)
                        headerRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignLeft
                        headerRange.VerticalAlignment = Excel.XlVAlign.xlVAlignTop

                        CType(ws.Cells(outRow, outCol), Excel.Range).HorizontalAlignment = Excel.XlHAlign.xlHAlignLeft

                        ' Set File column width to accommodate filenames
                        Dim fileColumn As Excel.Range = CType(ws.Columns(outCol), Excel.Range)
                        fileColumn.ColumnWidth = If(scope = 1, 40, 25)

                        outRow += 1
                        headerInserted = True
                    End Sub

            ' Progress bar initialization
            Try
                ShowProgressBarInSeparateThread(AN & " Text File Analyzer", "Analyzing files...")
                ProgressBarModule.CancelOperation = False
                GlobalProgressValue = 0
                GlobalProgressMax = totalFiles
                GlobalProgressLabel = $"Processing 0 of {totalFiles} files..."
            Catch
            End Try

            Dim processedFiles As Integer = 0
            Dim cancelled As Boolean = False

            ' 8) Stream files and process in chunks — content is read per-file, never all at once
            Dim chunkBuffer As New System.Text.StringBuilder(64 * 1024)
            Dim chunkFirstLine As Long = 0
            Dim chunkLastLine As Long = 0
            Dim chunkCounter As Integer = 0
            Dim readProblem As System.String = Nothing

            Dim classicTitle = ws.Name
            Dim classicPage As System.Int32 = 1
            Dim firstOnPage As System.Int32 = outRow
            Dim classicLimit As System.Int32 = If(links.WithPdf, 30000, 60000)
            Dim FlushChunk As System.Func(Of System.Threading.Tasks.Task) =
                            Async Function() As System.Threading.Tasks.Task
                                If chunkCounter <= 0 OrElse chunkFirstLine <= 0 OrElse ProgressBarModule.CancelOperation Then Return
                                If plan.MeasuresSize Then LogDirectoryEvent($"#{chunkFirstLine}-#{chunkLastLine} {plan.Diagnostic}")

                                Dim body As String = chunkBuffer.ToString()
                                If body.Length > 0 AndAlso Not body.StartsWith(headerOut, StringComparison.Ordinal) Then
                                    body = headerOut & Environment.NewLine & body
                                End If

                                If headerInserted AndAlso (outRow - firstOnPage + chunkCounter > classicLimit OrElse
                                        outRow + CLng(chunkCounter) + 3 > ws.Rows.Count) Then
                                    Await EnsureUIThread()
                                    classicPage += 1
                                    ws = NextDirectorySheet(ws, classicTitle, classicPage)
                                    outRow = 1
                                    firstOnPage = 1
                                    headerInserted = False
                                    InsertHeader()
                                End If
                                ' Remember where new rows will start so we can post-process them
                                Dim rowBeforeChunk As Integer = outRow

                                If readProblem IsNot Nothing OrElse plan.Oversized OrElse plan.EndpointOverflow Then
                                    Dim result As System.String = readProblem
                                    If result Is Nothing Then
                                        result = Await AnalyzeLargeTextAsync(plan, chunkFirstLine, body, headerOut, sysPrompt, UseSecondAPI, llmAttempts)
                                        Await EnsureUIThread()
                                        If ProgressBarModule.CancelOperation Then Return
                                    End If
                                    ' Excel cells hold at most 32767 UTF-16 units. Keep continuations linked.
                                    Dim offset As System.Int32 = 0
                                    While offset < result.Length
                                        InsertHeader()
                                        Dim length = System.Math.Min(32767, result.Length - offset)
                                        If offset + length < result.Length AndAlso System.Char.IsHighSurrogate(result(offset + length - 1)) Then length -= 1
                                        Dim target = CType(ws.Cells(outRow, outCol + 1), Microsoft.Office.Interop.Excel.Range)
                                        CType(ws.Cells(outRow, outCol), Excel.Range).Value2 = chunkFirstLine.ToString()
                                        target.NumberFormat = "@"
                                        WriteLiteralCell(target, result.Substring(offset, length))
                                        target.WrapText = True
                                        offset += length
                                        outRow += 1
                                        insertedRowsTotal += 1
                                    End While
                                Else
                                    Await ProcessOneChunk(
                                        sysPrompt,
                                        body,
                                        chunkFirstLine,
                                        chunkLastLine,
                                        UseSecondAPI,
                                        llmAttempts,
                                        InsertHeader,
                                        Function() outRow,
                                        Sub(n As Integer)
                                            outRow += n
                                            insertedRowsTotal += n
                                        End Sub,
                                        ws,
                                        outCol,
                                        dirSeparator,
                                        directoryHeader:=headerOut
                                    )
                                End If

                                ' Post-process: resolve numeric line indices back to filename hyperlinks.
                                ' The LLM returns simple integers (e.g. "3") which are trivial for even
                                ' lightweight models. We look up the full path and replace the cell value
                                ' with a clickable hyperlink showing the filename.
                                If outRow > rowBeforeChunk Then
                                    For r = rowBeforeChunk To outRow - 1
                                        Try
                                            Dim cell As Excel.Range = CType(ws.Cells(r, outCol), Excel.Range)
                                            Dim cellVal As String = If(TryCast(cell.Value, String), If(cell.Value IsNot Nothing, cell.Value.ToString(), ""))
                                            If String.IsNullOrWhiteSpace(cellVal) Then Continue For

                                            Dim lineKey As String = cellVal.Trim()
                                            Dim fullPath As String = Nothing

                                            If filePathByIndex.TryGetValue(lineKey, fullPath) Then
                                                links.WriteLinks(ws, r, outCol, outCol + 2, fullPath)
                                            Else
                                                ' Try as a range key (e.g. "3-5") from diagnostic/error rows,
                                                ' or as a bare integer that wasn't in the dictionary
                                                If lineKey.Contains("-") Then
                                                    Dim parts = lineKey.Split("-"c)
                                                    If parts.Length = 2 Then
                                                        Dim startIdx As Integer = 0
                                                        Dim endIdx As Integer = 0
                                                        If Integer.TryParse(parts(0).Trim(), startIdx) AndAlso Integer.TryParse(parts(1).Trim(), endIdx) Then
                                                            Dim names As New List(Of String)()
                                                            For fi = startIdx To endIdx
                                                                Dim fp As String = Nothing
                                                                If filePathByIndex.TryGetValue(fi.ToString(), fp) Then
                                                                    names.Add(DirectorySourceName(selectedFolder, fp))
                                                                End If
                                                            Next
                                                            If names.Count > 0 Then
                                                                cell.NumberFormat = "@"
                                                                WriteLiteralCell(cell, System.String.Join(", ", names))
                                                            End If
                                                        End If
                                                    End If
                                                End If
                                            End If
                                        Catch linkError As System.Exception
                                            links.WithoutLink += 1
                                            LogDirectoryEvent($"Row {r} link failed ({linkError.GetType().Name}).")
                                        End Try
                                    Next
                                End If

                                Dim filesProcessedThisChunk As Integer = CInt(chunkLastLine - chunkFirstLine + 1)
                                processedFiles += filesProcessedThisChunk
                                Try
                                    GlobalProgressValue = processedFiles
                                    GlobalProgressLabel = $"Processing {processedFiles} of {totalFiles} files..."
                                Catch
                                End Try

                                readProblem = Nothing
                                plan.Reset()
                                chunkBuffer.Clear()
                                chunkCounter = 0
                                chunkFirstLine = 0
                                chunkLastLine = 0
                            End Function

            Dim fileIndex As Long = 0
            For Each fp In txtFiles
                If ProgressBarModule.CancelOperation Then
                    cancelled = True
                    Exit For
                End If

                fileIndex += 1

                ' Skip files outside the requested range
                If fileIndex < firstFileIdx Then Continue For
                If fileIndex > lastFileIdx Then Exit For

                Dim fileName As String = Path.GetFileName(fp)

                ' Read file content on demand (not cached) to keep memory flat
                Dim content As String = ""
                Try
                    Try
                        content = ReadDirectorySource(fp, New System.Text.UTF8Encoding(False, True))
                    Catch invalid As System.Text.DecoderFallbackException
                        content = ReadDirectorySource(fp, System.Text.Encoding.GetEncoding(1252))
                        LogDirectoryEvent($"#{fileIndex} Windows-1252 fallback. Check source encoding.")
                    End Try
                    ' Keep one physical row per file for the classic retry protocol.
                    content = content.Replace(vbCrLf, " ").Replace(vbLf, " ").Replace(vbCr, " ").Replace(vbTab, " ")
                Catch ex As System.Exception
                    content = Nothing
                    LogDirectoryEvent($"#{fileIndex} read error ({ex.GetType().Name}).")
                End Try
                If content Is Nothing Then
                    Await FlushChunk()
                    If ProgressBarModule.CancelOperation Then Exit For
                    readProblem = "[INCOMPLETE] File could not be read."
                    chunkFirstLine = fileIndex
                    chunkLastLine = fileIndex
                    chunkCounter = 1
                    Await FlushChunk()
                    Continue For
                End If

                ' Build virtual CSV line: numeric index <TAB> Filename <TAB> Content
                ' The LLM sees the integer as LineInFile and echoes it back reliably.
                Dim record = fileIndex.ToString() & dirSeparator & fileName & dirSeparator & content & System.Environment.NewLine
                content = Nothing
                If Not plan.TryAdd(record) Then
                    Await FlushChunk()
                    If ProgressBarModule.CancelOperation Then Exit For
                    If Not plan.TryAdd(record) Then Throw New System.InvalidOperationException("Cannot start an empty file batch.")
                End If
                If chunkCounter = 0 Then
                    chunkBuffer.AppendLine(headerOut)
                    chunkFirstLine = fileIndex
                End If
                chunkBuffer.Append(record)
                record = Nothing
                chunkCounter += 1
                chunkLastLine = fileIndex

                If plan.Full Then
                    If ProgressBarModule.CancelOperation Then
                        cancelled = True
                        Exit For
                    End If
                    Await FlushChunk()
                End If
            Next

            ' Flush remaining partial chunk
            If Not cancelled AndAlso Not ProgressBarModule.CancelOperation Then Await FlushChunk()
            cancelled = cancelled OrElse ProgressBarModule.CancelOperation

            ' Ensure header + "No findings." if nothing was inserted
            If Not cancelled Then
                If insertedRowsTotal = 0 Then
                    If Not headerInserted Then InsertHeader()
                    CType(ws.Cells(outRow, outCol), Excel.Range).Value = ""
                    CType(ws.Cells(outRow, outCol + 1), Excel.Range).Value = "No findings."
                    Dim nfRange As Excel.Range = ws.Range(ws.Cells(outRow, outCol), ws.Cells(outRow, outCol + 1))
                    nfRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignLeft
                    nfRange.VerticalAlignment = Excel.XlVAlign.xlVAlignTop
                    CType(ws.Cells(outRow, outCol + 1), Excel.Range).WrapText = True
                    outRow += 1
                End If
            End If

            If Not cancelled AndAlso headerInserted Then
                outRow += 1
                CType(ws.Cells(outRow, outCol), Excel.Range).Value = "Created by " & AN & " (processed " & processedFiles & " of " & totalFiles & " files)" & plan.Summary
                CType(ws.Cells(outRow, outCol), Excel.Range).Font.Italic = True
            End If

            ' Close progress bar and show completion/cancellation message
            Try
                If ProgressBarModule.CancelOperation Then
                    ShowCustomMessageBox("Text file analysis cancelled by user (processed " & processedFiles & " of " & totalFiles & " files).", $"{AN} Text File Analyzer")
                Else
                    ProgressBarModule.CancelOperation = True
                    ShowCustomMessageBox("Text file analysis completed (processed " & processedFiles & " of " & totalFiles & " files)." & plan.Summary & links.Summary, $"{AN} Text File Analyzer")
                End If
            Catch
            End Try

            If UseSecondAPI AndAlso originalConfigLoaded Then
                RestoreDefaults(_context, originalConfig)
                originalConfigLoaded = False
            End If

        Catch ex As System.Exception
            LogDirectoryEvent("Analysis or report failed (" & ex.GetType().Name & ").")
            If Not HostWindowLifetimeToken.IsCancellationRequested Then
                ShowCustomMessageBox("Analyze TXT stopped. " & ex.Message & vbCrLf &
                    "For a report profile, keep the .rirun file and select Resume with the same settings to reuse completed results.")
            End If
        Finally
            System.Threading.Interlocked.Exchange(directoryBusy, 0)
            If ProgressBarModule.CancelOperation = False Then
                Try
                    ProgressBarModule.CancelOperation = True
                Catch
                End Try
            End If

            If UseSecondAPI AndAlso originalConfigLoaded Then
                RestoreDefaults(_context, originalConfig)
                originalConfigLoaded = False
            End If
        End Try
    End Sub

End Class