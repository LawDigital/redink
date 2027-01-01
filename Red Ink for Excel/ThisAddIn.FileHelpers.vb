' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.FileHelpers.vb
' Purpose: Provides file path acquisition via drag-and-drop form and content
'          loading utilities for supported document types with optional OCR.
'
' Architecture:
'  - Report reader failures through FileReadResult and never use diagnostics as document content.
' - This file contributes to the partial class ThisAddIn.
' - Relies on external helper methods (e.g., RemoveCR, ShowCustomMessageBox,
'   ExpandEnvironmentVariables, ReadTextFile, ReadRtfAsText, ReadWordDocument,
'   ReadPdfAsText, ReadBinaryFileViaLLM) from SharedLibrary.SharedLibrary.SharedMethods.
' - Uses a modal DragDropForm UI to capture a user-selected file path.
' - Validates file existence before returning or processing.
' - Asynchronous content loading for PDF to allow OCR and user interaction flags.
' - File type dispatch via Select Case on extension for text extraction.
' - Binary/media files (images, audio, video) are sent to the LLM as binary objects.
' =============================================================================

Option Strict On
Option Explicit On

Imports System.Diagnostics
Imports System.IO
Imports System.Threading.Tasks
Imports System.Windows.Forms
Imports SharedLibrary.SharedLibrary.SharedMethods

Partial Public Class ThisAddIn

    ''' <summary>
    ''' Retrieves content from a web URL and stores it as a temporary file.
    ''' Documents are downloaded as original files; websites are retrieved via the shared WebView2 importer and stored as text.
    ''' </summary>
    Public Async Function CreateTempFileFromUrlAsync(url As String) As Task(Of String)
        Return Await SharedLibrary.SharedLibrary.SharedMethods.CreateTempFileFromUrlAsync(
            url,
            SharedLibrary.SharedLibrary.SharedMethods.GetDefaultWebImportSupportedExtensions(INI_AllowLegacyDocFiles, False))
    End Function

    ''' <summary>
    ''' Opens a drag-and-drop selection form, obtains a file path, normalizes it,
    ''' validates existence, and returns the absolute path or empty string on failure.
    ''' </summary>
    ''' <returns>Full file path if found; otherwise empty string.</returns>
    Public Function GetFileName() As String
        Dim filePath As String = ""
        Try
            If String.IsNullOrWhiteSpace(filePath) Then
                Using form As New DragDropForm()
                    If form.ShowDialog() = DialogResult.OK Then
                        filePath = form.SelectedFilePath
                    Else
                        ' User cancelled or closed form
                        Return String.Empty
                    End If
                End Using
            End If

            filePath = RemoveCR(filePath.Trim())
            filePath = Path.GetFullPath(filePath)
            If Not File.Exists(filePath) Then
                ShowCustomMessageBox($"The file '{filePath}' was not found.")
                Return ""
            End If
            Return filePath

        Catch ex As System.Exception
            ShowCustomMessageBox($"An error occurred reading the file '{filePath}': {ex.Message}")
            Return ""
        End Try
    End Function

    ''' <summary>
    ''' Retrieves textual content from a supported file, returning extended result with PDF completeness info.
    ''' Supports optional worksheet selection for Excel workbooks.
    ''' </summary>
    ''' <param name="optionalFilePath">File path to load; environment variables are expanded when provided.</param>
    ''' <param name="Silent">Suppresses UI error/notification messages when set to True.</param>
    ''' <param name="DoOCR">Enables OCR while reading PDF files when True.</param>
    ''' <param name="AskUser">Indicates whether PDF processing may prompt the user.</param>
    ''' <param name="AskWorksheetSelection">
    ''' For Excel workbooks, when <c>True</c> and <paramref name="Silent"/> is <c>False</c>,
    ''' allows the user to choose one worksheet or all worksheets.
    ''' </param>
    ''' <returns>
    ''' A <see cref="FileReadResult"/> containing the extracted content and whether a PDF may be incomplete.
    ''' </returns>
    Public Async Function GetFileContentEx(Optional ByVal optionalFilePath As String = Nothing,
                                            Optional Silent As Boolean = False,
                                            Optional DoOCR As Boolean = False,
                                            Optional AskUser As Boolean = True,
                                            Optional AskWorksheetSelection As Boolean = False,
                                            Optional OcrAdditionalInstruction As System.String = Nothing,
                                            Optional ShowOCRProgress As System.Boolean = False,
                                            Optional ReturnMarkdown As System.Boolean = False,
                                            Optional OcrCleanupMode As OcrMarkdownCleanupMode = OcrMarkdownCleanupMode.None,
                                            Optional OcrBatchPages As System.Int32 = -1,
                                            Optional MarkdownPreparation As PdfMarkdownPreparationOptions = Nothing,
                                         Optional AllowOcrEngineChoice As System.Boolean = False,
                                         Optional selectedPdfOcrRoute As System.Nullable(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrRoute) = Nothing,
                                         Optional windowsOcrLanguageTag As System.String = Nothing,
                                         Optional cancellationToken As System.Threading.CancellationToken = Nothing) As System.Threading.Tasks.Task(Of FileReadResult)
        Dim result As New FileReadResult()
        Dim filePath As String = ""

        Try
            If optionalFilePath IsNot Nothing Then
                filePath = ExpandEnvironmentVariables(optionalFilePath)
            End If

            If String.IsNullOrWhiteSpace(filePath) Then
                Using form As New DragDropForm()
                    If form.ShowDialog() = DialogResult.OK Then
                        filePath = form.SelectedFilePath
                    Else
                        Return result
                    End If
                End Using
            End If

            filePath = RemoveCR(filePath.Trim())
            filePath = System.IO.Path.GetFullPath(filePath)

            If Not File.Exists(filePath) Then
                result.ReadError = "Source file not found."
                If Not Silent Then ShowCustomMessageBox($"The file '{filePath}' was not found.")
                Return result
            End If

            If Not String.IsNullOrWhiteSpace(filePath) AndAlso IO.File.Exists(filePath) Then
                Dim ext As String = IO.Path.GetExtension(filePath).ToLowerInvariant()
                Dim FromFile As String = ""
                Dim readerFailure As System.String = Nothing

                Select Case ext
                    Case ".txt", ".ini", ".csv", ".log", ".json", ".xml", ".html", ".htm",
                         ".md", ".yaml", ".yml",
                         ".vb", ".cs", ".js", ".ts", ".py", ".java", ".cpp", ".c", ".h", ".sql"
                        FromFile = ReadTextFile(filePath, ReturnErrorInsteadOfEmpty:=False, readError:=readerFailure)
                    Case ".rtf"
                        FromFile = ReadRtfAsText(filePath, ReturnErrorInsteadOfEmpty:=False, readError:=readerFailure)
                    Case ".doc"
                        If INI_AllowLegacyDocFiles Then
                            FromFile = ReadWordDocument(filePath, ReturnErrorInsteadOfEmpty:=False, readError:=readerFailure)
                        Else
                            readerFailure = "Legacy Word import is disabled. Save a .docx copy and add it instead."
                        End If
                    Case ".docx"
                        Dim coverage As System.Nullable(Of System.Boolean) = Nothing
                        FromFile = ReadDocxSandboxed(filePath, ReturnMarkdown, readerFailure, coverage)
                        If coverage.HasValue AndAlso Not coverage.Value Then
                            result.ContentWarning = "Red Ink could not read every header, footer or note. Check the document before relying on this text."
                        End If
                    Case ".xlsx"
                        FromFile = ReadXlsxSandboxed(filePath, Silent, AskWorksheetSelection, readerFailure)
                        If String.Equals(FromFile, XlsxSelectionCancelledMarker, StringComparison.Ordinal) Then
                            result.UserCancelled = True
                            result.Content = ""
                            Return result
                        End If
                    Case ".pptx"
                        FromFile = ReadPptxSandboxed(filePath, readerFailure)
                    Case ".pdf"
                        Dim pdfResult = Await ReadPdfAsTextEx(filePath, True, DoOCR, AskUser, _context,
                            OcrAdditionalInstruction, ShowOCRProgress, ReturnMarkdown,
                            OcrBatchPages:=OcrBatchPages, CancellationToken:=cancellationToken, OcrCleanupMode:=OcrCleanupMode,
                            MarkdownPreparation:=MarkdownPreparation, AllowOcrEngineChoice:=AllowOcrEngineChoice, selectedRoute:=selectedPdfOcrRoute, windowsOcrLanguageTag:=windowsOcrLanguageTag)
                        result.OcrCleanupRawContent = pdfResult.OcrCleanupRawContent
                        result.OcrCleanupReport = pdfResult.OcrCleanupReport
                        result.MarkdownPreparationSkipped = pdfResult.MarkdownPreparationSkipped
                        result.UsedWindowsOcr = pdfResult.UsedWindowsOcr
                        result.ExtractionWarnings = Global.SharedLibrary.Agents.TextExtractionDiagnostics.CopyWarnings(pdfResult.ExtractionWarnings)
                        If Not System.String.IsNullOrEmpty(pdfResult.ErrorCode) Then result.ReadError = pdfResult.ErrorCode & ": " & pdfResult.ErrorMessage
                        If Not System.String.IsNullOrEmpty(pdfResult.UnverifiedOcrPages) Then result.PdfPageCoverage = "Unverified OCR pages: " & pdfResult.UnverifiedOcrPages & "."
                        FromFile = pdfResult.Content
                        result.PdfMayBeIncomplete = pdfResult.OcrWasSkippedDueToHeuristics OrElse
                            (pdfResult.OcrAttempted AndAlso Not pdfResult.ExtractionComplete.GetValueOrDefault()) OrElse
                            (pdfResult.ExtractionComplete.HasValue AndAlso Not pdfResult.ExtractionComplete.Value)
                    Case ".eml"
                        FromFile = ReadEmlSandboxed(filePath, readError:=readerFailure)
                    Case ".msg"
                        FromFile = ReadMsgSandboxed(filePath, readError:=readerFailure)
                    Case Else
                        ' Check if this is a binary/media file the model can handle directly
                        If IsBinaryMediaExtension(ext) Then
                            Dim taskFlag = TaskFlagForExtension(ext)
                            If IsBinaryMediaSupported(_context, ext, taskFlag) Then
                                Try
                                    FromFile = Await ReadBinaryFileViaLLM(filePath, _context, "", AskUser, taskFlag, allowOcrEngineChoice:=AllowOcrEngineChoice)
                                    If String.IsNullOrWhiteSpace(FromFile) Then
                                        FromFile = ""
                                    End If
                                Catch ex As System.OperationCanceledException
                                    Throw
                                Catch ex As System.Exception
                                    FromFile = ""
                                    result.ReadError = ex.Message
                                    Global.SharedLibrary.Agents.TextExtractionDiagnostics.AddWarning(result.ExtractionWarnings, "media_extraction_failed: " & ex.Message)
                                    Debug.WriteLine("Binary media extraction failed for '" & filePath & "': " & ex.Message)
                                End Try
                            Else
                                readerFailure = "The file type '" & ext & "' is not supported by your current model configuration."
                            End If
                        Else
                            readerFailure = "Red Ink does not support this file type."
                        End If
                End Select

                If Not System.String.IsNullOrWhiteSpace(readerFailure) Then result.ReadError = readerFailure
                If Not System.String.IsNullOrWhiteSpace(result.ReadError) Then
                    result.Content = System.String.Empty
                    If Not Silent Then ShowCustomMessageBox(System.IO.Path.GetFileName(filePath) & " — " & result.ReadError)
                Else
                    result.Content = If(FromFile, System.String.Empty)
                End If
            End If

        Catch ex As System.OperationCanceledException When AskUser OrElse AllowOcrEngineChoice OrElse ShowOCRProgress OrElse ReturnMarkdown OrElse MarkdownPreparation IsNot Nothing
            Throw
        Catch ex As System.Exception
            result.ReadError = ex.Message
            If Not Silent Then ShowCustomMessageBox($"An error occurred reading the file '{filePath}': {ex.Message}")
            result.Content = ""
        End Try

        Return result
    End Function

    ''' <summary>
    ''' Retrieves textual content from a supported file (backward compatible wrapper).
    ''' Supports optional worksheet selection for Excel workbooks.
    ''' </summary>
    Public Async Function GetFileContent(Optional ByVal optionalFilePath As String = Nothing,
                                         Optional Silent As Boolean = False,
                                         Optional DoOCR As Boolean = False,
                                         Optional AskUser As Boolean = True,
                                         Optional AskWorksheetSelection As Boolean = False) As Task(Of String)
        Dim result = Await GetFileContentEx(optionalFilePath, Silent, DoOCR, AskUser, AskWorksheetSelection)
        Return result.Content
    End Function

End Class
