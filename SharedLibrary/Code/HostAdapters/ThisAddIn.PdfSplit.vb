' Part of "Red Ink" (Word and Excel)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.PdfSplit.vb
' Purpose: Select a PDF and run the complete exhibit splitter in the active Office host.
' Architecture: Both host projects compile this adapter with their own ThisAddIn,
'   picker and configuration. Standard mode uses PdfPig, shared OCR and PDFsharp.
'   Large mode delegates to the same reviewed-plan and streaming PdfPig exporter in both hosts.
' =============================================================================

Option Explicit On
Option Strict Off
Option Infer On

Imports SharedLibrary.SharedLibrary
Imports SharedLibrary.SharedLibrary.SharedMethods

Partial Public Class ThisAddIn
    ''' <summary>
    ''' Represents a segment of a PDF to be extracted as a separate exhibit file.
    ''' </summary>
    Friend Class SplitSegment
        ''' <summary>1-based start page number.</summary>
        Public Property StartPage As Integer
        ''' <summary>1-based end page number (inclusive).</summary>
        Public Property EndPage As Integer
        ''' <summary>Descriptive name for the exhibit.</summary>
        Public Property Name As String
    End Class

    Private Shared Function SplitFileName(name As String) As String
        If String.IsNullOrEmpty(name) Then Return "Document"
        Dim invalidChars As Char() = System.IO.Path.GetInvalidFileNameChars()
        Dim result As String = name
        For Each c In invalidChars
            result = result.Replace(c, "_"c)
        Next
        ' Also remove spaces for cleaner filenames
        result = result.Replace(" "c, "_"c)
        ' Limit length
        If result.Length > 50 Then result = result.Substring(0, 50)
        Return result
    End Function

    ''' <summary>
    ''' Selects standard or large-file processing before opening the PDF for analysis.
    ''' Standard processing extracts page text (with OCR if needed), sends the page texts
    ''' to the LLM to determine how to split the PDF into separate exhibits/documents,
    ''' and saves each split segment into a new subdirectory alongside the source PDF.
    ''' Output filenames follow the pattern "Exhibit 01 - Brief Description.pdf".
    ''' Shows a progress bar and supports cancellation.
    ''' </summary>
    Public Async Sub SplitPdfByExhibits()
        Dim selectedPath As String = ""

        ' Show DragDropForm for PDF file selection
        Globals.ThisAddIn.DragDropFormLabel = "Select a PDF file to split into exhibits"

        Try
            Using frm As New DragDropForm(DragDropMode.FileOnly)
                Dim __safeDialogOwner5112 As System.Windows.Forms.IWin32Window = SharedLibrary.SharedLibrary.SharedMethods.ResolveSameThreadDialogOwner()
                If If(__safeDialogOwner5112 IsNot Nothing, frm.ShowDialog(__safeDialogOwner5112), frm.ShowDialog()) = System.Windows.Forms.DialogResult.OK Then
                    selectedPath = frm.SelectedFilePath
                End If
            End Using
        Finally
            Globals.ThisAddIn.DragDropFormLabel = ""
        End Try

        If String.IsNullOrWhiteSpace(selectedPath) Then
            Return
        End If

        If Not IO.File.Exists(selectedPath) Then
            ShowCustomMessageBox("The selected file does not exist.", AN)
            Return
        End If

        Dim ext As String = IO.Path.GetExtension(selectedPath).ToLowerInvariant()
        If ext <> ".pdf" Then
            ShowCustomMessageBox($"File type '{ext}' is not supported. Only PDF files can be split.", AN)
            Return
        End If

        Dim splitMode As System.Int32 = ShowCustomYesNoBox(
            "Choose Standard for a small PDF you want the model to analyse in one pass." & System.Environment.NewLine & System.Environment.NewLine &
            "Choose Large file for thousands of pages, printed document numbers, bookmark boundaries or a saved split. It works in batches and lets you review the plan before export.",
            "Standard", "Large file", AN & " Split PDF by Exhibits")
        If splitMode = 2 Then
            Await SplitLargePdfAsync(selectedPath)
            Return
        End If
        If splitMode <> 1 Then Return

        ' Determine OCR availability and ask user
        Dim doOcr As Boolean = False
        If SharedMethods.IsOcrAvailable(_context) Then
            Dim ocrChoice As Integer = ShowCustomYesNoBox(
                "Some pages may contain scanned content that requires OCR (optical character recognition) to extract text." & vbCrLf & vbCrLf &
                "Do you want to enable OCR for pages where text extraction yields little or no content?",
                "Yes, enable OCR",
                "No, skip OCR",
                AN & " Split PDF by Exhibits")
            If ocrChoice = 0 Then
                Return ' User cancelled
            End If
            doOcr = (ocrChoice = 1)
        End If

        ' Prompt user for output language for file descriptions
        ' If empty, no description will be added to filenames (just 01.pdf, 02.pdf, etc.)
        Dim useDescription As Boolean = True
        Dim languageInput As String = ShowCustomInputBox(
            "Enter the language for exhibit descriptions in the filenames (e.g., English, German, French)." & vbCrLf & vbCrLf &
            "Leave empty if you do not want descriptions added to the filenames (files will be named 01.pdf, 02.pdf, etc.).",
            AN & " Split PDF by Exhibits",
            True,
            INI_Language1)

        If languageInput Is Nothing Then
            Return ' User cancelled (pressed Cancel/Esc)
        End If

        languageInput = languageInput.Trim()

        If String.IsNullOrEmpty(languageInput) Then
            ' No description wanted; set OutputLanguage to English for internal LLM use
            OutputLanguage = "English"
            useDescription = False
        Else
            OutputLanguage = languageInput
            useDescription = True
        End If

        ' ─────────────────────────────────────────────────────────────────
        ' STEP 1: Extract text page by page
        ' ─────────────────────────────────────────────────────────────────
        Dim pageCount As Integer = 0

        ' Get page count first
        Try
            Using pdfDoc As UglyToad.PdfPig.PdfDocument = UglyToad.PdfPig.PdfDocument.Open(selectedPath)
                pageCount = pdfDoc.NumberOfPages
            End Using
        Catch ex As System.Exception
            ShowCustomMessageBox($"Failed to open PDF: {ex.Message}", AN)
            Return
        End Try

        If pageCount = 0 Then
            ShowCustomMessageBox("The PDF has no pages.", AN)
            Return
        End If

        If pageCount = 1 Then
            ShowCustomMessageBox("The PDF has only one page and cannot be split.", AN)
            Return
        End If

        ' Show progress bar for text extraction
        ProgressBarModule.GlobalProgressValue = 0
        ProgressBarModule.GlobalProgressMax = pageCount
        ProgressBarModule.GlobalProgressLabel = "Extracting text from pages..."
        ProgressBarModule.CancelOperation = False
        ProgressBarModule.ShowProgressBarInSeparateThread(AN & " Split PDF by Exhibits", "Reading PDF pages...")

        Dim pageTexts As New Dictionary(Of Integer, String)()
        Dim ocrWasUsed As Boolean = False

        Try
            ' Extract text using PdfPig page by page
            Using pdfDoc As UglyToad.PdfPig.PdfDocument = UglyToad.PdfPig.PdfDocument.Open(selectedPath)
                For pageIdx As Integer = 1 To pdfDoc.NumberOfPages
                    If ProgressBarModule.CancelOperation Then Exit For

                    ProgressBarModule.GlobalProgressValue = pageIdx
                    ProgressBarModule.GlobalProgressLabel = $"Extracting text from page {pageIdx} of {pdfDoc.NumberOfPages}..."

                    Dim pageText As String = String.Empty

                    Try
                        Dim page = pdfDoc.GetPage(pageIdx)
                        pageText = String.Join(" ", page.GetWords().Select(Function(w) w.Text))
                    Catch
                        ' Page text extraction failed
                    End Try

                    pageTexts(pageIdx) = If(pageText, String.Empty)
                Next
            End Using

            If ProgressBarModule.CancelOperation Then Return
            If doOcr Then
                Dim candidates = pageTexts.Keys.Where(Function(number) pageTexts(number).Trim().Length < 50).OrderBy(Function(number) number).ToList()
                If candidates.Count > 0 Then
                    ProgressBarModule.CancelOperation = True
                    Dim native = System.Linq.Enumerable.Range(1, pageCount).Select(Function(number) pageTexts(number)).ToList()
                    Dim recovered = Await SharedMethods.ReadSelectedPdfPagesAsync(selectedPath, native, candidates, _context, System.Threading.CancellationToken.None)
                    For Each observation In recovered.ExtractionWarnings
                        System.Diagnostics.Debug.WriteLine("Split PDF: " & observation)
                    Next
                    For Each covered In recovered.OcrProcessedRanges
                        Dim number = covered.StartPage
                        If recovered.PageTexts.Count = pageCount AndAlso recovered.PageTexts(number - 1).Trim().Length > pageTexts(number).Trim().Length Then
                            pageTexts(number) = recovered.PageTexts(number - 1)
                            ocrWasUsed = True
                        End If
                    Next
                End If
            End If
        Catch ex As System.OperationCanceledException
            ProgressBarModule.CancelOperation = True
            Return
        Catch ex As System.Exception
            ProgressBarModule.CancelOperation = True
            ShowCustomMessageBox($"Failed to extract text from PDF: {ex.Message}", AN)
            Return
        End Try

        ' Close extraction progress
        ProgressBarModule.CancelOperation = True

        If pageTexts.Count = 0 Then
            ShowCustomMessageBox("No text could be extracted from the PDF.", AN)
            Return
        End If

        ' ─────────────────────────────────────────────────────────────────
        ' STEP 2: Send page texts to LLM for split analysis
        ' ─────────────────────────────────────────────────────────────────

        ' Build the page-by-page content for the LLM
        Dim pageContentSb As New System.Text.StringBuilder()

        ' Dynamically scale per-page character budget to stay within token limits
        ' Target: ~200K chars total (~50K tokens) to leave room for system prompt + response
        Const MaxTotalChars As Integer = 200000
        Dim charsPerPage As Integer = Math.Max(300, MaxTotalChars \ Math.Max(1, pageTexts.Count))
        ' Cap at 2250 so small documents still get the full truncation treatment
        charsPerPage = Math.Min(charsPerPage, 2250)
        ' Reserve 250 chars for the tail portion; the rest goes to the head
        Dim tailChars As Integer = Math.Min(250, charsPerPage \ 4)
        Dim headChars As Integer = charsPerPage - tailChars

        For Each kvp In pageTexts.OrderBy(Function(k) k.Key)
            Dim truncatedText As String = kvp.Value
            ' Truncate pages that exceed the per-page budget, keeping head + tail
            If truncatedText.Length > charsPerPage Then
                truncatedText = truncatedText.Substring(0, headChars) & " [...] " & truncatedText.Substring(truncatedText.Length - tailChars)
            End If
            pageContentSb.AppendLine($"--- PAGE {kvp.Key} ---")
            pageContentSb.AppendLine(If(String.IsNullOrWhiteSpace(truncatedText), "[No text extracted from this page]", truncatedText))
            pageContentSb.AppendLine()
        Next

        Dim systemPrompt As String = SP_SplitPDF

        Dim userPrompt As String = $"The PDF has {pageCount} pages. Here is the text content page by page:" & vbCrLf & vbCrLf & pageContentSb.ToString()

        ' ── Try to use a dedicated SplitPDF model (if configured in alternate models INI) ──
        Dim backupConfig As ModelConfig = Nothing
        Dim useSplitPdfModel As Boolean = False
        Dim useSecondApi As Boolean = False
        Dim timeout As Long = 0

        Try
            If Not String.IsNullOrWhiteSpace(INI_AlternateModelPath) Then
                useSplitPdfModel = GetSpecialTaskModel(_context, INI_AlternateModelPath, "SplitPDF")
            End If
        Catch
        End Try

        If useSplitPdfModel Then
            backupConfig = GetCurrentConfig(_context)
            useSecondApi = True
            timeout = If(_context.INI_Timeout_2 > 0, _context.INI_Timeout_2, _context.INI_Timeout)
        Else
            useSecondApi = False
            timeout = _context.INI_Timeout
        End If

        Dim llmResponse As String = String.Empty
        Try
            llmResponse = Await SharedMethods.LLM(
                _context,
                InterpolateAtRuntime(systemPrompt),
                userPrompt,
                "",
                "",
                timeout,
                useSecondApi,
                False)
        Catch ex As System.Exception
            ShowCustomMessageBox($"Failed to analyze PDF structure: {ex.Message}", AN)
            Return
        Finally
            If useSplitPdfModel AndAlso backupConfig IsNot Nothing Then
                RestoreDefaults(_context, backupConfig)
            End If
        End Try

        ' ─────────────────────────────────────────────────────────────────
        ' STEP 3: Parse LLM response into split segments
        ' ─────────────────────────────────────────────────────────────────
        Dim segments As New List(Of SplitSegment)()

        Try
            ' Clean response: strip code fences if present
            Dim cleanedResponse As String = llmResponse.Trim()
            If cleanedResponse.StartsWith("```") Then
                Dim firstNewline As Integer = cleanedResponse.IndexOf(vbLf)
                If firstNewline >= 0 Then
                    cleanedResponse = cleanedResponse.Substring(firstNewline + 1)
                End If
                If cleanedResponse.EndsWith("```") Then
                    cleanedResponse = cleanedResponse.Substring(0, cleanedResponse.Length - 3).Trim()
                End If
            End If

            Dim jsonArray As Newtonsoft.Json.Linq.JArray = Newtonsoft.Json.Linq.JArray.Parse(cleanedResponse)

            For Each item As Newtonsoft.Json.Linq.JObject In jsonArray
                Dim seg As New SplitSegment()
                seg.StartPage = CInt(item("start_page"))
                seg.EndPage = CInt(item("end_page"))
                seg.Name = CStr(If(item("name"), "Unnamed"))
                segments.Add(seg)
            Next
        Catch ex As System.Exception
            ShowCustomMessageBox($"Failed to parse the AI response as valid JSON: {ex.Message}" & vbCrLf & vbCrLf &
                                 "Raw response:" & vbCrLf & llmResponse, AN)
            Return
        End Try

        If segments.Count = 0 Then
            ShowCustomMessageBox("The AI returned no segments. Unable to split the PDF.", AN)
            Return
        End If

        ' Validate segments
        For Each seg In segments
            If seg.StartPage < 1 OrElse seg.EndPage > pageCount OrElse seg.StartPage > seg.EndPage Then
                ShowCustomMessageBox($"Invalid page range detected: pages {seg.StartPage}-{seg.EndPage} for '{seg.Name}'. Total pages: {pageCount}.", AN)
                Return
            End If
        Next

        ' Sort by start page
        segments.Sort(Function(a, b) a.StartPage.CompareTo(b.StartPage))

        If segments.Count = 1 Then
            ShowCustomMessageBox("The AI determined this PDF is a single coherent document and cannot be meaningfully split." & vbCrLf & vbCrLf &
                                 $"Document: {segments(0).Name} (pages {segments(0).StartPage}-{segments(0).EndPage})", AN)
            Return
        End If

        ' Show proposed split to user for confirmation
        Dim previewSb As New System.Text.StringBuilder()
        previewSb.AppendLine($"The AI proposes splitting this {pageCount}-page PDF into {segments.Count} parts:")
        previewSb.AppendLine()
        For i As Integer = 0 To segments.Count - 1
            Dim seg = segments(i)
            Dim pageInfo As String = If(seg.StartPage = seg.EndPage, $"page {seg.StartPage}", $"pages {seg.StartPage}-{seg.EndPage}")
            previewSb.AppendLine($"  {(i + 1):D2}. {seg.Name} ({pageInfo})")
        Next
        previewSb.AppendLine()
        previewSb.AppendLine("Do you want to proceed with this split?")

        Dim confirmChoice As Integer = ShowCustomYesNoBox(
            previewSb.ToString(),
            "Yes, split PDF",
            "No, cancel",
            AN & " Split PDF by Exhibits")
        If confirmChoice <> 1 Then
            Return
        End If

        ' ─────────────────────────────────────────────────────────────────
        ' STEP 4: Split the PDF using PdfSharp
        ' ─────────────────────────────────────────────────────────────────
        Dim pdfDir As String = IO.Path.GetDirectoryName(selectedPath)
        Dim pdfBaseName As String = IO.Path.GetFileNameWithoutExtension(selectedPath)
        Dim outputDir As String = IO.Path.Combine(pdfDir, SplitFileName(pdfBaseName) & "_split")

        ' Ensure unique output directory
        If IO.Directory.Exists(outputDir) Then
            Dim counter As Integer = 1
            While IO.Directory.Exists(outputDir & $"_{counter}")
                counter += 1
            End While
            outputDir = outputDir & $"_{counter}"
        End If

        Try
            IO.Directory.CreateDirectory(outputDir)
        Catch ex As System.Exception
            ShowCustomMessageBox($"Failed to create output directory: {ex.Message}", AN)
            Return
        End Try

        ' Show progress bar for splitting
        ProgressBarModule.GlobalProgressValue = 0
        ProgressBarModule.GlobalProgressMax = segments.Count
        ProgressBarModule.GlobalProgressLabel = "Splitting PDF..."
        ProgressBarModule.CancelOperation = False
        ProgressBarModule.ShowProgressBarInSeparateThread(AN & " Split PDF by Exhibits", "Splitting PDF into exhibits...")

        Dim successCount As Integer = 0
        Dim failedSegments As New List(Of String)()

        Try
            ' Load the source PDF once with PdfSharp
            Using srcDoc As PdfSharp.Pdf.PdfDocument = PdfSharp.Pdf.IO.PdfReader.Open(selectedPath, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import)

                For i As Integer = 0 To segments.Count - 1
                    If ProgressBarModule.CancelOperation Then Exit For

                    Dim seg = segments(i)
                    ProgressBarModule.GlobalProgressValue = i + 1
                    ProgressBarModule.GlobalProgressLabel = $"Creating exhibit {i + 1} of {segments.Count}: {seg.Name}..."

                    Try
                        ' Build filename based on whether descriptions are wanted
                        Dim outputFileName As String
                        If useDescription Then
                            Dim sanitizedName As String = SplitFileName(seg.Name)
                            outputFileName = $"{(i + 1):D2} - {sanitizedName}.pdf"
                        Else
                            outputFileName = $"{(i + 1):D2}.pdf"
                        End If
                        Dim outputPath As String = IO.Path.Combine(outputDir, outputFileName)

                        ' Create a new document with just the pages for this segment
                        Using outDoc As New PdfSharp.Pdf.PdfDocument()
                            For pageNum As Integer = seg.StartPage To seg.EndPage
                                ' PdfSharp uses 0-based indexing
                                Dim srcPage As PdfSharp.Pdf.PdfPage = srcDoc.Pages(pageNum - 1)
                                outDoc.AddPage(srcPage)
                            Next

                            outDoc.Save(outputPath)
                        End Using

                        successCount += 1

                    Catch ex As System.Exception
                        failedSegments.Add($"{seg.Name}: {ex.Message}")
                    End Try
                Next
            End Using

        Catch ex As System.Exception
            ProgressBarModule.CancelOperation = True
            ShowCustomMessageBox($"Failed to split PDF: {ex.Message}", AN)
            Return
        Finally
            ProgressBarModule.CancelOperation = True
        End Try

        ' ─────────────────────────────────────────────────────────────────
        ' STEP 5: Show summary
        ' ─────────────────────────────────────────────────────────────────
        Dim summary As New System.Text.StringBuilder()
        summary.AppendLine($"Successfully created {successCount} exhibit file(s).")
        summary.AppendLine($"Output directory: {outputDir}")

        If ocrWasUsed Then
            summary.AppendLine("OCR was used for some pages with little or no text.")
        End If

        If failedSegments.Count > 0 Then
            summary.AppendLine()
            summary.AppendLine($"Failed: {failedSegments.Count} segment(s)")
            For Each f In failedSegments
                summary.AppendLine($"  • {f}")
            Next
        End If

        ' Ask if user wants to open the output directory
        Dim openChoice As Integer = ShowCustomYesNoBox(
            summary.ToString() & vbCrLf & vbCrLf & "Do you want to open the output directory?",
            "Yes, open directory",
            "No",
            AN & " Split PDF by Exhibits")

        If openChoice = 1 Then
            Try
                System.Diagnostics.Process.Start(New System.Diagnostics.ProcessStartInfo(outputDir) With {.UseShellExecute = True})
            Catch ex As System.Exception
                ShowCustomMessageBox($"Could not open directory: {ex.Message}", AN)
            End Try
        End If
    End Sub
End Class
