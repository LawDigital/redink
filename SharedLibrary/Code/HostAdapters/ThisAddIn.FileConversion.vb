' Part of "Red Ink for Word / Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.FileConversion.vb
' Purpose:
'   Provides the file conversion and text export commands linked into Word and Excel.
'
' Architecture:
'   Coordinates input selection, OCR and translation options, progress and publication with the
'   shared conversion services. Per-run PDF OCR policies govern both single files and folders.
'   Windows OCR and mixed-engine PDFs use plain-text output. One minimizable progress window
'   covers a batch. Full reruns require a verified OCR result for every physical source page.
'   A single run report records the inventory, progress, outcomes and technical details.
' =============================================================================

' Shared host adapter source: both VSTO projects compile this linked partial class.
' Retains the complete file conversion, PDF rasterization, preparation and indexing workflow.
Option Explicit On
Option Strict On
Option Infer On

Imports System.IO
Imports System.Linq
Imports SharedLibrary.SharedLibrary
Imports SharedLibrary.SharedLibrary.SharedMethods
Imports Slib = SharedLibrary.SharedLibrary.SharedMethods

Partial Public Class ThisAddIn
    Private Const ConversionOutputFolder As System.String = "extracted_text"

    Private Const Add_OcrMarkdownInstruction As String =
            "Provide the output as Markdown. " &
            "Use Markdown formatting where it helps preserve the original structure, including headings, lists, tables and other tabular content. " &
            "Return only the Markdown content and no surrounding code fences."

    ''' <summary>
    ''' Converts a PDF to an image-only PDF by rasterizing each page via the Windows 10+
    ''' built-in PDF renderer (Windows.Data.Pdf). This API is maintained by Microsoft via
    ''' Windows Update, handles all modern PDF features (transparency groups, layered image
    ''' XObjects, form XObjects, compositing modes), and requires no third-party native DLLs.
    ''' Falls back to PdfiumViewer if the Windows API is unavailable.
    ''' </summary>
    ''' <param name="inputPath">Input PDF file path</param>
    ''' <param name="outputPath">Output PDF file path</param>
    ''' <param name="dpi">Rasterization DPI (default 200 for balance of size/quality)</param>
    Private Shared Function FlattenPdfToImageOnly(inputPath As String, outputPath As String, Optional dpi As Integer = 200, Optional token As System.Threading.CancellationToken = Nothing,
                                                   Optional renderDetails As System.Action(Of System.String) = Nothing) As System.Int32

        Dim dbg As System.Action(Of String) = Sub(msg) System.Diagnostics.Debug.WriteLine($"[FlattenPDF] {msg}")
        dbg($"=== FlattenPdfToImageOnly START === dpi={dpi}")
        dbg($"Input:  {inputPath}")
        dbg($"Output: {outputPath}")

        Dim renderedPages As System.Int32

#If HAS_WINRT Then
        If System.Environment.OSVersion.Version.Major >= 10 Then
            Try
                renderedPages = FlattenPdfViaWindowsApi(inputPath, outputPath, dpi, token)
                If renderDetails IsNot Nothing Then renderDetails("Renderer: Windows.Data.Pdf.")
                dbg("Rendered via Windows.Data.Pdf — all visual elements preserved")
            Catch ex As System.OperationCanceledException
                Throw
            Catch ex As System.Exception
                If renderDetails IsNot Nothing Then renderDetails("Windows.Data.Pdf failed: " & ex.Message)
                dbg($"Windows.Data.Pdf failed: {ex.Message} — falling back to PdfiumViewer")
            End Try
        Else
            dbg($"OS version {System.Environment.OSVersion.Version} — Windows.Data.Pdf not available, using PdfiumViewer")
        End If
#End If

        If renderedPages = 0 Then
            dbg("WARNING: PdfiumViewer fallback may not preserve layered image objects with transparency")
            If renderDetails IsNot Nothing Then renderDetails("Renderer: PDFium. Layered transparency can render differently.")
            renderedPages = FlattenPdfToImageOnlyViaPdfium(inputPath, outputPath, dpi, token:=token)
        End If

        dbg("=== FlattenPdfToImageOnly END ===")
        Return renderedPages
    End Function

    Private Shared Function FlattenPdfViaWindowsApi(inputPath As String, outputPath As String, dpi As Integer, token As System.Threading.CancellationToken) As System.Int32
#If Not HAS_WINRT Then
        Throw New System.PlatformNotSupportedException("Windows.Data.Pdf is not available (SDK not installed at build time).")
#Else
        Dim dbg As System.Action(Of String) = Sub(msg) System.Diagnostics.Debug.WriteLine($"[FlattenPDF-WinPdf] {msg}")

        Dim renderException As System.Exception = Nothing
        Dim renderedPages As System.Int32

        Dim staThread As New System.Threading.Thread(
            Sub()
                Try
                    renderedPages = FlattenPdfViaWindowsApiCore(inputPath, outputPath, dpi, dbg, token)
                Catch ex As System.Exception
                    renderException = ex
                End Try
            End Sub)

        staThread.SetApartmentState(System.Threading.ApartmentState.STA)
        staThread.IsBackground = True
        staThread.Start()

        If Not staThread.Join(System.TimeSpan.FromMinutes(5)) Then
            Try : staThread.Abort() : Catch : End Try
            Throw New System.TimeoutException("Windows.Data.Pdf rendering timed out after 5 minutes.")
        End If

        If renderException IsNot Nothing Then
            Throw renderException
        End If
        Return renderedPages
#End If
    End Function

    Private Shared Function FlattenPdfViaWindowsApiCore(inputPath As String, outputPath As String,
                                                    dpi As Integer,
                                                    dbg As System.Action(Of String), token As System.Threading.CancellationToken) As System.Int32
#If Not HAS_WINRT Then
        Throw New System.PlatformNotSupportedException("Windows.Data.Pdf is not available (SDK not installed at build time).")
#Else
        ' Open the PDF via Windows.Data.Pdf
        Dim storageFile As Windows.Storage.StorageFile =
            Windows.Storage.StorageFile.GetFileFromPathAsync(inputPath).GetAwaiter().GetResult()

        Dim winPdf As Windows.Data.Pdf.PdfDocument =
            Windows.Data.Pdf.PdfDocument.LoadFromFileAsync(storageFile).GetAwaiter().GetResult()

        dbg($"Opened via Windows.Data.Pdf — {winPdf.PageCount} page(s)")

        If winPdf.PageCount = 0 Then Throw New System.IO.InvalidDataException("The PDF contains no pages.")
        Dim outDoc As New PdfSharp.Pdf.PdfDocument()

        ' Copy metadata from source
        Try
            Using srcDoc As PdfSharp.Pdf.PdfDocument = PdfSharp.Pdf.IO.PdfReader.Open(inputPath, PdfSharp.Pdf.IO.PdfDocumentOpenMode.InformationOnly)
                CopyPdfMetadata(srcDoc, outDoc)
            End Using
        Catch
        End Try

        ' Scale factor: Windows.Data.Pdf renders at 96 DPI by default.
        Dim scaleFactor As Double = dpi / 96.0

        For pageIndex As UInteger = 0 To CUInt(winPdf.PageCount - 1)
            token.ThrowIfCancellationRequested()
            Dim page As Windows.Data.Pdf.PdfPage = winPdf.GetPage(pageIndex)

            Dim pageWidthPt As Double = page.Size.Width * 72.0 / 96.0
            Dim pageHeightPt As Double = page.Size.Height * 72.0 / 96.0

            Dim renderWidthPx As UInteger = CUInt(System.Math.Round(page.Size.Width * scaleFactor))
            Dim renderHeightPx As UInteger = CUInt(System.Math.Round(page.Size.Height * scaleFactor))

            dbg($"Page {pageIndex + 1}: {pageWidthPt:F0}x{pageHeightPt:F0} pts, render {renderWidthPx}x{renderHeightPx} px")

            Using renderStream As New Windows.Storage.Streams.InMemoryRandomAccessStream()
                Dim renderOptions As New Windows.Data.Pdf.PdfPageRenderOptions()
                renderOptions.DestinationWidth = renderWidthPx
                renderOptions.DestinationHeight = renderHeightPx
                renderOptions.BitmapEncoderId = Windows.Graphics.Imaging.BitmapEncoder.PngEncoderId

                page.RenderToStreamAsync(renderStream, renderOptions).GetAwaiter().GetResult()

                renderStream.Seek(0)
                Dim netStream As System.IO.Stream = System.IO.WindowsRuntimeStreamExtensions.AsStreamForRead(renderStream)

                Using ms As New System.IO.MemoryStream()
                    netStream.CopyTo(ms)
                    ms.Position = 0

                    Using bmp As New System.Drawing.Bitmap(ms)
                        Using jpegMs As New System.IO.MemoryStream()
                            Dim jpegEncoder As System.Drawing.Imaging.ImageCodecInfo = GetJpegEncoder()
                            If jpegEncoder IsNot Nothing Then
                                Dim encoderParams As New System.Drawing.Imaging.EncoderParameters(1)
                                encoderParams.Param(0) = New System.Drawing.Imaging.EncoderParameter(
                                    System.Drawing.Imaging.Encoder.Quality, 85L)
                                bmp.Save(jpegMs, jpegEncoder, encoderParams)
                            Else
                                bmp.Save(jpegMs, System.Drawing.Imaging.ImageFormat.Png)
                            End If

                            jpegMs.Position = 0

                            Dim outPage As PdfSharp.Pdf.PdfPage = outDoc.AddPage()
                            outPage.Width = PdfSharp.Drawing.XUnit.FromPoint(pageWidthPt)
                            outPage.Height = PdfSharp.Drawing.XUnit.FromPoint(pageHeightPt)

                            Using xgfx As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(outPage)
                                Using ximg As PdfSharp.Drawing.XImage = PdfSharp.Drawing.XImage.FromStream(jpegMs)
                                    xgfx.DrawImage(ximg, 0, 0, outPage.Width.Point, outPage.Height.Point)
                                End Using
                            End Using
                        End Using
                    End Using
                End Using
            End Using

            page.Dispose()
        Next

        outDoc.Save(outputPath)
        outDoc.Close()

        dbg($"Output saved: {New System.IO.FileInfo(outputPath).Length:N0} bytes")
        Return CInt(winPdf.PageCount)
#End If
    End Function


    ''' <summary>
    ''' Rasterizes a PDF to an image-only PDF via PdfiumViewer.
    ''' Used as fallback if Windows.Data.Pdf is unavailable (pre-Windows 10).
    ''' </summary>
    Private Shared Function FlattenPdfToImageOnlyViaPdfium(inputPath As String, outputPath As String,
                                                      Optional dpi As Integer = 200,
                                                      Optional metadataSourcePath As String = Nothing,
                                                      Optional token As System.Threading.CancellationToken = Nothing) As System.Int32

        EnsureConversionPdfiumLoaded()

        Using pdf As PdfiumViewer.PdfDocument = PdfiumViewer.PdfDocument.Load(inputPath)
            Dim outDoc As New PdfSharp.Pdf.PdfDocument()

            Dim metaPath As String = If(String.IsNullOrEmpty(metadataSourcePath), inputPath, metadataSourcePath)
            Try
                Using srcDoc As PdfSharp.Pdf.PdfDocument = PdfSharp.Pdf.IO.PdfReader.Open(metaPath, PdfSharp.Pdf.IO.PdfDocumentOpenMode.InformationOnly)
                    CopyPdfMetadata(srcDoc, outDoc)
                End Using
            Catch
            End Try

            For pageIndex As Integer = 0 To pdf.PageCount - 1
                token.ThrowIfCancellationRequested()
                Dim sizePt As System.Drawing.SizeF = pdf.PageSizes(pageIndex)
                Dim widthPx As Integer = CInt(System.Math.Round(sizePt.Width / 72.0 * dpi))
                Dim heightPx As Integer = CInt(System.Math.Round(sizePt.Height / 72.0 * dpi))

                Dim renderFlags As PdfiumViewer.PdfRenderFlags =
                    PdfiumViewer.PdfRenderFlags.Annotations Or
                    PdfiumViewer.PdfRenderFlags.LcdText Or
                    PdfiumViewer.PdfRenderFlags.ForPrinting

                Using rendered As System.Drawing.Image = pdf.Render(pageIndex, widthPx, heightPx, dpi, dpi, renderFlags)
                    Dim outPage As PdfSharp.Pdf.PdfPage = outDoc.AddPage()
                    outPage.Width = PdfSharp.Drawing.XUnit.FromPoint(sizePt.Width)
                    outPage.Height = PdfSharp.Drawing.XUnit.FromPoint(sizePt.Height)

                    Using ms As New System.IO.MemoryStream()
                        Dim jpegEncoder As System.Drawing.Imaging.ImageCodecInfo = GetJpegEncoder()
                        If jpegEncoder IsNot Nothing Then
                            Dim encoderParams As New System.Drawing.Imaging.EncoderParameters(1)
                            encoderParams.Param(0) = New System.Drawing.Imaging.EncoderParameter(
                                System.Drawing.Imaging.Encoder.Quality, 85L)
                            rendered.Save(ms, jpegEncoder, encoderParams)
                        Else
                            rendered.Save(ms, System.Drawing.Imaging.ImageFormat.Png)
                        End If

                        ms.Position = 0
                        Using xgfx As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(outPage)
                            Using ximg As PdfSharp.Drawing.XImage = PdfSharp.Drawing.XImage.FromStream(ms)
                                xgfx.DrawImage(ximg, 0, 0, outPage.Width.Point, outPage.Height.Point)
                            End Using
                        End Using
                    End Using
                End Using
            Next

            outDoc.Save(outputPath)
            outDoc.Close()
            Return pdf.PageCount
        End Using
    End Function



    ''' <summary>
    ''' Gets the JPEG image encoder for file size optimization.
    ''' </summary>
    Private Shared Function GetJpegEncoder() As System.Drawing.Imaging.ImageCodecInfo
        Dim codecs As System.Drawing.Imaging.ImageCodecInfo() = System.Drawing.Imaging.ImageCodecInfo.GetImageEncoders()
        For Each codec In codecs
            If codec.MimeType = "image/jpeg" Then
                Return codec
            End If
        Next
        Return Nothing
    End Function

    ''' <summary>
    ''' Copies PDF metadata from source to destination document.
    ''' </summary>
    ''' <summary>
    ''' Copies PDF metadata from source to destination document.
    ''' Handles DateTimeKind conversion to avoid DateTimeInvalidLocalFormat exceptions.
    ''' </summary>
    Private Shared Sub CopyPdfMetadata(src As PdfSharp.Pdf.PdfDocument, dest As PdfSharp.Pdf.PdfDocument)
        If src Is Nothing OrElse dest Is Nothing Then Return

        Try
            dest.Info.Title = src.Info.Title
            dest.Info.Author = src.Info.Author
            dest.Info.Subject = src.Info.Subject
            dest.Info.Keywords = src.Info.Keywords
            dest.Info.Creator = src.Info.Creator

            ' Handle CreationDate - convert UTC to Local to avoid DateTimeInvalidLocalFormat MDA
            If src.Info.CreationDate <> Date.MinValue Then
                Dim creationDate As System.DateTime = src.Info.CreationDate
                If creationDate.Kind = System.DateTimeKind.Utc Then
                    creationDate = System.DateTime.SpecifyKind(creationDate.ToLocalTime(), System.DateTimeKind.Local)
                ElseIf creationDate.Kind = System.DateTimeKind.Unspecified Then
                    creationDate = System.DateTime.SpecifyKind(creationDate, System.DateTimeKind.Local)
                End If
                dest.Info.CreationDate = creationDate
            End If

            ' Handle ModificationDate - convert UTC to Local to avoid DateTimeInvalidLocalFormat MDA
            If src.Info.ModificationDate <> Date.MinValue Then
                Dim modificationDate As System.DateTime = src.Info.ModificationDate
                If modificationDate.Kind = System.DateTimeKind.Utc Then
                    modificationDate = System.DateTime.SpecifyKind(modificationDate.ToLocalTime(), System.DateTimeKind.Local)
                ElseIf modificationDate.Kind = System.DateTimeKind.Unspecified Then
                    modificationDate = System.DateTime.SpecifyKind(modificationDate, System.DateTimeKind.Local)
                End If
                dest.Info.ModificationDate = modificationDate
            End If
        Catch
            ' Ignore metadata copy errors
        End Try
    End Sub



    ''' <summary>
    ''' Prompts the user for a file or directory, reads content using GetFileContent(),
    ''' and saves the extracted text as a .txt file at the same location (or optionally in a subdirectory).
    ''' Shows a progress bar and allows cancellation. If 2+ PDF files are present and OCR is available,
    ''' prompts user once for OCR preference. Optionally flattens PDFs to image-only before OCR
    ''' to ensure all visual elements (layered images, transparency groups) are captured.
    ''' </summary>
    Public Async Sub ExportFileContentToText()
        Dim selectedPath As String = ""

        ' Show DragDropForm for file or directory selection
        Globals.ThisAddIn.DragDropFormLabel = "Select a file or folder to convert to text"

        Try
            Using frm As New DragDropForm(DragDropMode.FileOrDirectory)
                Dim __safeDialogOwner1936 As System.Windows.Forms.IWin32Window = SharedLibrary.SharedLibrary.SharedMethods.ResolveSameThreadDialogOwner()
                If If(__safeDialogOwner1936 IsNot Nothing, frm.ShowDialog(__safeDialogOwner1936), frm.ShowDialog()) = System.Windows.Forms.DialogResult.OK Then
                    selectedPath = frm.SelectedFilePath
                End If
            End Using
        Finally
            Globals.ThisAddIn.DragDropFormLabel = ""
        End Try

        If String.IsNullOrWhiteSpace(selectedPath) Then
            Return
        End If

        ' Determine if it's a file or directory
        Dim isDirectory As Boolean = IO.Directory.Exists(selectedPath)
        Dim isFile As Boolean = IO.File.Exists(selectedPath)

        If Not isFile AndAlso Not isDirectory Then
            ShowCustomMessageBox("The selected path does not exist.")
            Return
        End If

        ' Build supported extensions list aligned with GetFileContentEx
        Dim supportedExtensionsList As New System.Collections.Generic.List(Of String)({
            ".txt", ".rtf", ".docx", ".pdf", ".xlsx", ".pptx", ".ini", ".csv", ".log",
            ".json", ".xml", ".html", ".htm", ".md", ".yaml", ".yml",
            ".vb", ".cs", ".js", ".ts", ".py", ".java", ".cpp", ".c", ".h", ".sql",
            ".eml", ".msg",
            ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tiff", ".tif", ".webp", ".svg",
            ".mp3", ".wav", ".ogg", ".flac", ".m4a", ".aac", ".wma", ".opus", ".webm",
            ".mp4", ".avi", ".mkv", ".mov", ".wmv"
        })

        ' Conditionally include .doc (legacy Word format — may execute macros via COM)
        If INI_AllowLegacyDocFiles Then
            supportedExtensionsList.Add(".doc")
        End If

        ' Filter out binary/media types the current model can't handle
        Dim supportedExtensions As String() = supportedExtensionsList.
            Where(Function(ext) Not IsBinaryMediaExtension(ext) OrElse IsModelCapableForExtension(_context, ext)).
            ToArray()

        ' Collect files to process
        Dim filesToProcess As New System.Collections.Generic.List(Of String)()
        Dim unsupportedFiles As New System.Collections.Generic.List(Of String)()
        Dim legacyDocFilesSkipped As New System.Collections.Generic.List(Of String)()

        Dim sourceRoot = If(isDirectory, selectedPath, System.IO.Path.GetDirectoryName(selectedPath))
        If isFile Then
            Dim ext As String = IO.Path.GetExtension(selectedPath).ToLowerInvariant()
            If supportedExtensions.Contains(ext) Then
                filesToProcess.Add(selectedPath)
            ElseIf ext = ".doc" AndAlso Not INI_AllowLegacyDocFiles Then
                legacyDocFilesSkipped.Add(selectedPath)
            Else
                unsupportedFiles.Add(selectedPath)
            End If
        Else
            ' Directory - ask user about recursion
            Dim recurseChoice As Integer = ShowCustomYesNoBox(
                "Do you want to include files from subdirectories?",
                "Yes, include subdirectories",
                "No, top directory only")

            If recurseChoice = 0 Then
                Return ' User aborted
            End If

            Dim searchOption As IO.SearchOption = If(recurseChoice = 1, IO.SearchOption.AllDirectories, IO.SearchOption.TopDirectoryOnly)

            ' Collect all files
            Dim allFiles As System.String()
            Try
                allFiles = System.IO.Directory.GetFiles(selectedPath, "*.*", searchOption)
            Catch ex As System.Exception
                Dim reason = "Cannot establish the file inventory. Conversion did not start. " & ex.Message
                Try
                    Dim inventoryReport As New ConversionReport(selectedPath, filesToProcess, unsupportedFiles, legacyDocFilesSkipped, "Inventory failed.", False)
                    ShowConversionReport(inventoryReport, reason)
                Catch reportError As System.Exception
                    ShowCustomMessageBox(reason & System.Environment.NewLine & "Cannot save the report. " & reportError.Message)
                End Try
                Return
            End Try

            For Each f In allFiles
                If IsGeneratedConversionFile(f, selectedPath, supportedExtensions) Then Continue For
                Dim ext As String = IO.Path.GetExtension(f).ToLowerInvariant()
                If supportedExtensions.Contains(ext) Then
                    filesToProcess.Add(f)
                ElseIf ext = ".doc" AndAlso Not INI_AllowLegacyDocFiles Then
                    legacyDocFilesSkipped.Add(f)
                Else
                    unsupportedFiles.Add(f)
                End If
            Next

            ' Confirm if many files
            If filesToProcess.Count > 10 Then
                Dim confirmAnswer As Integer = ShowCustomYesNoBox(
                    $"The directory contains {filesToProcess.Count} supported files to process." &
                    If(unsupportedFiles.Count > 0, $" ({unsupportedFiles.Count} unsupported files will be ignored.)", "") &
                    If(legacyDocFilesSkipped.Count > 0, $" ({legacyDocFilesSkipped.Count} .doc files skipped — disabled for security.)", "") &
                    " Continue?",
                    "Yes, continue", "No, abort")
                If confirmAnswer <> 1 Then
                    Return
                End If
            End If
        End If

        If filesToProcess.Count = 0 Then
            FinishSkippedConversion(sourceRoot, unsupportedFiles, legacyDocFilesSkipped)
            Return
        End If
        Dim beside As System.String = "Beside each source file"
        Dim mirrored As System.String = "In " & ConversionOutputFolder & " (keep subfolders)"
        Dim destination As New Slib.InputParameter("Save extracts", If(filesToProcess.Count > 1, mirrored, beside), {mirrored, beside})
        Dim reuse As New Slib.InputParameter("Skip sources with an existing extract", True)
        Dim details As New Slib.InputParameter("Open separate OCR detail windows", False)
        Dim options As Slib.InputParameter() = {destination, reuse, details}
        Dim instructions = "Reuse checks the selected destination for a non-empty .txt or .md extract at least as recent as its source. Either format counts. Clear the checkbox to extract again. With Flatten enabled, the next dialog lets you choose a full PDF rerun or reuse." &
            System.Environment.NewLine & System.Environment.NewLine & "For background OCR, leave separate detail windows off. Minimize Convert to Text and restore it from the Windows taskbar whenever you want to see progress or cancel."
        If Not Slib.ShowCustomVariableInputForm(instructions, AN & " Convert to Text", options) Then Return
        Dim useSubdirectory = CStr(destination.Value) = mirrored
        If isDirectory AndAlso useSubdirectory Then
            Dim destinationPrefix = System.IO.Path.Combine(sourceRoot, ConversionOutputFolder) & System.IO.Path.DirectorySeparatorChar
            filesToProcess.RemoveAll(Function(path) path.StartsWith(destinationPrefix, System.StringComparison.OrdinalIgnoreCase))
            unsupportedFiles.RemoveAll(Function(path) path.StartsWith(destinationPrefix, System.StringComparison.OrdinalIgnoreCase))
            legacyDocFilesSkipped.RemoveAll(Function(path) path.StartsWith(destinationPrefix, System.StringComparison.OrdinalIgnoreCase))
            If filesToProcess.Count = 0 Then
                FinishSkippedConversion(sourceRoot, unsupportedFiles, legacyDocFilesSkipped)
                Return
            End If
        End If
        Dim reuseExtracts = CBool(reuse.Value)
        Dim showDetails = CBool(details.Value)

        ' Count PDF files to determine OCR behavior
        Dim pdfFiles As System.Collections.Generic.List(Of String) = filesToProcess.Where(
            Function(f) IO.Path.GetExtension(f).Equals(".pdf", System.StringComparison.OrdinalIgnoreCase)
        ).ToList()
        Dim pdfCount As Integer = pdfFiles.Count

        ' Determine OCR settings
        Dim freshPdfOcr As System.Boolean = False
        Dim doOcr As Boolean = False
        Dim conversionOcrLanguage As System.String = System.String.Empty
        Dim chooseLanguagePerPdf As System.Boolean = False
        Dim flattenBeforeOcr As Boolean = False
        Dim conversionRoute As System.Nullable(Of Slib.OcrRoute) = Nothing
        Dim windowsFromPageCount As System.Int32 = 0
        Dim canUseModelInRun As System.Boolean = False
        Dim useMarkdownOutputWhenSupported As Boolean = False
        Dim formatChosen As System.Boolean = False
        Dim ocrCleanupMode As OcrMarkdownCleanupMode = OcrMarkdownCleanupMode.None
        Dim markdownPreparation As PdfMarkdownPreparationOptions = Nothing
        Dim markdownPreparationSkippedCount As System.Int32 = 0
        Dim runNotes As New System.Text.StringBuilder()
        Dim indexMetadataWarnings As New System.Collections.Generic.List(Of System.String)()

        If pdfCount >= 2 AndAlso SharedMethods.IsOcrAvailable(_context) Then
            Dim ocrChoice As Integer = ShowCustomYesNoBox(
                $"There are {pdfCount} PDF files to process." & vbCrLf & vbCrLf &
                "Some PDFs may require OCR (optical character recognition) to extract text from scanned documents or images." & vbCrLf & vbCrLf &
                "How would you like to handle OCR for these PDF files?",
                "Enable OCR for all PDFs",
                "Skip OCR for all PDFs")

            If ocrChoice = 0 Then
                Return ' User aborted
            ElseIf ocrChoice = 1 Then
                doOcr = True
            Else
                doOcr = False
            End If
        ElseIf pdfCount = 1 AndAlso SharedMethods.IsOcrAvailable(_context) Then
            Dim ocrChoice As Integer = ShowCustomYesNoBox(
                "The PDF may require OCR to extract text from scanned content." & vbCrLf & vbCrLf &
                "Do you want to enable OCR?",
                "Yes, enable OCR",
                "No, skip OCR")
            If ocrChoice = 0 Then
                Return ' User aborted
            End If
            doOcr = (ocrChoice = 1)
        ElseIf pdfCount > 0 Then
            If ShowCustomYesNoBox("No PDF OCR engine is available. Red Ink can read the existing PDF text only. Continue?",
                                   "Use existing text only", "Cancel") <> 1 Then Return
        End If

        If doOcr AndAlso pdfCount > 0 Then
            Const configured As System.String = "Use configured OCR behaviour"
            Const hybrid As System.String = "Windows first, LLM for difficult pages"
            Const localOnly As System.String = "Windows OCR only"
            Const bySize As System.String = "LLM for short PDFs, Windows for longer PDFs"
            Const modelOnly As System.String = "LLM OCR only"
            Const choosePerPdf As System.String = "Choose for each PDF using Windows OCR"
            Dim languages = Slib.InstalledWindowsOcrLanguages()
            Dim hasWindows = languages.Count > 0
            Dim hasModel = Slib.IsLlmPdfOcrAvailable(_context)
            Dim modes As New System.Collections.Generic.List(Of System.String) From {configured}
            If hasWindows AndAlso hasModel Then modes.Add(hybrid)
            If hasWindows Then modes.Add(localOnly)
            If hasWindows AndAlso hasModel Then modes.Add(bySize)
            If hasModel Then modes.Add(modelOnly)
            Dim policy As New Slib.InputParameter("OCR for this conversion", configured, modes)
            Dim threshold As New Slib.InputParameter("Switch to Windows at (PDF pages, size mode)", "10") With {
                .ToolTipText = "Count all physical pages in each PDF. With 10, PDFs of 1 to 9 pages use the LLM and PDFs of 10 or more use Windows."}
            Dim flatten As New Slib.InputParameter("Flatten before OCR", True) With {
                .ToolTipText = "Rerender every page to bypass an unreliable text layer. Leave off to retain usable native text and OCR only suspect pages."}
            Dim fields As New System.Collections.Generic.List(Of Slib.InputParameter) From {policy}
            If hasWindows AndAlso hasModel Then fields.Add(threshold)
            fields.Add(flatten)
            Const fresh As System.String = "Flatten and OCR every PDF again"
            Const resumeChoice As System.String = "Reuse current extracts and OCR the remaining PDFs"
            Dim scope As New Slib.InputParameter("When Flatten is on", fresh, {fresh, resumeChoice}) With {
                .ToolTipText = "A full run verifies every physical page in this run. Reuse skips current extracts and lists them separately."}
            If reuseExtracts Then fields.Add(scope)
            Dim menu = WindowsOcrLanguageMenu(languages)
            Dim labels As New System.Collections.Generic.List(Of System.String)(menu.Keys)
            If pdfCount > 1 Then labels.Add(choosePerPdf)
            Dim language As New Slib.InputParameter("Language for Windows OCR", labels(0), labels)
            If hasWindows Then fields.Add(language)
            Dim settings = fields.ToArray()
            Dim prompt = "Choose once for this conversion. Windows first reads locally, including rotation retries, and sends only failed or weak pages to the LLM. The size rule uses the total pages in each PDF." &
                System.Environment.NewLine & System.Environment.NewLine & "Flatten requires an OCR result for each physical page. A full run rereads existing PDFs. Reuse mode reports skipped PDFs separately. Turning Flatten off keeps usable native text." &
                System.Environment.NewLine & System.Environment.NewLine & "Windows OCR produces plain text. Even if you select Markdown, PDFs using Windows OCR are saved as .txt, including those with LLM recovery."
            If Not hasWindows Then prompt &= System.Environment.NewLine & "Windows OCR is unavailable in this host."
            If Not hasModel Then prompt &= System.Environment.NewLine & "No PDF-capable OCR model is configured."
            Do
                If Not Slib.ShowCustomVariableInputForm(prompt, AN & " PDF OCR", settings, labelMaxWidth:=230) Then Return
                Select Case CStr(policy.Value)
                    Case configured
                        canUseModelInRun = Slib.MayUseModelPdfOcr(_context)
                    Case localOnly
                        conversionRoute = Slib.OcrRoute.Windows
                    Case modelOnly
                        conversionRoute = Slib.OcrRoute.Model
                        canUseModelInRun = True
                    Case hybrid
                        conversionRoute = Slib.OcrRoute.WindowsThenModel
                        canUseModelInRun = True
                    Case bySize
                        If Not System.Int32.TryParse(CStr(threshold.Value), windowsFromPageCount) OrElse windowsFromPageCount < 1 Then
                            windowsFromPageCount = 0
                            Slib.ShowCustomMessageBox("Enter a positive whole number for the PDF page threshold.", AN & " PDF OCR")
                            Continue Do
                        End If
                        canUseModelInRun = True
                    Case Else
                        Throw New System.InvalidOperationException("Unrecognized PDF OCR mode.")
                End Select
                Exit Do
            Loop
            flattenBeforeOcr = CBool(flatten.Value)
            freshPdfOcr = flattenBeforeOcr AndAlso (Not reuseExtracts OrElse CStr(scope.Value) = fresh)
            If hasWindows Then
                Dim choice = CStr(language.Value)
                chooseLanguagePerPdf = (choice = choosePerPdf)
                If Not chooseLanguagePerPdf Then conversionOcrLanguage = menu(choice)
            End If
        End If

        ' Per-conversion override: never mutate the user's persistent model configuration.
        Dim conversionOcrBatchPages As System.Int32 = -1
        If canUseModelInRun Then
            Dim chunkChoice As System.Int32 = ShowCustomYesNoBox(
                "OCR normally uses ChunkOCR=" & _context.INI_ChunkOCR.ToString(System.Globalization.CultureInfo.InvariantCulture) & "." & vbCrLf & vbCrLf &
                "Choose a temporary page batch size for all PDFs in this conversion? 0 means no chunking; failed batches are automatically reduced.",
                "Choose for this conversion", "Use configured ChunkOCR")
            If chunkChoice = 0 Then Return
            If chunkChoice = 1 Then
                Dim validChunkSize As System.Boolean = False
                Do
                    Dim input As System.String = ShowCustomInputBox("Pages per OCR request (0 = no chunking). Applies to all PDFs in this conversion only:", AN, True,
                        System.Math.Max(0, _context.INI_ChunkOCR).ToString(System.Globalization.CultureInfo.InvariantCulture))
                    If System.String.IsNullOrWhiteSpace(input) Then Return
                    validChunkSize = System.Int32.TryParse(input, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, conversionOcrBatchPages) AndAlso conversionOcrBatchPages >= 0
                    If Not validChunkSize Then ShowCustomMessageBox("Enter a whole number greater than or equal to zero.")
                Loop Until validChunkSize
            End If
        End If

        ' Create output subdirectory if needed
        Dim outputBaseDir As String = ""
        If useSubdirectory Then
            If isDirectory Then
                outputBaseDir = IO.Path.Combine(selectedPath, ConversionOutputFolder)
            Else
                outputBaseDir = IO.Path.Combine(IO.Path.GetDirectoryName(selectedPath), ConversionOutputFolder)
            End If

            Try
                If Not IO.Directory.Exists(outputBaseDir) Then
                    IO.Directory.CreateDirectory(outputBaseDir)
                End If
            Catch ex As System.Exception
                ShowCustomMessageBox($"Failed to create output directory: {ex.Message}")
                Return
            End Try
        End If

        ' Process files
        Dim successCount As Integer = 0
        Dim reusedCount As System.Int32 = 0
        Dim report As ConversionReport
        Try
            report = New ConversionReport(If(useSubdirectory, outputBaseDir, sourceRoot), filesToProcess, unsupportedFiles, legacyDocFilesSkipped,
                If(flattenBeforeOcr, If(freshPdfOcr, "Full rerun: flatten and OCR every PDF.", "Flatten and OCR with reuse of current extracts."), If(doOcr, "Selective OCR using the source PDF.", "PDF OCR off.")), flattenBeforeOcr)
        Catch ex As System.Exception
            ShowCustomMessageBox("Cannot start the conversion report. " & ex.Message)
            Return
        End Try
        Dim flattenedPdfCount As Integer = 0
        Dim markdownOutputCount As Integer = 0
        Dim windowsTxtCount As System.Int32 = 0
        Dim markdownPdfCount As Integer = 0
        Dim markdownDocxCount As Integer = 0
        ' Collected successfully-extracted content for the optional combine/index step.
        Dim extractedDocuments As New System.Collections.Generic.List(Of (Name As String, OutputPath As String))()
        Dim singleExtractedOutputPath As String = Nothing

        Using progress As New Slib.OcrChunkStatusDialog("Convert to Text", System.String.Empty, allowMinimize:=True),
              run As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(HostWindowLifetimeToken, progress.CancellationToken)
            Try
                Await progress.ShowAsync("Preparing conversion...", run.Token)
            Catch ex As System.OperationCanceledException
                ShowConversionReport(report, "Cancelled before the first file.")
                Return
            Catch ex As System.Exception
                ShowConversionReport(report, ex.Message)
                Return
            End Try
            progress.SetProgress(0, filesToProcess.Count)
            For i As Integer = 0 To filesToProcess.Count - 1
                If run.IsCancellationRequested OrElse report.WriteIssue.Length > 0 Then Exit For
                Dim filePath As String = filesToProcess(i)
                Dim fileName As String = System.IO.Path.GetFileName(filePath)
                progress.UpdateStatus($"File {i + 1} of {filesToProcess.Count}: {fileName}")
                progress.SetPhase("Checking destination")
                Dim entry = report.Items(filePath)
                Dim conversionDiagnostics = entry.Details
                Dim reusedThisFile As System.Boolean = False
                Try
                    ' Determine OCR and Markdown settings for this file
                    Dim fileExtension As String = IO.Path.GetExtension(filePath).ToLowerInvariant()
                    Dim isPdf As Boolean = fileExtension = ".pdf"
                    Dim isDocx As Boolean = fileExtension = ".docx"
                    Dim useOcrForThisFile As Boolean = isPdf AndAlso doOcr
                    Dim outputStem As System.String = filePath
                    If useSubdirectory Then
                        Dim relative = filePath.Substring(sourceRoot.TrimEnd(System.IO.Path.DirectorySeparatorChar).Length).TrimStart(System.IO.Path.DirectorySeparatorChar)
                        outputStem = System.IO.Path.Combine(outputBaseDir, relative)
                    End If
                    If isPdf Then
                        For Each suffix In New System.String() {".txt", ".md"}
                            If HasIncompleteExtractMarker(outputStem & suffix) Then
                                entry.Details.AppendLine("Previous run marked this extract incomplete: " & outputStem & suffix)
                            End If
                        Next
                    End If
                    Dim reuseThisSource = reuseExtracts AndAlso Not (isPdf AndAlso freshPdfOcr)
                    If reuseThisSource Then
                        Dim prior = Await System.Threading.Tasks.Task.Run(Function() FindReusableExtract(filePath, outputStem, isPdf OrElse isDocx, run.Token), run.Token)
                        If prior IsNot Nothing Then
                            entry.SetOutcome(ConversionReport.Reused, prior & " (no fresh page verification)")
                            extractedDocuments.Add((fileName, prior))
                            singleExtractedOutputPath = prior
                            reusedCount += 1
                            reusedThisFile = True
                            Continue For
                        End If
                    End If
                    Dim sourceBeforeRead As New System.IO.FileInfo(filePath)
                    Dim originalLength = sourceBeforeRead.Length
                    Dim originalWriteTime = sourceBeforeRead.LastWriteTimeUtc
                    progress.SetPhase("Reading source")
                    ' If flattening is requested for PDFs, flatten to temp file first
                    Dim effectiveFilePath As String = filePath
                    Dim tempFlattenedPath As String = Nothing

                    Dim sourcePages As System.Int32
                    Try
                        If isPdf AndAlso flattenBeforeOcr AndAlso useOcrForThisFile Then
                            progress.SetPhase("Flattening PDF before OCR")
                            tempFlattenedPath = IO.Path.Combine(IO.Path.GetTempPath(), $"{AN2}_flatten_{Guid.NewGuid():N}.pdf")
                            entry.Note = "Flattening did not finish. No new extract."
                            sourcePages = Await System.Threading.Tasks.Task.Run(Function() FlattenPdfToImageOnly(filePath, tempFlattenedPath, 200, run.Token, Sub(message) entry.Details.AppendLine(message)), run.Token)
                            If sourcePages <= 0 Then Throw New System.IO.InvalidDataException("The source renderer reported no pages.")
                            effectiveFilePath = tempFlattenedPath
                            flattenedPdfCount += 1
                            entry.Note = $"Rendered {sourcePages} pages. OCR or publication did not finish."
                            progress.SetPhase("Recognizing every PDF page")
                        End If
                        Dim fileOcrLanguage As System.String = conversionOcrLanguage
                        Dim selectedRoute As System.Nullable(Of SharedMethods.OcrRoute) = Nothing
                        Dim nativeProbe As SharedMethods.PdfReadResult = Nothing
                        If useOcrForThisFile Then
                            Dim candidateCount = sourcePages
                            Dim physicalPages = sourcePages
                            If sourcePages = 0 Then
                                nativeProbe = Await System.Threading.Tasks.Task.Run(Function() SharedMethods.ReadPdfAsTextEx(effectiveFilePath, DoOCR:=False, AskUser:=False, CancellationToken:=run.Token), run.Token)
                                candidateCount = nativeProbe.OcrCandidatePageCount
                                physicalPages = nativeProbe.PageCount.GetValueOrDefault()
                            End If
                            If candidateCount > 0 Then
                                If windowsFromPageCount > 0 Then
                                    If physicalPages <= 0 Then Throw New System.IO.InvalidDataException("Cannot determine the PDF size for OCR engine selection.")
                                    selectedRoute = If(physicalPages < windowsFromPageCount, Slib.OcrRoute.Model, Slib.OcrRoute.Windows)
                                Else
                                    selectedRoute = If(conversionRoute, Slib.ChoosePdfOcrRoute(filePath, _context, True, candidateCount))
                                End If
                                If chooseLanguagePerPdf AndAlso (selectedRoute.Value = Slib.OcrRoute.Windows OrElse selectedRoute.Value = Slib.OcrRoute.WindowsThenModel) Then
                                    Dim menu = WindowsOcrLanguageMenu(SharedMethods.InstalledWindowsOcrLanguages())
                                    Dim languageSettings As Slib.InputParameter() = {
                                        New Slib.InputParameter("Language for Windows OCR", menu.First(Function(languageOption) languageOption.Value.Length = 0).Key, menu.Keys),
                                        New Slib.InputParameter("Apply to remaining PDFs", False)}
                                    If Not ShowCustomVariableInputForm(fileName, AN & " Windows OCR", languageSettings) Then Throw New System.OperationCanceledException()
                                    fileOcrLanguage = menu(CStr(languageSettings(0).Value))
                                    If CBool(languageSettings(1).Value) Then
                                        conversionOcrLanguage = fileOcrLanguage
                                        chooseLanguagePerPdf = False
                                    End If
                                End If
                            ElseIf Not System.String.IsNullOrEmpty(nativeProbe.ErrorCode) Then
                                Throw New System.IO.InvalidDataException(nativeProbe.ErrorMessage)
                            Else
                                useOcrForThisFile = False
                            End If
                        End If
                        Dim canWriteMarkdown As System.Boolean = isDocx OrElse (isPdf AndAlso
                            (Not selectedRoute.HasValue OrElse selectedRoute.Value = SharedMethods.OcrRoute.Model))
                        If canWriteMarkdown AndAlso Not formatChosen Then
                            Dim choice = ShowCustomYesNoBox(fileName & vbCrLf & vbCrLf &
                                "Save Markdown-capable files in this conversion as Markdown? PDFs using Windows OCR, even with LLM recovery, are saved as plain text (.txt).",
                                "Use Markdown (.md)", "Use plain text (.txt)")
                            If choice = 0 Then Throw New System.OperationCanceledException()
                            useMarkdownOutputWhenSupported = (choice = 1)
                            formatChosen = True
                        End If
                        Dim useMarkdownForThisFile As System.Boolean = canWriteMarkdown AndAlso useMarkdownOutputWhenSupported
                        Dim outputExtension As System.String = If(useMarkdownForThisFile, ".md", ".txt")
                        If isPdf AndAlso useMarkdownForThisFile AndAlso markdownPreparation Is Nothing Then
                            markdownPreparation = SelectPdfMarkdownPreparationOptions(ocrCleanupMode)
                            If markdownPreparation Is Nothing Then Throw New System.OperationCanceledException()
                        End If
                        If isPdf AndAlso useMarkdownForThisFile AndAlso markdownPreparation IsNot Nothing Then
                            markdownPreparation.ShowProgressWindow = showDetails
                            markdownPreparation.SourceName = "File " & (i + 1).ToString(System.Globalization.CultureInfo.InvariantCulture) & " / " & filesToProcess.Count.ToString(System.Globalization.CultureInfo.InvariantCulture) & ": " & fileName
                        End If
                        ' Reuse the native inspection for plain text. An OCR run uses the selected engine.
                        Dim fileRead As FileReadResult
                        If sourcePages > 0 Then
                            Dim readAll As System.Func(Of System.Threading.Tasks.Task(Of FileReadResult)) = Function() Slib.ReadFlattenedPdfForConversionAsync(
                                effectiveFilePath, sourcePages, _context, selectedRoute.Value, fileOcrLanguage,
                                If(useMarkdownForThisFile, Add_OcrMarkdownInstruction, System.String.Empty), showDetails, conversionOcrBatchPages,
                                If(useMarkdownForThisFile, ocrCleanupMode, OcrMarkdownCleanupMode.None), If(useMarkdownForThisFile, markdownPreparation, Nothing), run.Token)
                            fileRead = Await System.Threading.Tasks.Task.Run(readAll, run.Token)
                        ElseIf nativeProbe IsNot Nothing AndAlso Not useOcrForThisFile AndAlso Not useMarkdownForThisFile Then
                            fileRead = New FileReadResult With {.Content = nativeProbe.Content, .ExtractionWarnings = nativeProbe.ExtractionWarnings, .PdfMayBeIncomplete = nativeProbe.OcrWasSkippedDueToHeuristics}
                        Else
                            Dim readFile As System.Func(Of System.Threading.Tasks.Task(Of FileReadResult)) = Function() GetFileContentEx(
                                effectiveFilePath,
                                Silent:=True,
                                DoOCR:=useOcrForThisFile,
                                AskUser:=False,
                                AllowOcrEngineChoice:=True,
                                selectedPdfOcrRoute:=selectedRoute, windowsOcrLanguageTag:=fileOcrLanguage,
                                OcrAdditionalInstruction:=If(useMarkdownForThisFile AndAlso useOcrForThisFile, Add_OcrMarkdownInstruction, ""),
                                ShowOCRProgress:=showDetails, CancellationToken:=run.Token,
                                ReturnMarkdown:=useMarkdownForThisFile,
                                OcrCleanupMode:=If(useMarkdownForThisFile AndAlso useOcrForThisFile, ocrCleanupMode, OcrMarkdownCleanupMode.None),
                                OcrBatchPages:=conversionOcrBatchPages,
                                MarkdownPreparation:=If(isPdf AndAlso useMarkdownForThisFile, markdownPreparation, Nothing))
                            If isPdf Then
                                fileRead = Await System.Threading.Tasks.Task.Run(readFile, run.Token)
                            Else
                                fileRead = Await readFile()
                            End If
                        End If
                        If fileRead.PdfPageCoverage.Length > 0 Then entry.Note = fileRead.PdfPageCoverage
                        If fileRead.UserCancelled Then Throw New System.OperationCanceledException()
                        ' Capture the reader details for the same source as its outcome.
                        If fileRead.ExtractionWarnings.Count > 0 OrElse Not System.String.IsNullOrWhiteSpace(fileRead.OcrCleanupReport) OrElse fileRead.MarkdownPreparationSkipped Then
                            conversionDiagnostics.AppendLine("=== " & fileName & " / OCR and Markdown ===")
                            For Each warning As System.String In fileRead.ExtractionWarnings
                                conversionDiagnostics.AppendLine(warning)
                            Next
                            If Not System.String.IsNullOrWhiteSpace(fileRead.OcrCleanupReport) Then conversionDiagnostics.AppendLine(fileRead.OcrCleanupReport)
                            If fileRead.MarkdownPreparationSkipped Then conversionDiagnostics.AppendLine("Markdown preparation skipped; original extraction retained.")
                            conversionDiagnostics.AppendLine()
                        End If
                        If fileRead.MarkdownPreparationSkipped Then
                            markdownPreparationSkippedCount += 1
                            entry.AddNotice("Markdown preparation skipped. The reader kept the original extraction.")
                        End If
                        If Not System.String.IsNullOrEmpty(fileRead.ReadError) Then
                            entry.SetOutcome(ConversionReport.Failed, entry.Note & " " & fileRead.ReadError)
                            Continue For
                        End If
                        Dim content As System.String = fileRead.Content

                        If String.IsNullOrWhiteSpace(content) Then
                            entry.SetOutcome(ConversionReport.EmptyText, entry.Note & " No new extract.")
                            Continue For
                        End If

                        If Not isPdf AndAlso content.StartsWith("Error", System.StringComparison.OrdinalIgnoreCase) AndAlso content.Length < 200 Then
                            entry.SetOutcome(ConversionReport.Failed, content)
                            Continue For
                        End If

                        run.Token.ThrowIfCancellationRequested()
                        Dim outputPath = outputStem & outputExtension
                        sourceBeforeRead.Refresh()
                        If Not sourceBeforeRead.Exists OrElse sourceBeforeRead.Length <> originalLength OrElse sourceBeforeRead.LastWriteTimeUtc <> originalWriteTime Then
                            Throw New System.IO.IOException("The source changed during conversion. Run the conversion again.")
                        End If
                        Dim existing = PublishConversionExtract(outputPath, content, isPdf AndAlso fileRead.PdfMayBeIncomplete,
                            filePath, outputStem, reuseThisSource, isPdf OrElse isDocx, run.Token, protectComplete:=sourcePages > 0 AndAlso fileRead.PdfMayBeIncomplete)
                        If existing IsNot Nothing Then
                            If sourcePages > 0 AndAlso fileRead.PdfMayBeIncomplete Then
                                entry.SetOutcome(ConversionReport.PartialText, entry.Note & " Kept previous extract: " & existing & ". Retry this PDF.")
                                Continue For
                            End If
                            entry.SetOutcome(ConversionReport.Reused, existing & " (no fresh page verification)")
                            extractedDocuments.Add((fileName, existing))
                            singleExtractedOutputPath = existing
                            reusedCount += 1
                            reusedThisFile = True
                            Continue For
                        End If
                        entry.SetOutcome(If(isPdf AndAlso fileRead.PdfMayBeIncomplete, ConversionReport.PartialText, ConversionReport.Converted),
                            (entry.Note & " Extract: " & outputPath).Trim())
                        entry.VerifiedPdf = sourcePages > 0 AndAlso Not fileRead.PdfMayBeIncomplete
                        If sourcePages > 0 AndAlso fileRead.PdfMayBeIncomplete Then
                            entry.Note &= " Saved available text only. Retry this PDF."
                            Continue For
                        End If
                        successCount += 1
                        If selectedRoute.HasValue AndAlso (selectedRoute.Value = Slib.OcrRoute.Windows OrElse selectedRoute.Value = Slib.OcrRoute.WindowsThenModel) Then windowsTxtCount += 1

                        If useMarkdownForThisFile Then
                            markdownOutputCount += 1
                            If isPdf Then
                                markdownPdfCount += 1
                            ElseIf isDocx Then
                                markdownDocxCount += 1
                            End If
                        End If

                        extractedDocuments.Add((fileName, outputPath))
                        If successCount = 1 Then
                            singleExtractedOutputPath = outputPath
                        End If
                        If Not System.String.IsNullOrEmpty(fileRead.OcrCleanupReport) Then
                            ' Keep optional raw-copy errors separate from the published extract.
                            If useMarkdownForThisFile AndAlso markdownPreparation IsNot Nothing AndAlso markdownPreparation.SaveRawCopy AndAlso
                               Not System.String.Equals(fileRead.OcrCleanupRawContent, content, System.StringComparison.Ordinal) Then
                                Dim rawPath As System.String = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(outputPath),
                                    System.IO.Path.GetFileNameWithoutExtension(outputPath) & ".unbereinigt.md")
                                Dim rawBase As System.String = System.IO.Path.GetFileNameWithoutExtension(rawPath)
                                Dim suffix As System.Int32 = 2
                                While System.IO.File.Exists(rawPath)
                                    rawPath = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(outputPath), rawBase & " (" & suffix.ToString(System.Globalization.CultureInfo.InvariantCulture) & ").md")
                                    suffix += 1
                                End While
                                System.IO.File.WriteAllText(rawPath, fileRead.OcrCleanupRawContent, New System.Text.UTF8Encoding(False))
                                conversionDiagnostics.AppendLine("Uncleaned Markdown copy saved: " & rawPath)
                            End If
                        End If

                    Finally
                        ' Clean up on success, failure and Continue For paths.
                        If tempFlattenedPath IsNot Nothing Then
                            Try
                                If System.IO.File.Exists(tempFlattenedPath) Then System.IO.File.Delete(tempFlattenedPath)
                            Catch cleanupFailure As System.Exception
                                conversionDiagnostics.AppendLine("=== " & fileName & " / temporary PDF cleanup ===")
                                conversionDiagnostics.AppendLine(cleanupFailure.ToString())
                                entry.AddNotice("Could not remove temporary working PDF. " & cleanupFailure.Message)
                            End Try
                        End If
                    End Try

                Catch ex As System.OperationCanceledException
                    entry.SetOutcome(ConversionReport.Cancelled, entry.Note & " Conversion cancelled.")
                    conversionDiagnostics.AppendLine("=== " & fileName & " / conversion cancelled ===")
                    conversionDiagnostics.AppendLine("Cancelled by the user; no partially prepared Markdown was saved.")
                    Exit For
                Catch ex As System.Exception
                    If entry.Outcome = ConversionReport.Pending Then
                        entry.SetOutcome(ConversionReport.Failed, (entry.Note & " " & ex.Message).Trim())
                    Else
                        entry.AddNotice(ex.Message)
                    End If
                    conversionDiagnostics.AppendLine("=== " & fileName & " / conversion exception ===")
                    conversionDiagnostics.AppendLine(ex.ToString())
                    conversionDiagnostics.AppendLine()
                Finally
                    report.Checkpoint(entry)
                    progress.SetProgress(i + 1, filesToProcess.Count, reusedThisFile)
                End Try
            Next
        End Using

        ' Optional: combine multiple extracted documents into a single file and/or create a
        ' semantic-search index from them.
        Dim combinedOutputPath As String = Nothing
        Dim combinedSaved As System.Boolean = False
        Dim indexOutputPath As String = Nothing

        If extractedDocuments.Count > 1 Then
            Dim combineChoice As Integer = ShowCustomYesNoBox(
                $"{extractedDocuments.Count:N0} extracts are available (including {reusedCount:N0} reused)." & vbCrLf & vbCrLf &
                "Do you want to combine them into a single file using the standard document separators? " &
                $"This is useful for feeding all documents to the AI at once or for creating a searchable index for {AN} (you can choose to create one as the next step).",
                "Yes, combine into one file",
                "No, keep separate files")

            If combineChoice = 1 Then
                Try
                    ' Combine using the canonical wrapper separator so the semantic-search generator
                    ' can align segments to document boundaries.
                    Dim combineBaseDir As String =
                        If(useSubdirectory,
                           outputBaseDir,
                           If(isDirectory, selectedPath, IO.Path.GetDirectoryName(selectedPath)))

                    Dim combineBaseName As String =
                        If(isDirectory, IO.Path.GetFileName(selectedPath.TrimEnd(IO.Path.DirectorySeparatorChar)), IO.Path.GetFileNameWithoutExtension(selectedPath))
                    If String.IsNullOrWhiteSpace(combineBaseName) Then
                        combineBaseName = "combined"
                    End If

                    combinedOutputPath = IO.Path.Combine(combineBaseDir, combineBaseName & ".combined.txt")
                    Dim temporary = System.IO.Path.Combine(combineBaseDir, "RedInk-Conversion-" & System.Guid.NewGuid().ToString("N") & ".tmp")
                    Try
                        Using writer As New System.IO.StreamWriter(temporary, False, System.Text.Encoding.UTF8)
                            For docIndex As System.Int32 = 0 To extractedDocuments.Count - 1
                                Dim document = extractedDocuments(docIndex)
                                Dim docNumber = docIndex + 1
                                If docIndex > 0 Then
                                    writer.WriteLine()
                                    writer.WriteLine()
                                End If
                                Dim safeName = document.Name.Replace("""", "'")
                                writer.WriteLine($"<document{docNumber} name=""{safeName}"">")
                                writer.WriteLine(System.IO.File.ReadAllText(document.OutputPath))
                                writer.Write($"</document{docNumber}>")
                            Next
                        End Using
                        CommitConversionFile(temporary, combinedOutputPath)
                        combinedSaved = True
                    Finally
                        System.IO.File.Delete(temporary)
                    End Try

                    ' Offer to also create a semantic-search index from the combined file.
                    Dim indexChoice As Integer = ShowCustomYesNoBox(
                        "The documents were combined into a single file." & vbCrLf & vbCrLf &
                        "Do you also want to create a semantic-search index file from it? " &
                        $"This allows {AN} to find and retrieve content from the file even if it is too large to be sent to the AI at once. 'Discuss this, Inky' and the chatbot in Word supports these index files, for example.",
                        "Yes, create an index file",
                        "No, just keep the combined file")

                    If indexChoice = 1 Then
                        indexOutputPath = Await CreateSemanticSearchIndexWithUserOptionsAsync(
                            combinedOutputPath,
                            IO.Path.Combine(combineBaseDir, combineBaseName & ".indexed.txt"),
                            "Preparing combined content ...",
                            indexMetadataWarnings).ConfigureAwait(True)
                    End If

                Catch ex As System.Exception
                    report.RunIssues.Add("Combine/index failed: " & ex.Message)
                    If Not combinedSaved Then combinedOutputPath = Nothing
                    indexOutputPath = Nothing
                End Try
            End If
        End If

        If String.IsNullOrWhiteSpace(indexOutputPath) AndAlso
           extractedDocuments.Count = 1 AndAlso
           Not String.IsNullOrWhiteSpace(singleExtractedOutputPath) Then

            Dim singleFileIndexChoice As Integer = ShowCustomYesNoBox(
                "One extract is available." & vbCrLf & vbCrLf &
                "Do you also want to create a semantic-search index file from it? " &
                $"This allows {AN} to find and retrieve content from the file even if it is too large to be sent to the AI at once. 'Discuss this, Inky' and the chatbot in Word supports these index files, for example.",
                "Yes, create an index file",
                "No, keep the extracted file only")

            If singleFileIndexChoice = 1 Then
                Try
                    indexOutputPath = Await CreateSemanticSearchIndexWithUserOptionsAsync(
                        singleExtractedOutputPath,
                        IO.Path.Combine(
                            IO.Path.GetDirectoryName(singleExtractedOutputPath),
                            IO.Path.GetFileNameWithoutExtension(singleExtractedOutputPath) & ".indexed.txt"),
                        "Preparing extracted content ...",
                        indexMetadataWarnings).ConfigureAwait(True)
                Catch ex As System.Exception
                    report.RunIssues.Add("Index creation failed: " & ex.Message)
                    indexOutputPath = Nothing
                End Try
            End If
        End If

        If combinedOutputPath IsNot Nothing Then runNotes.AppendLine("Combined file: " & combinedOutputPath)
        If indexOutputPath IsNot Nothing Then runNotes.AppendLine("Index file: " & indexOutputPath)
        If indexMetadataWarnings.Count > 0 Then
            report.RunIssues.Add($"Indexing used source-derived metadata for {indexMetadataWarnings.Count} segments. See the segment list in this report.")
            runNotes.AppendLine("Index segments with source-derived metadata:")
            For Each warning In indexMetadataWarnings
                runNotes.AppendLine(warning)
            Next
        End If
        If doOcr Then runNotes.AppendLine($"OCR enabled. PDFs rendered to images: {flattenedPdfCount}. Windows OCR TXT extracts: {windowsTxtCount}.")
        If useMarkdownOutputWhenSupported Then runNotes.AppendLine($"Markdown outputs: {markdownOutputCount} (PDF: {markdownPdfCount}, DOCX: {markdownDocxCount}). Preparation skipped: {markdownPreparationSkippedCount}.")
        ShowConversionReport(report, runNotes.ToString())
    End Sub

    Private NotInheritable Class ConversionEntry
        Public ReadOnly Source As System.String
        Public Outcome As System.String = ConversionReport.Pending
        Public Note As System.String = System.String.Empty
        Public Notice As System.String = System.String.Empty
        Public VerifiedPdf As System.Boolean
        Public ReadOnly Details As New System.Text.StringBuilder()

        Public Sub New(path As System.String)
            Source = path
        End Sub

        Public Sub SetOutcome(status As System.String, message As System.String)
            Outcome = status
            Note = message.Trim()
        End Sub

        Public Sub AddNotice(message As System.String)
            Notice = (Notice & " " & message).Trim()
        End Sub

        Public Function ResultLine() As System.String
            Return Source & If(Note.Length = 0, System.String.Empty, " | " & Note)
        End Function
    End Class

    Private NotInheritable Class ConversionReport
        Public Const Pending As System.String = "NOT PROCESSED"
        Public Const Failed As System.String = "FAILED FILES"
        Public Const EmptyText As System.String = "EMPTY CONTENT FILES"
        Public Const PartialText As System.String = "INCOMPLETE PDF RESULTS"
        Public Const Cancelled As System.String = "CANCELLED"
        Public Const Unsupported As System.String = "UNSUPPORTED FILES"
        Public Const Disabled As System.String = "LEGACY DOC DISABLED"
        Public Const Converted As System.String = "SUCCESSFULLY CONVERTED"
        Public Const Reused As System.String = "REUSED EXTRACTS"
        Private Shared ReadOnly Groups As System.String() = {Failed, EmptyText, PartialText, Cancelled, Pending, Unsupported, Disabled, Converted, Reused}
        Public ReadOnly Items As New System.Collections.Generic.Dictionary(Of System.String, ConversionEntry)(System.StringComparer.OrdinalIgnoreCase)
        Public ReadOnly ReportPath As System.String
        Public ReadyToOpen As System.Boolean
        Public ReadOnly RunIssues As New System.Collections.Generic.List(Of System.String)()
        Private ReadOnly mode As System.String
        Private ReadOnly verifyPdfs As System.Boolean
        Private ReadOnly started As System.DateTimeOffset = System.DateTimeOffset.Now
        Public WriteIssue As System.String = System.String.Empty

        Public Sub New(directory As System.String, sources As System.Collections.Generic.IEnumerable(Of System.String),
                       ignored As System.Collections.Generic.IEnumerable(Of System.String), disabledSources As System.Collections.Generic.IEnumerable(Of System.String),
                       runMode As System.String, checkPdfs As System.Boolean)
            mode = runMode
            verifyPdfs = checkPdfs
            ReportPath = System.IO.Path.Combine(directory, "RedInk-Conversion-" &
                started.ToString("yyyyMMdd-HHmmss", System.Globalization.CultureInfo.InvariantCulture) & "-" & System.Guid.NewGuid().ToString("N") & ".log")
            For Each path In sources
                Items.Add(path, New ConversionEntry(path))
            Next
            For Each path In ignored
                Items.Add(path, New ConversionEntry(path) With {.Outcome = Unsupported})
            Next
            For Each path In disabledSources
                Items.Add(path, New ConversionEntry(path) With {.Outcome = Disabled})
            Next
            Using stream As New System.IO.FileStream(ReportPath, System.IO.FileMode.CreateNew, System.IO.FileAccess.Write, System.IO.FileShare.Read),
                  writer As New System.IO.StreamWriter(stream, System.Text.Encoding.UTF8)
                writer.WriteLine("IN PROGRESS / INTERRUPTED IF THE RUN HAS STOPPED")
                writer.WriteLine(mode)
                writer.WriteLine("Inventory at start. Only a subsequent RESULT line confirms processing of a planned source.")
                For Each item In Items.Values
                    writer.WriteLine(If(item.Outcome = Pending, "PLANNED", item.Outcome) & " | " & item.Source)
                Next
            End Using
        End Sub

        Public Sub Checkpoint(item As ConversionEntry)
            Try
                Using writer As New System.IO.StreamWriter(ReportPath, True, System.Text.Encoding.UTF8)
                    writer.WriteLine("RESULT | " & item.Outcome & " | " & item.ResultLine())
                    If item.Notice.Length > 0 Then writer.WriteLine("NOTICE | " & item.Notice)
                    If item.Details.Length > 0 Then writer.Write(item.Details.ToString())
                End Using
            Catch ex As System.Exception
                WriteIssue = "Stopped conversion after a report write failed. " & ex.Message
            End Try
        End Sub

        Public Function Finish(notes As System.String) As System.String
            Dim counts = Groups.ToDictionary(Function(category) category, Function(category) Items.Values.Where(Function(item) item.Outcome = category).ToList())
            Dim summary As New System.Text.StringBuilder()
            summary.AppendLine(mode)
            summary.AppendLine("Input files: " & Items.Count.ToString())
            If counts(Pending).Count > 0 OrElse counts(Cancelled).Count > 0 Then summary.AppendLine("Run stopped before all files finished.")
            If verifyPdfs Then
                Dim pdfs = Items.Values.Where(Function(item) System.String.Equals(System.IO.Path.GetExtension(item.Source), ".pdf", System.StringComparison.OrdinalIgnoreCase)).Count()
                Dim verified = Items.Values.Where(Function(item) item.VerifiedPdf).Count()
                summary.AppendLine($"PDFs with a newly saved extract and verified OCR for every rendered page: {verified}/{pdfs}.")
            End If
            For Each group In Groups
                summary.AppendLine(group & ": " & counts(group).Count.ToString())
            Next
            Dim notices = Items.Values.Where(Function(item) item.Notice.Length > 0).ToList()
            summary.AppendLine("Files with additional issues: " & notices.Count.ToString())
            For Each issue In RunIssues
                summary.AppendLine(issue)
            Next
            Dim temporary = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(ReportPath), "RedInk-Conversion-" & System.Guid.NewGuid().ToString("N") & ".tmp")
            Dim writeReport As System.Action(Of System.IO.TextWriter) =
                Sub(writer)
                    writer.WriteLine("Red Ink conversion report | " & started.ToString("yyyy-MM-dd HH:mm:ss zzz", System.Globalization.CultureInfo.InvariantCulture))
                    writer.WriteLine(summary.ToString())
                    If WriteIssue.Length > 0 Then writer.WriteLine(WriteIssue)
                    If Not System.String.IsNullOrWhiteSpace(notes) Then writer.WriteLine(notes.TrimEnd() & System.Environment.NewLine)
                    For Each category In Groups
                        If category = Unsupported Then
                            writer.WriteLine("=== ADDITIONAL ISSUES (" & notices.Count.ToString() & ") ===")
                            For Each item In notices
                                writer.WriteLine(item.Source & " | " & item.Notice)
                            Next
                            writer.WriteLine()
                        End If
                        writer.WriteLine("=== " & category & " (" & counts(category).Count.ToString() & ") ===")
                        For Each item In counts(category)
                            writer.WriteLine(item.ResultLine())
                        Next
                        writer.WriteLine()
                    Next
                    writer.WriteLine("=== OCR / MARKDOWN DIAGNOSTICS ===")
                    For Each item In Items.Values
                        If item.Details.Length = 0 Then Continue For
                        writer.WriteLine(item.Source)
                        writer.WriteLine(item.Details.ToString())
                    Next
                End Sub
            Try
                Using writer As New System.IO.StreamWriter(temporary, False, System.Text.Encoding.UTF8)
                    writeReport(writer)
                End Using
                CommitConversionFile(temporary, ReportPath)
                If WriteIssue.Length > 0 Then summary.AppendLine(WriteIssue)
                If Not System.String.IsNullOrWhiteSpace(notes) AndAlso Items.Count = 0 Then summary.AppendLine(notes)
                ReadyToOpen = True
                Return summary.AppendLine().Append("Full report: " & ReportPath).ToString()
            Catch ex As System.Exception
                ' Some destinations support ordinary writes but reject atomic replacement.
                Try
                    Using journal As New System.IO.StreamWriter(ReportPath, True, System.Text.Encoding.UTF8)
                        journal.WriteLine()
                        journal.WriteLine("=== FINAL REPORT ===")
                        writeReport(journal)
                    End Using
                    ReadyToOpen = True
                    Return summary.AppendLine().Append("Final results at the end of the report: " & ReportPath).ToString()
                Catch appendFailure As System.Exception
                    System.Diagnostics.Debug.WriteLine(appendFailure.Message)
                End Try
                Try
                    Using recovery As New System.IO.StringWriter(System.Globalization.CultureInfo.InvariantCulture)
                        writeReport(recovery)
                        Slib.PutInClipboard(recovery.ToString())
                    End Using
                    Return summary.AppendLine().Append("Could not finalize " & ReportPath & ". " & ex.Message &
                        " The clipboard contains the complete report. Paste it into a text editor to save it.").ToString()
                Catch clipboardFailure As System.Exception
                    Return summary.AppendLine().Append("Could not finalize " & ReportPath & ". " & ex.Message &
                        " Clipboard recovery also failed. " & clipboardFailure.Message & " Check the progress entries in the report.").ToString()
                End Try
            Finally
                Try
                    System.IO.File.Delete(temporary)
                Catch cleanupFailure As System.Exception
                    System.Diagnostics.Debug.WriteLine(cleanupFailure.Message)
                End Try
            End Try
        End Function
    End Class

    Private Sub ShowConversionReport(report As ConversionReport, notes As System.String)
        Dim message = report.Finish(notes)
        If Not report.ReadyToOpen Then
            ShowCustomMessageBox(message, AN & " Convert to Text")
            Return
        End If
        If ShowCustomYesNoBox(message, "Open report", "Close", AN & " Convert to Text") <> 1 Then Return
        Try
            System.Diagnostics.Process.Start(New System.Diagnostics.ProcessStartInfo(report.ReportPath) With {.UseShellExecute = True})
        Catch ex As System.Exception
            ShowCustomMessageBox("Open the report in a text editor: " & report.ReportPath & System.Environment.NewLine & ex.Message, AN & " Convert to Text")
        End Try
    End Sub

    Private Sub FinishSkippedConversion(directory As System.String, ignored As System.Collections.Generic.List(Of System.String),
                                         disabledSources As System.Collections.Generic.List(Of System.String))
        If ignored.Count + disabledSources.Count = 0 Then
            ShowCustomMessageBox("No source files found.", AN & " Convert to Text")
            Return
        End If
        Try
            Dim report As New ConversionReport(directory, System.Linq.Enumerable.Empty(Of System.String)(), ignored, disabledSources, "No supported input files.", False)
            ShowConversionReport(report, System.String.Empty)
        Catch ex As System.Exception
            ShowCustomMessageBox("Cannot save the conversion report. " & ex.Message, AN & " Convert to Text")
        End Try
    End Sub

    Private Async Function CreateSemanticSearchIndexWithUserOptionsAsync(
        sourcePath As String,
        defaultOutputPath As String,
        preparationMessage As String,
        metadataWarnings As System.Collections.Generic.List(Of System.String)) As System.Threading.Tasks.Task(Of String)

        If String.IsNullOrWhiteSpace(sourcePath) OrElse
           String.IsNullOrWhiteSpace(defaultOutputPath) Then
            Return Nothing
        End If

        Dim selectedProfile As SharedMethods.SemanticSearchMetadataProfile =
            SharedMethods.SemanticSearchMetadataProfile.Generic
        Dim targetBytes As Integer = SharedMethods.SemanticSearchDefaultTargetBytes
        Dim minimumBytes As Integer = SharedMethods.SemanticSearchDefaultMinimumBytes
        Dim maximumBytes As Integer = SharedMethods.SemanticSearchDefaultMaximumBytes
        Dim overwriteOutput As Boolean = False
        Dim outputPath As String = defaultOutputPath

        Dim availableProfiles As System.Collections.Generic.List(Of SharedMethods.SemanticSearchMetadataProfile) =
            SharedMethods.GetSemanticSearchMetadataProfiles()
        Dim profileDisplayMap As New System.Collections.Generic.Dictionary(Of String, SharedMethods.SemanticSearchMetadataProfile)(
            System.StringComparer.Ordinal)
        Dim profileDisplayOptions As New System.Collections.Generic.List(Of String)()

        For Each profile As SharedMethods.SemanticSearchMetadataProfile In availableProfiles
            Dim displayName As String = SharedMethods.GetSemanticSearchMetadataProfileDisplayName(profile)
            If Not profileDisplayMap.ContainsKey(displayName) Then
                profileDisplayMap.Add(displayName, profile)
                profileDisplayOptions.Add(displayName)
            End If
        Next

        Dim selectedProfileDisplay As String =
            SharedMethods.GetSemanticSearchMetadataProfileDisplayName(selectedProfile)

        Dim generationParameters() As Slib.InputParameter = {
            New Slib.InputParameter("Profile", selectedProfileDisplay, profileDisplayOptions),
            New Slib.InputParameter("Target bytes", targetBytes),
            New Slib.InputParameter("Minimum bytes", minimumBytes),
            New Slib.InputParameter("Maximum bytes", maximumBytes)
        }

        Dim generationPrompt As String =
            "Please configure the semantic-search index generation settings." & vbCrLf & vbCrLf &
            "All size values are UTF-8 byte counts, not character counts." & vbCrLf & vbCrLf &
            "Profile: chooses what kind of metadata the indexer should emphasize for each segment." & vbCrLf &
            "Target bytes: the preferred segment size. The generator tries to end each segment near this size." & vbCrLf &
            "Minimum bytes: the lower bound before the generator starts looking for a natural break point." & vbCrLf &
            "Maximum bytes: the hard segment-size ceiling. A segment will not intentionally exceed this size."

        If Not ShowCustomVariableInputForm(
            generationPrompt,
            $"{AN} Semantic-search index",
            generationParameters) Then
            Return Nothing
        End If

        selectedProfileDisplay = CStr(generationParameters(0).Value)
        targetBytes = CInt(generationParameters(1).Value)
        minimumBytes = CInt(generationParameters(2).Value)
        maximumBytes = CInt(generationParameters(3).Value)

        If Not profileDisplayMap.TryGetValue(selectedProfileDisplay, selectedProfile) Then
            Throw New System.InvalidOperationException("The selected semantic-search profile could not be resolved.")
        End If

        If targetBytes <= 0 OrElse minimumBytes <= 0 OrElse maximumBytes <= 0 Then
            Throw New System.ArgumentException("Target bytes, minimum bytes, and maximum bytes must all be greater than zero.")
        End If

        If minimumBytes > targetBytes Then
            Throw New System.ArgumentException("Minimum bytes must be less than or equal to target bytes.")
        End If

        If targetBytes > maximumBytes Then
            Throw New System.ArgumentException("Target bytes must be less than or equal to maximum bytes.")
        End If

        If IO.File.Exists(outputPath) Then
            Dim overwriteAnswer As Integer = ShowCustomYesNoBox(
                "The target output file already exists:" & vbCrLf & vbCrLf &
                outputPath & vbCrLf & vbCrLf &
                "Do you want to overwrite it?",
                "Yes, overwrite",
                "No, cancel")

            If overwriteAnswer <> 1 Then
                Return Nothing
            End If

            overwriteOutput = True
        End If

        Using indexProgress As New ProgressScope(
            "Generating semantic-search index",
            preparationMessage,
            1)

            Dim generationProgress As New System.Progress(Of SharedMethods.SemanticSearchIndexGenerationProgress)(
                Sub(update As SharedMethods.SemanticSearchIndexGenerationProgress)
                    Dim segCount As Integer = System.Math.Max(1, update.SegmentCount)
                    Dim segNumber As Integer = System.Math.Max(0, System.Math.Min(update.SegmentNumber, segCount))
                    Dim statusMessage As String = If(update.Message, "").Trim()

                    If String.IsNullOrWhiteSpace(statusMessage) Then
                        statusMessage = "Generating semantic metadata"
                    End If

                    ProgressScope.Report(
                        segNumber,
                        segCount,
                        statusMessage & " (" &
                        segNumber.ToString(System.Globalization.CultureInfo.InvariantCulture) & "/" &
                        segCount.ToString(System.Globalization.CultureInfo.InvariantCulture) & ")")
                End Sub)

            Dim generationResult As SharedMethods.SemanticSearchIndexGenerationResult =
                Await SharedMethods.CreateSemanticSearchIndexedTextFileAsync(
                sourcePath,
                outputPath,
                _context,
                New SharedMethods.SemanticSearchIndexGeneratorOptions() With {
                    .TargetBytes = targetBytes,
                    .MinimumBytes = minimumBytes,
                    .MaximumBytes = maximumBytes,
                    .SpecialTaskName = "Indexer",
                    .MetadataProfile = selectedProfile,
                    .OverwriteOutput = overwriteOutput
                },
                generationProgress,
                indexProgress.Token).ConfigureAwait(True)

            If metadataWarnings IsNot Nothing Then
                ' Project boundary: keep the structured warning type in SharedLibrary and
                ' project it into a host diagnostic line only for UI logging.
                For Each warning In generationResult.MetadataGenerationWarnings
                    metadataWarnings.Add(warning.SegmentId & " [" & warning.ErrorType & "]: " & warning.Message)
                Next
            End If
        End Using

        Return outputPath
    End Function


    Private Shared Function IsGeneratedConversionFile(path As System.String, root As System.String, supported As System.String()) As System.Boolean
        Dim name = System.IO.Path.GetFileName(path)
        If IsConversionControlFile(name) Then Return True
        Dim extension = System.IO.Path.GetExtension(path)
        If Not (System.String.Equals(extension, ".txt", System.StringComparison.OrdinalIgnoreCase) OrElse
                System.String.Equals(extension, ".md", System.StringComparison.OrdinalIgnoreCase)) Then Return False
        Dim parent = System.IO.Path.GetDirectoryName(path)
        Dim leaf = System.IO.Path.GetFileNameWithoutExtension(path)
        Dim mirror = System.IO.Path.Combine(root, ConversionOutputFolder)
        Dim prefix = mirror & System.IO.Path.DirectorySeparatorChar
        Dim sourceDir = If(path.StartsWith(prefix, System.StringComparison.OrdinalIgnoreCase),
            System.IO.Path.GetDirectoryName(System.IO.Path.Combine(root, path.Substring(prefix.Length))), parent)
        Dim stem = System.IO.Path.Combine(sourceDir, leaf)
        If supported.Contains(System.IO.Path.GetExtension(stem), System.StringComparer.OrdinalIgnoreCase) AndAlso System.IO.File.Exists(stem) Then Return True
        ' Additional products of this converter have the name of their source or selected folder.
        Dim original = System.Text.RegularExpressions.Regex.Replace(leaf, "\.(?:indexed|unbereinigt(?: \(\d+\))?)$", "",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase Or System.Text.RegularExpressions.RegexOptions.CultureInvariant)
        If original <> leaf AndAlso supported.Contains(System.IO.Path.GetExtension(original), System.StringComparer.OrdinalIgnoreCase) AndAlso System.IO.File.Exists(System.IO.Path.Combine(sourceDir, original)) Then Return True
        Dim folderName = New System.IO.DirectoryInfo(root).Name
        Return (System.String.Equals(parent, root.TrimEnd(System.IO.Path.DirectorySeparatorChar), System.StringComparison.OrdinalIgnoreCase) OrElse
                System.String.Equals(parent, mirror, System.StringComparison.OrdinalIgnoreCase)) AndAlso
            (System.String.Equals(leaf, folderName & ".combined", System.StringComparison.OrdinalIgnoreCase) OrElse
             System.String.Equals(leaf, folderName & ".indexed", System.StringComparison.OrdinalIgnoreCase))
    End Function

    Private Shared Function FindReusableExtract(source As System.String, stem As System.String, allowMarkdown As System.Boolean,
            token As System.Threading.CancellationToken) As System.String
        Dim sourceInfo As New System.IO.FileInfo(source)
        If Not sourceInfo.Exists Then Throw New System.IO.FileNotFoundException("Conversion source is no longer available.", source)
        Dim sourceTime = sourceInfo.LastWriteTimeUtc
        Dim paths = If(allowMarkdown, New System.String() {stem & ".txt", stem & ".md"}, New System.String() {stem & ".txt"})
        For Each path In paths.Where(Function(candidate) System.IO.File.Exists(candidate)).OrderByDescending(Function(candidate) System.IO.File.GetLastWriteTimeUtc(candidate))
            token.ThrowIfCancellationRequested()
            Using reader As New System.IO.StreamReader(path, System.Text.Encoding.UTF8, True)
                If HasIncompleteExtractMarker(path) OrElse System.IO.File.GetLastWriteTimeUtc(path) < sourceTime Then Continue For
                Dim buffer(4095) As System.Char
                Do
                    token.ThrowIfCancellationRequested()
                    Dim count = reader.Read(buffer, 0, buffer.Length)
                    If count = 0 Then Exit Do
                    For index As System.Int32 = 0 To count - 1
                        If Not System.Char.IsWhiteSpace(buffer(index)) Then Return path
                    Next
                Loop
            End Using
        Next
        Return Nothing
    End Function

    Private Shared Function IsConversionControlFile(name As System.String) As System.Boolean
        Return System.Text.RegularExpressions.Regex.IsMatch(name,
            "\A(?:\.redink-extract-[0-9a-f]{64}\.(?:incomplete|lock)|RedInk-Conversion-\d{8}-\d{6}-[0-9a-f]{32}\.log|RedInk-Conversion-[0-9a-f]{32}\.tmp)\z",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase Or System.Text.RegularExpressions.RegexOptions.CultureInvariant)
    End Function

    Private Shared Function ExtractMarkerPath(path As System.String) As System.String
        Return System.IO.Path.Combine(System.IO.Path.GetDirectoryName(path), ".redink-state", System.IO.Path.GetFileName(ExtractStatePath(path)) & ".incomplete")
    End Function

    Private Shared Function HasIncompleteExtractMarker(path As System.String) As System.Boolean
        Return System.IO.File.Exists(ExtractMarkerPath(path)) OrElse System.IO.File.Exists(ExtractStatePath(path) & ".incomplete")
    End Function

    Private Shared Function ExtractStatePath(path As System.String) As System.String
        Using digest = System.Security.Cryptography.SHA256.Create()
            Dim bytes = System.Text.Encoding.UTF8.GetBytes(System.IO.Path.GetFileName(path).ToUpperInvariant())
            Dim key = System.BitConverter.ToString(digest.ComputeHash(bytes)).Replace("-", "")
            Return System.IO.Path.Combine(System.IO.Path.GetDirectoryName(path), ".redink-extract-" & key)
        End Using
    End Function

    Private Shared Sub CommitConversionFile(temporary As System.String, path As System.String)
        If System.IO.File.Exists(path) Then
            System.IO.File.Replace(temporary, path, Nothing)
        Else
            System.IO.File.Move(temporary, path)
        End If
    End Sub

    Private Shared Function PublishConversionExtract(path As System.String, content As System.String, incomplete As System.Boolean,
            source As System.String, stem As System.String, reuse As System.Boolean, allowMarkdown As System.Boolean,
            token As System.Threading.CancellationToken, Optional protectComplete As System.Boolean = False) As System.String
        Dim directory = System.IO.Path.GetDirectoryName(path)
        System.IO.Directory.CreateDirectory(directory)
        Dim temporary = System.IO.Path.Combine(directory, "RedInk-Conversion-" & System.Guid.NewGuid().ToString("N") & ".tmp")
        Dim marker = ExtractMarkerPath(path)
        Dim legacyMarker = ExtractStatePath(path) & ".incomplete"
        Try
            System.IO.File.WriteAllText(temporary, content, System.Text.Encoding.UTF8)
            Using guard As New System.IO.FileStream(ExtractStatePath(stem) & ".lock", System.IO.FileMode.OpenOrCreate, System.IO.FileAccess.Write,
                    System.IO.FileShare.None, 1, System.IO.FileOptions.DeleteOnClose)
                token.ThrowIfCancellationRequested()
                If reuse OrElse protectComplete Then
                    Dim existing = FindReusableExtract(source, stem, allowMarkdown, token)
                    If existing IsNot Nothing Then Return existing
                    If protectComplete AndAlso System.IO.File.Exists(path) AndAlso Not HasIncompleteExtractMarker(path) AndAlso
                            New System.IO.FileInfo(path).Length > 0 Then Return path
                End If
                If incomplete Then
                    System.IO.Directory.CreateDirectory(System.IO.Path.GetDirectoryName(marker))
                    System.IO.File.WriteAllText(marker, "Incomplete PDF extract: " & System.IO.Path.GetFileName(path))
                End If
                CommitConversionFile(temporary, path)
                If Not incomplete AndAlso System.IO.File.Exists(marker) Then System.IO.File.Delete(marker)
                If System.IO.File.Exists(legacyMarker) Then System.IO.File.Delete(legacyMarker)
            End Using
        Finally
            System.IO.File.Delete(temporary)
        End Try
        Return Nothing
    End Function

    Private Shared Function WindowsOcrLanguageMenu(tags As System.Collections.Generic.List(Of System.String)) As System.Collections.Generic.Dictionary(Of System.String, System.String)
        Dim menu As New System.Collections.Generic.Dictionary(Of System.String, System.String)()
        Dim defaultTag As System.String = SharedMethods.DefaultWindowsOcrLanguageTag()
        menu.Add("Windows default (" & defaultTag & ")", System.String.Empty)
        For Each tag As System.String In tags
            Dim labelText As System.String = tag
            Try
                labelText = System.Globalization.CultureInfo.GetCultureInfo(tag).DisplayName & " (" & tag & ")"
            Catch ex As System.Globalization.CultureNotFoundException
                System.Diagnostics.Debug.WriteLine(ex.Message)
            End Try
            menu.Add(labelText, tag)
        Next
        Return menu
    End Function

    Private Function SelectOcrMarkdownCleanupMode(includeDisabled As System.Boolean) As SharedLibrary.SharedLibrary.SharedMethods.OcrMarkdownCleanupMode
        Dim items As New System.Collections.Generic.List(Of SharedLibrary.SharedLibrary.SharedMethods.SelectionItem)()
        If includeDisabled Then items.Add(New SharedLibrary.SharedLibrary.SharedMethods.SelectionItem("Keep OCR output unchanged (default)", 1))
        items.Add(New SharedLibrary.SharedLibrary.SharedMethods.SelectionItem("Join wrapped prose lines; keep all text", 2))
        items.Add(New SharedLibrary.SharedLibrary.SharedMethods.SelectionItem("Also remove exact repeated page headers; log the cleanup report", 3))
        Dim selected As System.Int32 = SharedLibrary.SharedLibrary.SharedMethods.SelectValue(items, If(includeDisabled, 1, 2),
            "Optional OCR cleanup. Numbers, footers, signatures, code, footnote identifiers and ambiguous hyphens are retained. Header removal needs actual page boundaries (form feeds in a text file).",
            AN & " OCR cleanup")
        Select Case selected
            Case 2
                Return SharedLibrary.SharedLibrary.SharedMethods.OcrMarkdownCleanupMode.JoinWrappedLines
            Case 3
                Return SharedLibrary.SharedLibrary.SharedMethods.OcrMarkdownCleanupMode.JoinWrappedLinesAndRepeatedHeaders
            Case Else
                Return SharedLibrary.SharedLibrary.SharedMethods.OcrMarkdownCleanupMode.None
        End Select
    End Function

    Private Function SelectPdfMarkdownPreparationOptions(ByRef legacyMode As SharedLibrary.SharedLibrary.SharedMethods.OcrMarkdownCleanupMode) As SharedLibrary.SharedLibrary.SharedMethods.PdfMarkdownPreparationOptions
        legacyMode = SharedLibrary.SharedLibrary.SharedMethods.OcrMarkdownCleanupMode.None
        Dim items As New System.Collections.Generic.List(Of SharedLibrary.SharedLibrary.SharedMethods.SelectionItem) From {
            New SharedLibrary.SharedLibrary.SharedMethods.SelectionItem("Keep extracted Markdown unchanged (default)", 1),
            New SharedLibrary.SharedLibrary.SharedMethods.SelectionItem("Reading copy: prose flow and repeated page artifacts", 2),
            New SharedLibrary.SharedLibrary.SharedMethods.SelectionItem("Document structure: footnotes, margins, headings and page continuations", 3),
            New SharedLibrary.SharedLibrary.SharedMethods.SelectionItem("Existing conservative OCR cleanup", 4)}
        Dim choice As System.Int32 = SharedLibrary.SharedLibrary.SharedMethods.SelectValue(items, 1,
            "Choose Markdown preparation for the PDFs in this conversion. Structure preparation uses additional model requests; the original wording is retained. This choice does not change your configuration.", AN & " PDF to Markdown")
        If choice = 0 Then Return Nothing
        Dim options As New SharedLibrary.SharedLibrary.SharedMethods.PdfMarkdownPreparationOptions()
        If choice = 1 Then Return options
        If choice = 4 Then
            legacyMode = SelectOcrMarkdownCleanupMode(True)
            Dim rawParameters As SharedLibrary.SharedLibrary.SharedMethods.InputParameter() = {
                New SharedLibrary.SharedLibrary.SharedMethods.InputParameter("Also save an uncleaned .md copy", False)}
            If Not SharedLibrary.SharedLibrary.SharedMethods.ShowCustomVariableInputForm("The conversion report includes the cleanup details. Only the final Markdown is saved unless selected below.", AN & " OCR cleanup", rawParameters) Then Return Nothing
            options.SaveRawCopy = System.Convert.ToBoolean(rawParameters(0).Value, System.Globalization.CultureInfo.InvariantCulture)
            Return options
        End If
        Dim structured As System.Boolean = choice = 3
        Dim parameters As SharedLibrary.SharedLibrary.SharedMethods.InputParameter() = {
            New SharedLibrary.SharedLibrary.SharedMethods.InputParameter("Join wrapped prose lines (preserve code, lists, tables and explicit breaks)", True),
            New SharedLibrary.SharedLibrary.SharedMethods.InputParameter("Remove repeated page-edge headers/footers and verified page-number sequences", True),
            New SharedLibrary.SharedLibrary.SharedMethods.InputParameter("Collect all identified footnotes at the document end (Markdown notes)", structured),
            New SharedLibrary.SharedLibrary.SharedMethods.InputParameter("Represent marginal numbers/text consistently", structured),
            New SharedLibrary.SharedLibrary.SharedMethods.InputParameter("Reconcile heading levels across the entire document", structured),
            New SharedLibrary.SharedLibrary.SharedMethods.InputParameter("Join confirmed paragraph continuations across pages", structured),
            New SharedLibrary.SharedLibrary.SharedMethods.InputParameter("Use model structure analysis (additional requests; needed for structural inference)", structured),
            New SharedLibrary.SharedLibrary.SharedMethods.InputParameter("Also save an uncleaned .md copy", False)}
        If Not SharedLibrary.SharedLibrary.SharedMethods.ShowCustomVariableInputForm(
            "These options apply to all PDFs in this conversion. Uncertain or invalid transformations retain the source and are reported in the conversion report in the output folder. All identified footnotes are collected when selected; unmatched references are retained and logged. Printed OCR footnotes need model structure analysis; existing Markdown notes do not. Without model analysis, only existing footnotes, prose lines and repeated page-edge patterns are processed. For PDFs read without OCR, the existing layout reader uses source geometry; the later Markdown pass preserves its tables and notes.",
            AN & " Markdown preparation", parameters, checkboxRightClearance:=24) Then Return Nothing
        options.JoinProseLines = System.Convert.ToBoolean(parameters(0).Value, System.Globalization.CultureInfo.InvariantCulture)
        options.RemovePageArtifacts = System.Convert.ToBoolean(parameters(1).Value, System.Globalization.CultureInfo.InvariantCulture)
        options.CollectFootnotes = System.Convert.ToBoolean(parameters(2).Value, System.Globalization.CultureInfo.InvariantCulture)
        options.NormalizeMarginNotes = System.Convert.ToBoolean(parameters(3).Value, System.Globalization.CultureInfo.InvariantCulture)
        options.NormalizeHeadings = System.Convert.ToBoolean(parameters(4).Value, System.Globalization.CultureInfo.InvariantCulture)
        options.JoinPageParagraphs = System.Convert.ToBoolean(parameters(5).Value, System.Globalization.CultureInfo.InvariantCulture)
        options.UseModelStructure = System.Convert.ToBoolean(parameters(6).Value, System.Globalization.CultureInfo.InvariantCulture)
        options.SaveRawCopy = System.Convert.ToBoolean(parameters(7).Value, System.Globalization.CultureInfo.InvariantCulture)
        Return options
    End Function

    ''' <summary>
    ''' Lightweight IDisposable scope to show a modeless progress window with cancellation support
    ''' for long-running operations. Integrates with ProgressBarModule and DPIProgressForm/ProgressForm.
    ''' The progress form runs on a dedicated STA UI thread with its own message loop.
    ''' </summary>
    Public NotInheritable Class ProgressScope
        Implements System.IDisposable

        Private ReadOnly _cts As System.Threading.CancellationTokenSource = New System.Threading.CancellationTokenSource()
        Private _uiThread As System.Threading.Thread
        Private _form As System.Windows.Forms.Form
        Private ReadOnly _useDpiForm As Boolean
        Private _closed As Integer = 0

        ''' <summary>
        ''' Initializes the progress scope and displays a modeless progress window.
        ''' The form updates its display by polling ProgressBarModule.* every 250ms.
        ''' </summary>
        ''' <param name="headerText">The header text displayed on the progress form.</param>
        ''' <param name="initialLabel">The initial status label text.</param>
        ''' <param name="max">Maximum progress value (default 100).</param>
        ''' <param name="useDpiForm">If True, uses DPIProgressForm; otherwise uses ProgressForm.</param>
        Public Sub New(headerText As String,
                   initialLabel As String,
                   Optional max As Integer = 100,
                   Optional useDpiForm As Boolean = True)
            _useDpiForm = useDpiForm

            ' Initialize global progress state
            ProgressBarModule.CancelOperation = False
            ProgressBarModule.GlobalProgressMax = System.Math.Max(1, max)
            ProgressBarModule.GlobalProgressValue = 0
            ProgressBarModule.GlobalProgressLabel = If(initialLabel, "")

            ' The independent progress STA owns its complete form/context lifetime.
            ' Disposal never waits for that STA from the Office message loop.
            Dim hostExitToken As System.Threading.CancellationToken = Globals.ThisAddIn.HostWindowLifetimeToken
            _uiThread = New System.Threading.Thread(
                Sub()
                    Try
                        If System.Threading.Volatile.Read(_closed) <> 0 OrElse hostExitToken.IsCancellationRequested Then Return
                        System.Threading.SynchronizationContext.SetSynchronizationContext(Nothing)
                        System.Windows.Forms.Application.EnableVisualStyles()
                        Using progressForm As System.Windows.Forms.Form =
                            If(_useDpiForm,
                               CType(New DPIProgressForm(headerText, initialLabel), System.Windows.Forms.Form),
                               CType(New ProgressForm(headerText, initialLabel), System.Windows.Forms.Form))
                            System.Threading.Volatile.Write(_form, progressForm)
                            If System.Threading.Volatile.Read(_closed) <> 0 OrElse hostExitToken.IsCancellationRequested Then Return
                            Using closeTimer As New System.Windows.Forms.Timer() With {.Interval = 100}
                                AddHandler closeTimer.Tick,
                                    Sub()
                                        If System.Threading.Volatile.Read(_closed) <> 0 OrElse hostExitToken.IsCancellationRequested Then
                                            closeTimer.Stop()
                                            progressForm.Close()
                                        End If
                                    End Sub
                                closeTimer.Start()
                                System.Windows.Forms.Application.Run(progressForm)
                            End Using
                        End Using
                    Catch ex As System.Exception
                        System.Diagnostics.Debug.WriteLine("Progress window: " & ex.Message)
                    Finally
                        System.Threading.Volatile.Write(_form, Nothing)
                        Try
                            System.Windows.Forms.Application.ExitThread()
                        Catch ex As System.Exception
                            System.Diagnostics.Debug.WriteLine("Progress message loop cleanup: " & ex.Message)
                        End Try
                        Try
                            Dim workerContext As System.Windows.Forms.WindowsFormsSynchronizationContext =
                                TryCast(System.Threading.SynchronizationContext.Current, System.Windows.Forms.WindowsFormsSynchronizationContext)
                            If workerContext IsNot Nothing Then workerContext.Dispose()
                        Catch ex As System.Exception
                            System.Diagnostics.Debug.WriteLine("Progress context cleanup: " & ex.Message)
                        Finally
                            System.Threading.SynchronizationContext.SetSynchronizationContext(Nothing)
                        End Try
                    End Try
                End Sub)
            _uiThread.IsBackground = True
            _uiThread.SetApartmentState(System.Threading.ApartmentState.STA)
            _uiThread.Start()
        End Sub

        ''' <summary>
        ''' Reports progress in a thread-safe manner via the global ProgressBarModule.
        ''' </summary>
        ''' <param name="current">Current progress value.</param>
        ''' <param name="max">Optional new maximum value (if >= 1).</param>
        ''' <param name="label">Optional new status label text.</param>
        Public Shared Sub Report(current As Integer,
                             Optional max As Integer = -1,
                             Optional label As String = Nothing)
            If max >= 1 Then ProgressBarModule.GlobalProgressMax = max
            If label IsNot Nothing Then ProgressBarModule.GlobalProgressLabel = label
            ProgressBarModule.GlobalProgressValue = System.Math.Max(0, System.Math.Min(current, ProgressBarModule.GlobalProgressMax))
        End Sub

        ''' <summary>
        ''' Requests cancellation of the operation.
        ''' Also triggered by the Cancel button in the progress UI.
        ''' </summary>
        Public Sub RequestCancel()
            _cts.Cancel()
            ProgressBarModule.CancelOperation = True
        End Sub

        ''' <summary>
        ''' Gets a value indicating whether cancellation has been requested.
        ''' Check this frequently at safe points (between steps/chunks) to bail out early.
        ''' </summary>
        Public ReadOnly Property CancelRequested As Boolean
            Get
                Return ProgressBarModule.CancelOperation OrElse _cts.IsCancellationRequested
            End Get
        End Property

        ''' <summary>
        ''' Gets the CancellationToken associated with this scope.
        ''' </summary>
        Public ReadOnly Property Token As System.Threading.CancellationToken
            Get
                Return _cts.Token
            End Get
        End Property

        ''' <summary>
        ''' Disposes the progress scope, signaling cancellation and asynchronously
        ''' closing the progress form on its own STA. A delayed worker startup checks
        ''' the same closed flag before and after constructing its form.
        ''' </summary>
        Public Sub Dispose() Implements System.IDisposable.Dispose
            If System.Threading.Interlocked.Exchange(_closed, 1) <> 0 Then Return
            ProgressBarModule.CancelOperation = True
            Dim f As System.Windows.Forms.Form = System.Threading.Volatile.Read(_form)
            If f Is Nothing Then Return
            Try
                If f.IsHandleCreated AndAlso Not f.IsDisposed Then
                    f.BeginInvoke(New System.Action(
                        Sub()
                            If Not f.IsDisposed Then f.Close()
                        End Sub))
                End If
            Catch ex As System.InvalidOperationException
                ' The worker's local timer/Finally handles the concurrent shutdown.
            End Try
        End Sub
    End Class

End Class
