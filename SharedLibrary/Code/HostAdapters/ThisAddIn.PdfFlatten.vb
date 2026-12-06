' Part of "Red Ink for Word / Excel / Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: ThisAddIn.PdfFlatten.vb
' Purpose: Render each physical PDF page into a page-sized image for conversion and OCR.
' Architecture: All Office hosts compile this adapter with their installed renderers.
' =============================================================================
Option Explicit On
Option Strict On
Option Infer On

Partial Public Class ThisAddIn
    Private Shared Sub CheckFlattenPageSize(width As System.Double, height As System.Double)
        If System.Math.Round(width) < 1 OrElse System.Math.Round(height) < 1 OrElse width * height > System.Int32.MaxValue / 4.0 Then
            Throw New System.IO.InvalidDataException("The page exceeds the bitmap size supported at this DPI. Choose a lower DPI or check the PDF page dimensions.")
        End If
    End Sub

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

        If dpi < 72 OrElse dpi > 600 Then Throw New System.ArgumentOutOfRangeException(NameOf(dpi))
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

            CheckFlattenPageSize(page.Size.Width * scaleFactor, page.Size.Height * scaleFactor)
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

            If pdf.PageCount < 1 Then Throw New System.IO.InvalidDataException("The PDF contains no pages.")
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
                CheckFlattenPageSize(sizePt.Width / 72.0 * dpi, sizePt.Height / 72.0 * dpi)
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
End Class
