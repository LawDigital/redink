' Part of "Red Ink for Word / Excel / Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: ThisAddIn.PdfFlatten.vb
' Purpose: Render each physical PDF page into a page-sized image for conversion and OCR.
' Architecture: All Office hosts compile this adapter. SharedLibrary owns asynchronous WinRT rendering.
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

    Private NotInheritable Class PdfFlattenRun
        Public PreferPdfium As System.Boolean
        Public UsedPdfium As System.Boolean
    End Class

    ''' <summary>
    ''' Converts a PDF to an image-only PDF by rasterizing each page via the Windows 10+
    ''' built-in PDF renderer (Windows.Data.Pdf). This API is maintained by Microsoft via
    ''' Windows Update, handles all modern PDF features (transparency groups, layered image
    ''' XObjects, form XObjects, compositing modes), and requires no third-party native DLLs.
    ''' Falls back to PdfiumViewer on failure. Standalone and agent calls have no batch state.
    ''' </summary>
    ''' <param name="inputPath">Input PDF file path</param>
    ''' <param name="outputPath">Output PDF file path</param>
    ''' <param name="dpi">Rasterization DPI (default 200 for balance of size/quality)</param>
    Private Shared Function FlattenPdfToImageOnly(inputPath As String, outputPath As String, Optional dpi As Integer = 200, Optional token As System.Threading.CancellationToken = Nothing,
                                                   Optional renderDetails As System.Action(Of System.String) = Nothing) As System.Int32

        Return FlattenPdfForRun(inputPath, outputPath, dpi, token, renderDetails, New PdfFlattenRun())
    End Function

    Private Shared Function FlattenPdfForRun(inputPath As System.String, outputPath As System.String, dpi As System.Int32,
            token As System.Threading.CancellationToken, renderDetails As System.Action(Of System.String),
            run As PdfFlattenRun) As System.Int32
        If dpi < 72 OrElse dpi > 600 Then Throw New System.ArgumentOutOfRangeException(NameOf(dpi))
        token.ThrowIfCancellationRequested()
        run.UsedPdfium = False
        Dim details As System.Action(Of System.String) =
            Sub(message)
                System.Diagnostics.Debug.WriteLine("[FlattenPDF] " & message)
                renderDetails?.Invoke(message)
            End Sub
        details($"Flattening PDF at {dpi} DPI.")
        Dim timedOut As System.Boolean = False
#If HAS_WINRT Then
        If System.Environment.OSVersion.Version.Major >= 10 Then
            Dim pdfiumFailure As System.Exception = Nothing
            If run.PreferPdfium Then
                details("Trying PDFium first after a Windows.Data.Pdf timeout in this run.")
                Try
                    Return RenderConversionPdfium(inputPath, outputPath, dpi, token, details, run)
                Catch ex As System.OperationCanceledException
                    Throw
                Catch ex As System.Exception
                    pdfiumFailure = ex
                    details("PDFium failed: " & ex.Message & " Trying Windows.Data.Pdf.")
                End Try
            End If
            token.ThrowIfCancellationRequested()
            Try
                Dim pages = FlattenPdfViaWindowsApi(inputPath, outputPath, dpi, token)
                run.PreferPdfium = False
                details($"Renderer: Windows.Data.Pdf. Pages: {pages}.")
                Return pages
            Catch ex As System.OperationCanceledException When token.IsCancellationRequested
                Throw
            Catch ex As System.Exception
                token.ThrowIfCancellationRequested()
                timedOut = TypeOf ex Is System.TimeoutException
                details("Windows.Data.Pdf failed: " & ex.Message)
                If pdfiumFailure IsNot Nothing Then
                    Throw New System.AggregateException("Both PDF renderers failed.", pdfiumFailure, ex)
                End If
            End Try
        End If
#End If
        Dim renderedPages = RenderConversionPdfium(inputPath, outputPath, dpi, token, details, run)
        If timedOut Then run.PreferPdfium = True
        Return renderedPages
    End Function

    Private Shared Function RenderConversionPdfium(inputPath As System.String, outputPath As System.String, dpi As System.Int32,
            token As System.Threading.CancellationToken, details As System.Action(Of System.String), run As PdfFlattenRun) As System.Int32
        token.ThrowIfCancellationRequested()
        details("Attempting PDFium. Layered transparency can render differently.")
        Dim pages = FlattenPdfToImageOnlyViaPdfium(inputPath, outputPath, dpi, token:=token)
        token.ThrowIfCancellationRequested()
        run.UsedPdfium = True
        details($"Renderer: PDFium. Pages: {pages}.")
        Return pages
    End Function

#If HAS_WINRT Then
    ' Only the waiting caller can write the output. A delayed WinRT completion cannot
    ' recreate a cancelled file or race the fallback renderer for the same path.
    Private Shared Function FlattenPdfViaWindowsApi(inputPath As System.String, outputPath As System.String,
            dpi As System.Int32, token As System.Threading.CancellationToken) As System.Int32
        Const idleSeconds As System.Int32 = 60
        Dim deadline = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(token)
        ' The VSTO assembly captures only managed framework types. Keep WinRT awaiters in SharedLibrary.
        Dim document As System.IDisposable = New PdfSharp.Pdf.PdfDocument()
        Dim expectedPages As System.Int32 = 0
        Dim phase As System.String = "starting the Windows renderer"
        Dim mark As System.Action(Of System.String) =
            Sub(value)
                deadline.Token.ThrowIfCancellationRequested()
                System.Threading.Volatile.Write(phase, value)
                deadline.CancelAfter(System.TimeSpan.FromSeconds(idleSeconds))
            End Sub
        Dim work As System.Threading.Tasks.Task = Nothing
        Try
            mark(phase)
            ' Callbacks run serially on the rendering worker and have no access to the destination.
            Dim opened As System.Action(Of System.Int32) =
                Sub(pages)
                    expectedPages = pages
                    CopyFlattenSourceMetadata(inputPath, DirectCast(document, PdfSharp.Pdf.PdfDocument))
                End Sub
            Dim appendPage As System.Action(Of System.IO.Stream, System.Double, System.Double) =
                Sub(png, width, height) AppendFlattenPage(DirectCast(document, PdfSharp.Pdf.PdfDocument), png, width, height)
            Dim render As System.Func(Of System.Threading.Tasks.Task) =
                Function() Global.SharedLibrary.SharedLibrary.SharedMethods.RenderWindowsPdfPagesAsync(
                    inputPath, dpi, mark, opened, AddressOf CheckFlattenPageSize, appendPage, deadline.Token)
            work = System.Threading.Tasks.Task.Run(render, deadline.Token)
            System.Threading.Tasks.Task.WaitAny(New System.Threading.Tasks.Task() {work}, System.Threading.Timeout.Infinite, deadline.Token)
            deadline.CancelAfter(System.Threading.Timeout.Infinite)
            deadline.Token.ThrowIfCancellationRequested()
            work.GetAwaiter().GetResult()
            token.ThrowIfCancellationRequested()
            Dim outDoc = DirectCast(document, PdfSharp.Pdf.PdfDocument)
            Dim count = outDoc.PageCount
            If expectedPages < 1 OrElse count <> expectedPages Then Throw New System.IO.InvalidDataException("Windows PDF page count mismatch.")
            outDoc.Save(outputPath)
            Return count
        Catch ex As System.OperationCanceledException When deadline.IsCancellationRequested AndAlso Not token.IsCancellationRequested
            Throw New System.TimeoutException($"No Windows.Data.Pdf progress for {idleSeconds} seconds while {System.Threading.Volatile.Read(phase)}.", ex)
        Finally
            ' Some native operations finish after cancellation. Release their state only then.
            Dim release As System.Action(Of System.Threading.Tasks.Task) =
                Sub(finished)
                    If finished IsNot Nothing AndAlso finished.IsFaulted Then
                        Dim observed = finished.Exception
                        System.Diagnostics.Debug.WriteLine(observed)
                    End If
                    document.Dispose()
                    deadline.Dispose()
                End Sub
            If work Is Nothing OrElse work.IsCompleted Then
                release(work)
            Else
                Dim cleanup = work.ContinueWith(release, System.Threading.CancellationToken.None,
                    System.Threading.Tasks.TaskContinuationOptions.ExecuteSynchronously, System.Threading.Tasks.TaskScheduler.Default)
            End If
        End Try
    End Function

    Private Shared Sub CopyFlattenSourceMetadata(inputPath As System.String, outDoc As PdfSharp.Pdf.PdfDocument)
        ' Copy metadata from source
        Try
            Using srcDoc As PdfSharp.Pdf.PdfDocument = PdfSharp.Pdf.IO.PdfReader.Open(inputPath, PdfSharp.Pdf.IO.PdfDocumentOpenMode.InformationOnly)
                CopyPdfMetadata(srcDoc, outDoc)
            End Using
        Catch
        End Try
    End Sub

    Private Shared Sub AppendFlattenPage(outDoc As PdfSharp.Pdf.PdfDocument, netStream As System.IO.Stream,
            pageWidthPt As System.Double, pageHeightPt As System.Double)
        Using ms As New System.IO.MemoryStream()
            netStream.CopyTo(ms)
            ms.Position = 0

            Using bmp As New System.Drawing.Bitmap(ms)
                Using jpegMs As New System.IO.MemoryStream()
                    Dim jpegEncoder As System.Drawing.Imaging.ImageCodecInfo = GetJpegEncoder()
                    If jpegEncoder IsNot Nothing Then
                        Using encoderParams As New System.Drawing.Imaging.EncoderParameters(1)
                            encoderParams.Param(0) = New System.Drawing.Imaging.EncoderParameter(
                                System.Drawing.Imaging.Encoder.Quality, 85L)
                            bmp.Save(jpegMs, jpegEncoder, encoderParams)
                        End Using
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
    End Sub
#End If

    ''' <summary>
    ''' Rasterizes a PDF to an image-only PDF via PdfiumViewer.
    ''' Used as fallback if Windows.Data.Pdf is unavailable (pre-Windows 10).
    ''' </summary>
    Private Shared Function FlattenPdfToImageOnlyViaPdfium(inputPath As String, outputPath As String,
                                                      Optional dpi As Integer = 200,
                                                      Optional metadataSourcePath As String = Nothing,
                                                      Optional token As System.Threading.CancellationToken = Nothing) As System.Int32

        EnsureConversionPdfiumLoaded()

        Using pdf As PdfiumViewer.PdfDocument = PdfiumViewer.PdfDocument.Load(inputPath),
              outDoc As New PdfSharp.Pdf.PdfDocument()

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
                    token.ThrowIfCancellationRequested()
                    Dim outPage As PdfSharp.Pdf.PdfPage = outDoc.AddPage()
                    outPage.Width = PdfSharp.Drawing.XUnit.FromPoint(sizePt.Width)
                    outPage.Height = PdfSharp.Drawing.XUnit.FromPoint(sizePt.Height)

                    Using ms As New System.IO.MemoryStream()
                        Dim jpegEncoder As System.Drawing.Imaging.ImageCodecInfo = GetJpegEncoder()
                        If jpegEncoder IsNot Nothing Then
                            Using encoderParams As New System.Drawing.Imaging.EncoderParameters(1)
                                encoderParams.Param(0) = New System.Drawing.Imaging.EncoderParameter(
                                    System.Drawing.Imaging.Encoder.Quality, 85L)
                                rendered.Save(ms, jpegEncoder, encoderParams)
                            End Using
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

            token.ThrowIfCancellationRequested()
            If outDoc.PageCount <> pdf.PageCount Then Throw New System.IO.InvalidDataException("PDFium page count mismatch.")
            outDoc.Save(outputPath)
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
