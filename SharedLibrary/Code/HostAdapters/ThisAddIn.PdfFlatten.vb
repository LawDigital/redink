' Part of "Red Ink for Word / Excel / Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: ThisAddIn.PdfFlatten.vb
' Purpose: Render PDFs for conversion, OCR, redaction, stamping and overlays.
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

    ' This signature is also used by the shared agent page renderer.
    Private Shared Function FlattenPdfToImageOnly(inputPath As System.String, outputPath As System.String,
            Optional dpi As System.Int32 = 200, Optional token As System.Threading.CancellationToken = Nothing,
            Optional renderDetails As System.Action(Of System.String) = Nothing) As System.Int32
        If dpi < 72 OrElse dpi > 600 Then Throw New System.ArgumentOutOfRangeException(NameOf(dpi))
        Dim count As System.Int32
        Try
            token.ThrowIfCancellationRequested()
            renderDetails?.Invoke($"Flattening PDF at {dpi} DPI with Windows.Data.Pdf.")
            Using pdf = RenderWindowsPdfDocument(inputPath, dpi, token, count)
                CopyFlattenSourceMetadata(inputPath, pdf)
                SaveRenderedPdf(pdf, outputPath, token)
            End Using
        Catch ex As System.OperationCanceledException
            Throw
        Catch ex As System.Exception
            Dim message As System.String = "Windows PDF conversion failed. " & ex.Message
            System.Diagnostics.Debug.WriteLine(message)
            renderDetails?.Invoke(message)
            Throw
        End Try
        renderDetails?.Invoke($"Renderer: Windows.Data.Pdf. Pages: {count}.")
        Return count
    End Function

    ' The worker only builds an in-memory document. Its caller owns the result and all output paths.
    ' For stamping, return the real page count even when only the first page is rasterized.
    Private Shared Function RenderWindowsPdfDocument(inputPath As System.String, dpi As System.Int32,
            token As System.Threading.CancellationToken, ByRef sourcePageCount As System.Int32,
            Optional firstPageOnly As System.Boolean = False) As PdfSharp.Pdf.PdfDocument
        If dpi < 1 Then Throw New System.ArgumentOutOfRangeException(NameOf(dpi))
        token.ThrowIfCancellationRequested()
        sourcePageCount = 0
        Const idleSeconds As System.Int32 = 60
        Dim deadline = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(token)
        ' The VSTO assembly captures only managed framework types. Keep WinRT awaiters in SharedLibrary.
        Dim document As New PdfSharp.Pdf.PdfDocument()
        Dim transferred As System.Boolean = False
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
                End Sub
            Dim appendPage As System.Action(Of System.IO.Stream, System.Double, System.Double) =
                Sub(png, width, height) AppendFlattenPage(document, png, width, height)
            Dim render As System.Func(Of System.Threading.Tasks.Task) =
                Function() Global.SharedLibrary.SharedLibrary.SharedMethods.RenderWindowsPdfPagesAsync(
                    inputPath, dpi, mark, opened, AddressOf CheckFlattenPageSize, appendPage, deadline.Token, firstPageOnly)
            work = System.Threading.Tasks.Task.Run(render, deadline.Token)
            System.Threading.Tasks.Task.WaitAny(New System.Threading.Tasks.Task() {work}, System.Threading.Timeout.Infinite, deadline.Token)
            deadline.CancelAfter(System.Threading.Timeout.Infinite)
            deadline.Token.ThrowIfCancellationRequested()
            work.GetAwaiter().GetResult()
            token.ThrowIfCancellationRequested()
            If expectedPages < 1 OrElse document.PageCount <> If(firstPageOnly, 1, expectedPages) Then
                Throw New System.IO.InvalidDataException("Windows PDF page count mismatch.")
            End If
            sourcePageCount = expectedPages
            transferred = True
            Return document
        Catch ex As System.OperationCanceledException When deadline.IsCancellationRequested AndAlso Not token.IsCancellationRequested
            Throw New System.TimeoutException($"No Windows.Data.Pdf progress for {idleSeconds} seconds while {System.Threading.Volatile.Read(phase)}.", ex)
        Catch ex As System.OperationCanceledException When token.IsCancellationRequested
            Throw
        Catch ex As System.Exception
            token.ThrowIfCancellationRequested()
            Throw New System.InvalidOperationException("Windows could not render the PDF while " &
                System.Threading.Volatile.Read(phase) & ". " & ex.Message, ex)
        Finally
            ' Some native operations finish after cancellation. Release their state only then.
            Dim release As System.Action(Of System.Threading.Tasks.Task) =
                Sub(finished)
                    If finished IsNot Nothing AndAlso finished.IsFaulted Then
                        Dim observed = finished.Exception
                        System.Diagnostics.Debug.WriteLine(observed)
                    End If
                    If Not transferred Then document.Dispose()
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

    ' Stage the full file next to its destination. A timeout, cancelled write or failed save
    ' must leave the previous destination intact.
    Private Shared Sub SaveRenderedPdf(document As PdfSharp.Pdf.PdfDocument, outputPath As System.String,
                                       Optional token As System.Threading.CancellationToken = Nothing)
        token.ThrowIfCancellationRequested()
        If document.PageCount < 1 Then Throw New System.IO.InvalidDataException("No rendered pages to save.")
        Dim destination = System.IO.Path.GetFullPath(outputPath)
        Dim stage = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(destination), System.IO.Path.GetRandomFileName())
        Dim pending As System.Boolean = False
        Try
            Using output As New System.IO.FileStream(stage, System.IO.FileMode.CreateNew, System.IO.FileAccess.Write, System.IO.FileShare.None)
                pending = True
                document.Save(output, False)
                If output.Length = 0 Then Throw New System.IO.InvalidDataException("The rendered PDF is empty.")
            End Using
            token.ThrowIfCancellationRequested()
            If System.IO.File.Exists(destination) Then
                System.IO.File.Replace(stage, destination, Nothing)
            Else
                System.IO.File.Move(stage, destination)
            End If
            pending = False
        Finally
            If pending Then
                Try
                    System.IO.File.Delete(stage)
                Catch cleanup As System.Exception
                    System.Diagnostics.Debug.WriteLine("Cannot remove staged PDF. " & cleanup.Message)
                End Try
            End If
        End Try
    End Sub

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
