' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: PdfVisualCheck.vb
' Purpose:
'   Compares the graphics retained in source and translated PDF pages.
'
' Architecture:
'   Renders graphics-only comparison copies and records material pixel differences in the
'   validation review.
' =============================================================================

Option Explicit On
Option Strict On
Option Infer On

Imports System.Linq

Namespace Agents
    Partial Public NotInheritable Class PdfFileTranslation
        ' Some copiers paint selectable text, then cover it with a full-page scan.
        ' Probe only image-backed candidates. Removing visible digital text must alter
        ' the rendered page; if both renders are identical the text layer is occluded.
        Private Shared Async Function CoveredScanPagesAsync(path As System.String, original As UglyToad.PdfPig.PdfDocument,
                targets As PdfSharp.Pdf.PdfDocument, cancel As System.Action, trace As System.Action(Of System.String)) As System.Threading.Tasks.Task(Of System.Collections.Generic.HashSet(Of System.Int32))
            Dim covered As New System.Collections.Generic.HashSet(Of System.Int32)()
#If PDF_LAYOUT_WINRT Then
            Dim candidates As New System.Collections.Generic.List(Of System.Int32)()
            For n As System.Int32 = 1 To original.NumberOfPages
                cancel()
                Dim page = original.GetPage(n)
                Dim target = targets.Pages(n - 1)
                If target.Rotate Mod 360 <> 0 OrElse target.MediaBox.X1 <> 0 OrElse target.MediaBox.Y1 <> 0 OrElse
                    Not page.MediaBox.Bounds.Equals(page.CropBox.Bounds) OrElse target.Elements.ContainsKey("/Annots") Then Continue For
                If Not page.Letters.Any(Function(g) Not IsInvisibleText(g) AndAlso Not System.String.IsNullOrWhiteSpace(g.Value)) Then Continue For
                If page.GetImages().Any(Function(im) System.Math.Min(page.Width, im.Bounds.Right) - System.Math.Max(0.0, im.Bounds.Left) >= page.Width * 0.9 AndAlso
                    System.Math.Min(page.Height, im.Bounds.Top) - System.Math.Max(0.0, im.Bounds.Bottom) >= page.Height * 0.9) Then candidates.Add(n)
            Next
            If candidates.Count = 0 Then Return covered
            Try
                Using copy As New System.IO.MemoryStream(), source = System.IO.File.OpenRead(path)
                    WriteGraphicsCopy(path, candidates, copy, cancel)
                    Using stripped = UglyToad.PdfPig.PdfDocument.Open(copy.ToArray()), a = System.IO.WindowsRuntimeStreamExtensions.AsRandomAccessStream(source), b = System.IO.WindowsRuntimeStreamExtensions.AsRandomAccessStream(copy)
                        Dim full = Await Windows.Data.Pdf.PdfDocument.LoadFromStreamAsync(a)
                        Dim graphicsOnly = Await Windows.Data.Pdf.PdfDocument.LoadFromStreamAsync(b)
                        For Each n In candidates
                            cancel()
                            Dim page = original.GetPage(n)
                            If stripped.GetPage(n).Letters.Any(Function(g) Not IsInvisibleText(g) AndAlso Not System.String.IsNullOrWhiteSpace(g.Value)) Then Continue For
                            Dim factor = System.Math.Min(2.0, 3200.0 / System.Math.Max(page.Width, page.Height))
                            Dim w = CUInt(System.Math.Max(1, System.Math.Ceiling(page.Width * factor)))
                            Dim h = CUInt(System.Math.Max(1, System.Math.Ceiling(page.Height * factor)))
                            Using first = Await RenderPage(full, n, w, h), second = Await RenderPage(graphicsOnly, n, w, h)
                                If first.Size <> second.Size Then Continue For
                                Dim difference = MeasurePixels(first, second, cancel, 0)
                                If difference.Count = 0 Then covered.Add(n)
                                trace($"scan visibility page={n} changedPixels={difference.Count} raster={first.Width}x{first.Height} freshOCR={covered.Contains(n)}")
                            End Using
                        Next
                    End Using
                End Using
            Catch ex As System.Exception When TypeOf ex Is System.IO.IOException OrElse TypeOf ex Is System.ArgumentException OrElse
                TypeOf ex Is System.InvalidOperationException OrElse TypeOf ex Is System.NotSupportedException OrElse TypeOf ex Is System.Runtime.InteropServices.ExternalException
                cancel()
                trace("scan visibility probe incomplete: " & ex.GetType().Name)
            End Try
#Else
            Await System.Threading.Tasks.Task.CompletedTask
#End If
            Return covered
        End Function

        Private Shared Async Function VerifyPagePixels(source As System.String, translated As System.String, cancel As System.Action, review As System.Action(Of System.Int32, System.String), trace As System.Action(Of System.String), scanMasks As System.Collections.Generic.Dictionary(Of System.Int32, System.Collections.Generic.List(Of System.Drawing.RectangleF)),
                scanOriginals As System.Collections.Generic.Dictionary(Of System.Int32, System.Byte())) As System.Threading.Tasks.Task(Of System.String)
#If PDF_LAYOUT_WINRT Then
            Try
                Return Await CompareRenderedPages(source, translated, cancel, review, trace, scanMasks, scanOriginals)
            Catch ex As System.Exception When TypeOf ex Is System.Runtime.InteropServices.ExternalException OrElse
                TypeOf ex Is System.IO.IOException OrElse TypeOf ex Is System.IO.InvalidDataException OrElse
                TypeOf ex Is System.NotSupportedException OrElse TypeOf ex Is System.ArgumentException OrElse
                TypeOf ex Is System.InvalidOperationException OrElse TypeOf ex Is System.FormatException
                ' The caller has already reopened and validated the translated document.
                ' Cancellation and permission changes still propagate to the publication gate.
                cancel()
                trace("Visual check incomplete: " & ex.ToString())
                Return "Visual check incomplete. Please review the appearance of the saved PDF."
            End Try
#Else
            Return "Visual check incomplete in this build. Please review the appearance of the saved PDF."
#End If
        End Function

#If PDF_LAYOUT_WINRT Then
        Private Shared Async Function CompareRenderedPages(source As System.String, translated As System.String, cancel As System.Action, review As System.Action(Of System.Int32, System.String), trace As System.Action(Of System.String), scanMasks As System.Collections.Generic.Dictionary(Of System.Int32, System.Collections.Generic.List(Of System.Drawing.RectangleF)),
                scanOriginals As System.Collections.Generic.Dictionary(Of System.Int32, System.Byte())) As System.Threading.Tasks.Task(Of System.String)
            Dim candidates As New System.Collections.Generic.List(Of System.Int32)()
            Dim rasters As New System.Collections.Generic.Dictionary(Of System.Int32, (Width As System.UInt32, Height As System.UInt32, Scale As System.Double))()
            Using oldStream = System.IO.File.OpenRead(source), newStream = System.IO.File.OpenRead(translated),
                  oldRandom = System.IO.WindowsRuntimeStreamExtensions.AsRandomAccessStream(oldStream),
                  newRandom = System.IO.WindowsRuntimeStreamExtensions.AsRandomAccessStream(newStream)
                Dim oldPdf = Await Windows.Data.Pdf.PdfDocument.LoadFromStreamAsync(oldRandom)
                Dim newPdf = Await Windows.Data.Pdf.PdfDocument.LoadFromStreamAsync(newRandom)
                Using oldText = UglyToad.PdfPig.PdfDocument.Open(source), newText = UglyToad.PdfPig.PdfDocument.Open(translated)
                    For number As System.Int32 = 1 To oldText.NumberOfPages
                        cancel()
                        Dim oldPage = oldText.GetPage(number)
                        Dim newPage = newText.GetPage(number)
                        Dim scale = System.Math.Min(2.0, 3200.0 / System.Math.Max(oldPage.Width, oldPage.Height))
                        Dim width = CUInt(System.Math.Max(1, System.Math.Ceiling(oldPage.Width * scale)))
                        Dim height = CUInt(System.Math.Max(1, System.Math.Ceiling(oldPage.Height * scale)))
                        Using oldImage = Await RenderComparisonSource(oldPdf, number, width, height, oldPage.Width, oldPage.Height, scanOriginals), newImage = Await RenderPage(newPdf, number, width, height)
                            trace(System.FormattableString.Invariant($"layoutdiag v=1 event=compare page={number} requestedPx={width}x{height} originalPx={oldImage.Width}x{oldImage.Height} translatedPx={newImage.Width}x{newImage.Height} maskScaleX={oldImage.Width / oldPage.Width:F4} maskScaleY={oldImage.Height / oldPage.Height:F4} decodedScaleX={oldImage.Width / oldPage.Width:F4} decodedScaleY={oldImage.Height / oldPage.Height:F4}"))
                            If oldImage.Size <> newImage.Size Then
                                review(number, $"Page {number}: rendered dimensions differ ({oldImage.Width}x{oldImage.Height} and {newImage.Width}x{newImage.Height}).")
                                Continue For
                            End If
                            Dim actualWidth = CUInt(oldImage.Width)
                            Dim actualHeight = CUInt(oldImage.Height)
                            Dim actualScale = System.Math.Sqrt((actualWidth / oldPage.Width) * (actualHeight / oldPage.Height))
                            Using oldGraphics = System.Drawing.Graphics.FromImage(oldImage), newGraphics = System.Drawing.Graphics.FromImage(newImage)
                                If scanMasks.ContainsKey(number) Then
                                    For Each area In scanMasks(number)
                                        Dim box = System.Drawing.Rectangle.FromLTRB(CInt(System.Math.Floor(area.Left * actualWidth / oldPage.Width)) - 1,
                                            CInt(System.Math.Floor(area.Top * actualHeight / oldPage.Height)) - 1,
                                            CInt(System.Math.Ceiling(area.Right * actualWidth / oldPage.Width)) + 1,
                                            CInt(System.Math.Ceiling(area.Bottom * actualHeight / oldPage.Height)) + 1)
                                        oldGraphics.FillRectangle(System.Drawing.Brushes.White, box)
                                        newGraphics.FillRectangle(System.Drawing.Brushes.White, box)
                                    Next
                                End If
                                For Each page In {oldPage, newPage}
                                    If scanMasks.ContainsKey(number) AndAlso page Is oldPage Then Continue For
                                    For Each letter In page.Letters
                                        If IsInvisibleText(letter) Then Continue For
                                        Dim rect = letter.GlyphRectangle
                                        Dim x = CInt(System.Math.Floor(rect.Left * actualWidth / page.Width)) - 2
                                        Dim y = CInt(System.Math.Floor((page.Height - rect.Top) * actualHeight / page.Height)) - 2
                                        Dim w = CInt(System.Math.Ceiling(rect.Right * actualWidth / page.Width)) + 2 - x
                                        Dim h = CInt(System.Math.Ceiling((page.Height - rect.Bottom) * actualHeight / page.Height)) + 2 - y
                                        oldGraphics.FillRectangle(System.Drawing.Brushes.White, x, y, w, h)
                                        newGraphics.FillRectangle(System.Drawing.Brushes.White, x, y, w, h)
                                    Next
                                Next
                            End Using
                            Dim delta = MeasurePixels(oldImage, newImage, cancel)
                            If delta.Count > 0 Then
                                trace($"Page {number} masked rendering: {delta.Describe(actualWidth, actualHeight)}")
                                If delta.IsMaterial(actualScale) Then
                                    If scanMasks.ContainsKey(number) Then
                                        Dim raster As System.Byte() = Nothing
                                        If scanOriginals.TryGetValue(number, raster) AndAlso SameScanBackground(newPage, raster, scanMasks(number), cancel, trace) Then
                                            trace($"Page {number}: rendered difference resolved by exact saved scan comparison.")
                                        Else
                                            review(number, $"Page {number}: pixels differ outside the replaced scan text.")
                                        End If
                                        Continue For
                                    End If
                                    candidates.Add(number)
                                    rasters.Add(number, (width, height, actualScale))
                                End If
                            End If
                        End Using
                    Next
                End Using
            End Using
            If candidates.Count > 0 Then
                Using originalBytes As New System.IO.MemoryStream(), translatedBytes As New System.IO.MemoryStream()
                    WriteGraphicsCopy(source, candidates, originalBytes, cancel)
                    WriteGraphicsCopy(translated, candidates, translatedBytes, cancel)
                    Using oldRandom = System.IO.WindowsRuntimeStreamExtensions.AsRandomAccessStream(originalBytes),
                          newRandom = System.IO.WindowsRuntimeStreamExtensions.AsRandomAccessStream(translatedBytes)
                        Dim oldPdf = Await Windows.Data.Pdf.PdfDocument.LoadFromStreamAsync(oldRandom)
                        Dim newPdf = Await Windows.Data.Pdf.PdfDocument.LoadFromStreamAsync(newRandom)
                        For Each number In candidates
                            cancel()
                            Dim raster = rasters(number)
                            Using a = Await RenderPage(oldPdf, number, raster.Width, raster.Height), b = Await RenderPage(newPdf, number, raster.Width, raster.Height)
                                If a.Size <> b.Size Then
                                    review(number, $"Page {number}: graphics comparison rasters have different dimensions.")
                                    Continue For
                                End If
                                Dim delta = MeasurePixels(a, b, cancel)
                                trace($"Page {number} graphics-only rendering: {delta.Describe(CUInt(a.Width), CUInt(a.Height))}")
                                If delta.IsMaterial(raster.Scale) Then
                                    review(number, $"Page {number}: graphics differ after removing text. Inspect images and drawings on this page.")
                                End If
                            End Using
                        Next
                    End Using
                End Using
            End If
            Return "Page rendering checked outside the text."
        End Function

        ' Compare a translated scan against its immutable pre-cleanup raster using the
        ' same PDF image sizing and renderer on both sides. Rendering the original PDF
        ' directly at a different resolution can introduce page-wide resampling noise.
        Private Shared Async Function RenderComparisonSource(original As Windows.Data.Pdf.PdfDocument, number As System.Int32,
                width As System.UInt32, height As System.UInt32, pageWidth As System.Double, pageHeight As System.Double,
                scans As System.Collections.Generic.Dictionary(Of System.Int32, System.Byte())) As System.Threading.Tasks.Task(Of System.Drawing.Bitmap)
            Dim bytes As System.Byte() = Nothing
            If Not scans.TryGetValue(number, bytes) Then Return Await RenderPage(original, number, width, height)
            Using stream As New System.IO.MemoryStream(), reference As New PdfSharp.Pdf.PdfDocument()
                Dim sheet = reference.AddPage()
                sheet.Width = PdfSharp.Drawing.XUnit.FromPoint(pageWidth)
                sheet.Height = PdfSharp.Drawing.XUnit.FromPoint(pageHeight)
                Using png As New System.IO.MemoryStream(bytes, False), src As New System.Drawing.Bitmap(png),
                        rgb = src.Clone(New System.Drawing.Rectangle(0, 0, src.Width, src.Height), System.Drawing.Imaging.PixelFormat.Format24bppRgb),
                        normalized As New System.IO.MemoryStream()
                    rgb.Save(normalized, System.Drawing.Imaging.ImageFormat.Png)
                    normalized.Position = 0
                    Using image = PdfSharp.Drawing.XImage.FromStream(normalized), gfx = PdfSharp.Drawing.XGraphics.FromPdfPage(sheet)
                        gfx.DrawImage(image, 0, 0, pageWidth, pageHeight)
                    End Using
                End Using
                reference.Save(stream, False)
                stream.Position = 0
                Using random = System.IO.WindowsRuntimeStreamExtensions.AsRandomAccessStream(stream)
                    Dim pdf = Await Windows.Data.Pdf.PdfDocument.LoadFromStreamAsync(random)
                    Return Await RenderPage(pdf, 1, width, height)
                End Using
            End Using
        End Function

        Private Shared Async Function RenderPage(pdf As Windows.Data.Pdf.PdfDocument, number As System.Int32, width As System.UInt32, height As System.UInt32) As System.Threading.Tasks.Task(Of System.Drawing.Bitmap)
            Using page = pdf.GetPage(CUInt(number - 1)), stream As New Windows.Storage.Streams.InMemoryRandomAccessStream()
                Dim options As New Windows.Data.Pdf.PdfPageRenderOptions With {.DestinationWidth = width, .DestinationHeight = height, .BitmapEncoderId = Windows.Graphics.Imaging.BitmapEncoder.PngEncoderId}
                Await page.RenderToStreamAsync(stream, options)
                stream.Seek(0)
                Using bytes = System.IO.WindowsRuntimeStreamExtensions.AsStreamForRead(stream), image As New System.Drawing.Bitmap(bytes)
                    Return image.Clone(New System.Drawing.Rectangle(0, 0, image.Width, image.Height), System.Drawing.Imaging.PixelFormat.Format24bppRgb)
                End Using
            End Using
        End Function

        ' Only the private comparison copies omit text. Keep all other operators, their
        ' operands, the active clip and drawing order, using the existing stream reader.
        Private Shared Sub WriteGraphicsCopy(path As System.String, pages As System.Collections.Generic.List(Of System.Int32),
                bytes As System.IO.MemoryStream, cancel As System.Action)
            Using document = PdfSharp.Pdf.IO.PdfReader.Open(path, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Modify),
                  parsed = UglyToad.PdfPig.PdfDocument.Open(path)
                For Each number In pages
                    cancel()
                    Dim page = parsed.GetPage(number)
                    Dim target = document.Pages(number - 1)
                    Dim raw As New OperationSource(target, page)
                    Using content As New System.IO.MemoryStream()
                        For i As System.Int32 = 0 To page.Operations.Count - 1
                            If Not ShowOperator(page.Operations(i).[Operator]) Then raw.Write(i, content)
                        Next
                        SetContents(target, content.ToArray())
                    End Using
                Next
                document.Save(bytes, False)
                bytes.Position = 0
            End Using
        End Sub

#End If

        ' Some renderers resample a full-page image differently on a page
        ' containing text than in an image-only reference PDF. Resolve a material
        ' discrepancy only for a single, unrotated, opaque image plus verified
        ' text. Compare the saved samples on the original OCR grid, without a
        ' contrast allowance, glyph masks or extra padding around changed pixels.
        Private Shared Function SameScanBackground(page As UglyToad.PdfPig.Content.Page, original As System.Byte(),
                masks As System.Collections.Generic.List(Of System.Drawing.RectangleF), cancel As System.Action,
                trace As System.Action(Of System.String)) As System.Boolean
            Try
                cancel()
                Dim images = page.GetImages().ToArray()
                If images.Length <> 1 OrElse page.Paths.Count > 0 Then Return False
                For Each op In page.Operations
                    Select Case op.[Operator]
                        Case "q", "Q", "cm", "gs", "rg", "RG", "g", "G", "Do", "BT", "ET", "Tf", "Td", "Tm", "Tj", "TJ", "Tc", "Tw", "Tz"
                        Case Else
                            trace($"scan grid page={page.Number} unsupported operator={op.[Operator]}")
                            Return False
                    End Select
                Next
                Dim picture = images(0)
                If picture.IsImageMask OrElse picture.MaskImage IsNot Nothing OrElse picture.BitsPerComponent <> 8 Then Return False
                Dim bounds = picture.BoundingBox
                If System.Math.Abs(bounds.BottomLeft.X) > 0.001 OrElse System.Math.Abs(bounds.BottomLeft.Y) > 0.001 OrElse
                    System.Math.Abs(bounds.TopLeft.X) > 0.001 OrElse System.Math.Abs(bounds.TopLeft.Y - page.Height) > 0.001 OrElse
                    System.Math.Abs(bounds.BottomRight.X - page.Width) > 0.001 OrElse System.Math.Abs(bounds.BottomRight.Y) > 0.001 Then Return False
                Dim saved As System.Byte() = Nothing
                If Not picture.TryGetPng(saved) OrElse saved Is Nothing Then Return False
                cancel()
                Using input As New System.IO.MemoryStream(original, False), output As New System.IO.MemoryStream(saved, False),
                        before As New System.Drawing.Bitmap(input), after As New System.Drawing.Bitmap(output)
                    If before.Size <> after.Size OrElse before.Width <> picture.WidthInSamples OrElse before.Height <> picture.HeightInSamples Then Return False
                    Dim sx = before.Width / page.Width
                    Dim sy = before.Height / page.Height
                    Using a = System.Drawing.Graphics.FromImage(before), b = System.Drawing.Graphics.FromImage(after)
                        For Each area In masks
                            Dim box = System.Drawing.Rectangle.FromLTRB(CInt(System.Math.Round(area.Left * sx)), CInt(System.Math.Round(area.Top * sy)),
                                CInt(System.Math.Round(area.Right * sx)), CInt(System.Math.Round(area.Bottom * sy)))
                            a.FillRectangle(System.Drawing.Brushes.White, box)
                            b.FillRectangle(System.Drawing.Brushes.White, box)
                        Next
                    End Using
                    Dim delta = MeasurePixels(before, after, cancel, 0)
                    trace($"scan grid page={page.Number} size={before.Width}x{before.Height} changedOutsideMasks={delta.Count} peak={delta.Peak}")
                    Return delta.Count = 0
                End Using
            Catch ex As System.OperationCanceledException
                Throw
            Catch ex As System.Exception
                cancel()
                trace($"scan grid page={page.Number} unavailable={ex.GetType().Name}")
                Return False
            End Try
        End Function

        Private Class PixelDifference
            Public Count As System.Int32
            Public Peak As System.Int32
            Public TotalContrast As System.Int64
            Public MinX As System.Int32 = System.Int32.MaxValue
            Public MinY As System.Int32 = System.Int32.MaxValue
            Public MaxX As System.Int32
            Public MaxY As System.Int32

            Public Function IsMaterial(scale As System.Double) As System.Boolean
                ' Budget at most one square millimetre of full contrast, or four
                ' square millimetres of noticeable pixels, at the actual render scale.
                Dim pixelsPerMm = scale * 72.0 / 25.4
                Dim area = pixelsPerMm * pixelsPerMm
                Return TotalContrast > 255.0 * area OrElse Count > 4.0 * area
            End Function

            Public Function Describe(width As System.UInt32, height As System.UInt32) As System.String
                If Count = 0 Then Return "no differing pixels."
                Return $"{Count} pixels, peak RGB-channel difference {Peak}/255, bounds [{MinX},{MinY}]-[{MaxX},{MaxY}] from top left, raster {width}x{height}."
            End Function
        End Class

        Private Shared Function MeasurePixels(a As System.Drawing.Bitmap, b As System.Drawing.Bitmap, cancel As System.Action, Optional tolerance As System.Int32 = 3) As PixelDifference
            Dim delta As New PixelDifference()
            Dim rect As New System.Drawing.Rectangle(0, 0, a.Width, a.Height)
            Dim left = a.LockBits(rect, System.Drawing.Imaging.ImageLockMode.ReadOnly, System.Drawing.Imaging.PixelFormat.Format24bppRgb)
            Try
                Dim right = b.LockBits(rect, System.Drawing.Imaging.ImageLockMode.ReadOnly, System.Drawing.Imaging.PixelFormat.Format24bppRgb)
                Try
                    Dim rowA(a.Width * 3 - 1), rowB(a.Width * 3 - 1) As System.Byte
                    For y As System.Int32 = 0 To a.Height - 1
                        If y Mod 128 = 0 Then cancel()
                        System.Runtime.InteropServices.Marshal.Copy(System.IntPtr.Add(left.Scan0, left.Stride * y), rowA, 0, rowA.Length)
                        System.Runtime.InteropServices.Marshal.Copy(System.IntPtr.Add(right.Scan0, right.Stride * y), rowB, 0, rowB.Length)
                        For k As System.Int32 = 0 To rowA.Length - 1 Step 3
                            Dim contrast = System.Math.Max(System.Math.Abs(CInt(rowA(k)) - rowB(k)), System.Math.Max(
                                System.Math.Abs(CInt(rowA(k + 1)) - rowB(k + 1)), System.Math.Abs(CInt(rowA(k + 2)) - rowB(k + 2))))
                            If contrast <= tolerance Then Continue For
                            Dim x = k \ 3
                            delta.Count += 1
                            delta.Peak = System.Math.Max(delta.Peak, contrast)
                            delta.TotalContrast += contrast
                            delta.MinX = System.Math.Min(delta.MinX, x)
                            delta.MaxX = System.Math.Max(delta.MaxX, x)
                            delta.MinY = System.Math.Min(delta.MinY, y)
                            delta.MaxY = y
                        Next
                    Next
                    Return delta
                Finally
                    b.UnlockBits(right)
                End Try
            Finally
                a.UnlockBits(left)
            End Try
        End Function
    End Class
End Namespace
