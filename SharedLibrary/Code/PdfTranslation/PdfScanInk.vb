' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' File: PdfScanInk.vb
' Purpose: isolate graphic ink for Windows OCR and in-place scan translation.
' Pixel roles and source colours live only for the current page.
Option Explicit On
Option Strict On
Option Infer On

Imports System.Linq

Namespace Agents
    Partial Public NotInheritable Class PdfFileTranslation

        ' Wiping is transactional. A conflict is reported before any changes
        ' to the PDF page, so a retry can start with the original raster. Never
        ' repeat the translation request or publish an incomplete result.
        Private Shared Function PaintCheckedScan(bitmap As System.Drawing.Bitmap, page As System.Int32,
                source As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout), document As PdfSharp.Pdf.PdfDocument,
                rows As System.Collections.Generic.List(Of ScanRow), answers As System.Collections.Generic.List(Of System.String),
                positions As System.Collections.Generic.List(Of PaintedLine), mask As System.Collections.Generic.List(Of System.Drawing.RectangleF),
                cancel As System.Action, trace As System.Action(Of System.String), layer As ScanInkLayer,
                retained As System.Collections.Generic.List(Of RetainedScanLine), review As System.Action(Of System.Int32, System.String)) As System.String
            Dim words = source.SelectMany(Function(line) line.WordBoxes).ToArray()
            Dim conflicts As New System.Collections.Generic.HashSet(Of System.Int32)()
            Dim needsSpace As System.Boolean
            Dim result = PaintScanPage(bitmap, page, words, document, rows, answers, positions, mask, cancel, trace, layer, conflicts, needsSpace)
            If result IsNot Nothing Then Return result
            cancel()
            Using retry = OpenScanRaster(page, New System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout) From {source(0)}, trace)
                If layer IsNot Nothing AndAlso layer.ExtendProtection(rows, conflicts) Then
                    trace($"scan layers page={page} retry=adjacent-ink rows={conflicts.Count}")
                    mask.Clear()
                    conflicts.Clear()
                    layer.WriteAnalysis(retry, False)
                    result = PaintScanPage(retry, page, words, document, rows, answers, positions, mask, cancel, trace, layer, conflicts, needsSpace)
                    If result IsNot Nothing Then Return result
                End If
            End Using

            ' Preserve the entire affected passage when the model has redistributed
            ' its words across lines. The existing review path handles this copy.
            ' Clearing, partitioning, placement and line fitting can reveal
            ' different conflicts. Each retry must retain additional rows.
            For stage As System.Int32 = 1 To 4
                Dim passages = conflicts.Select(Function(i) rows(i).Passage).Where(Function(id) id > 0).ToArray()
                For i As System.Int32 = 0 To rows.Count - 1
                    If Not conflicts.Contains(i) AndAlso Not passages.Contains(rows(i).Passage) Then Continue For
                    Dim location As New RetainedScanLine With {.Page = page, .Number = rows(i).Number,
                        .Region = ReviewRegion(rows(i)), .NeedsSpace = needsSpace}
                    retained.Add(location)
                    review(page, "Original retained for review at " & location.ToString())
                    rows(i).Passage = 0
                    answers(i) = rows(i).Source
                Next
                cancel()
                mask.Clear()
                conflicts.Clear()
                Using copy = OpenScanRaster(page, New System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout) From {source(0)}, trace)
                    If layer IsNot Nothing Then layer.WriteAnalysis(copy, False)
                    result = PaintScanPage(copy, page, words, document, rows, answers, positions, mask, cancel, trace, layer, conflicts, needsSpace)
                End Using
                If result IsNot Nothing Then Return result
            Next
            Throw New System.IO.InvalidDataException($"Page {page}: unable to isolate OCR lines " &
                System.String.Join(", ", conflicts.Select(Function(index) rows(index).Number)) & " for review.")
        End Function


        ' The analysis raster and the published scan have identical coordinates.
        ' Only the former may hide graphic ink. No detected shape is redrawn.
        Private NotInheritable Class ScanInkLayer
            Private Const Mark As System.Byte = 1
            Private Const Rule As System.Byte = 2
            Private Const Tint As System.Byte = 3
            Private Const VisibleRule As System.Byte = 4
            Private Const VisibleMark As System.Byte = 5
            Private Const InSource As System.Byte = 8
            Private ReadOnly width As System.Int32
            Private ReadOnly height As System.Int32
            Private ReadOnly pixels As System.Int32()
            Private ReadOnly roles As System.Byte()
            Private ReadOnly extent As System.Drawing.Rectangle
            Private ReadOnly em As System.Int32
            Private ReadOnly stopCheck As System.Action
            Private ReadOnly tones As New System.Collections.Generic.List(Of System.Collections.Generic.KeyValuePair(Of System.Drawing.Rectangle, System.Int32))()
            Private marks As System.Int32
            Private rules As System.Int32

            Private Sub New(image As System.Drawing.Bitmap, words As System.Drawing.Rectangle(), cancel As System.Action)
                width = image.Width
                height = image.Height
                extent = New System.Drawing.Rectangle(0, 0, width, height)
                stopCheck = cancel
                Dim heights = words.Select(Function(w) w.Height).OrderBy(Function(h) h).ToArray()
                em = System.Math.Max(14, System.Math.Min(120, heights(heights.Length \ 2)))
                pixels = New System.Int32(width * height - 1) {}
                roles = New System.Byte(pixels.Length - 1) {}
                Dim data = image.LockBits(extent, System.Drawing.Imaging.ImageLockMode.ReadOnly, System.Drawing.Imaging.PixelFormat.Format32bppArgb)
                Try
                    For y As System.Int32 = 0 To height - 1
                        System.Runtime.InteropServices.Marshal.Copy(System.IntPtr.Add(data.Scan0, y * data.Stride), pixels, y * width, width)
                    Next
                Finally
                    image.UnlockBits(data)
                End Try
            End Sub

            Private Shared Function Peak(rgb As System.Int32) As System.Int32
                Return System.Math.Max(rgb And 255, System.Math.Max((rgb >> 8) And 255, (rgb >> 16) And 255))
            End Function

            Private Shared Function Low(rgb As System.Int32) As System.Int32
                Return System.Math.Min(rgb And 255, System.Math.Min((rgb >> 8) And 255, (rgb >> 16) And 255))
            End Function

            Private Shared Function Near(a As System.Int32, b As System.Int32, tolerance As System.Int32) As System.Boolean
                Return System.Math.Abs((a And 255) - (b And 255)) <= tolerance AndAlso
                       System.Math.Abs(((a >> 8) And 255) - ((b >> 8) And 255)) <= tolerance AndAlso
                       System.Math.Abs(((a >> 16) And 255) - ((b >> 16) And 255)) <= tolerance
            End Function

            ' Group colour samples at a fraction of the local type height. A mark
            ' needs two-dimensional structure, gaps, and support outside OCR boxes.
            ' A coloured title or a solid shaded cell alone is not such evidence.
            Private Sub DetectMarks(words As System.Drawing.Rectangle())
                Dim tile = System.Math.Max(5, em \ 4)
                Dim cols = (width + tile - 1) \ tile
                Dim rows = (height + tile - 1) \ tile
                Dim counts(cols * rows - 1) As System.Int32
                Dim covered(counts.Length - 1) As System.Boolean
                For Each word In words
                    For y As System.Int32 = word.Top \ tile To (word.Bottom - 1) \ tile
                        For x As System.Int32 = word.Left \ tile To (word.Right - 1) \ tile
                            covered(y * cols + x) = True
                        Next
                    Next
                Next
                For y As System.Int32 = 0 To height - 1 Step 2
                    If (y And 127) = 0 Then stopCheck()
                    For x As System.Int32 = 0 To width - 1 Step 2
                        Dim c = pixels(y * width + x)
                        If Peak(c) - Low(c) >= 30 Then counts((y \ tile) * cols + x \ tile) += 1
                    Next
                Next
                Dim minHits = System.Math.Max(2, tile * tile \ 160)
                Dim queue As New System.Collections.Generic.Queue(Of System.Int32)()
                For start As System.Int32 = 0 To counts.Length - 1
                    If counts(start) < minHits Then Continue For
                    Dim cells As New System.Collections.Generic.List(Of System.Int32)()
                    Dim bounds As System.Drawing.Rectangle = System.Drawing.Rectangle.Empty
                    Dim outside As System.Int32 = 0
                    Dim total As System.Int32 = 0
                    queue.Enqueue(start)
                    counts(start) = -counts(start)
                    While queue.Count > 0
                        Dim k = queue.Dequeue()
                        Dim col = k Mod cols
                        Dim row = k \ cols
                        Dim cell As New System.Drawing.Rectangle(col * tile, row * tile, tile, tile)
                        bounds = If(bounds.IsEmpty, cell, System.Drawing.Rectangle.Union(bounds, cell))
                        cells.Add(k)
                        total -= counts(k)
                        If Not covered(k) Then outside -= counts(k)
                        For cy As System.Int32 = System.Math.Max(0, row - 2) To System.Math.Min(rows - 1, row + 2)
                            For cx As System.Int32 = System.Math.Max(0, col - 2) To System.Math.Min(cols - 1, col + 2)
                                Dim index = cy * cols + cx
                                If counts(index) < minHits Then Continue For
                                queue.Enqueue(index)
                                counts(index) = -counts(index)
                            Next
                        Next
                    End While
                    If bounds.Height < 2 * em OrElse bounds.Width < 1.6 * em OrElse bounds.Width > width * 0.48 OrElse
                       bounds.Width > 2.3 * bounds.Height OrElse bounds.Height > 2.3 * bounds.Width OrElse
                       outside < 0.23 * total OrElse 4.0 * total > 0.75 * bounds.Width * bounds.Height Then Continue For
                    stopCheck()
                    marks += 1
                    IncludeCaption(bounds, words)
                    ' Include antialiased colour at tile boundaries without
                    ' changing any neighbouring neutral text.
                    Dim fringe = tile
                    ' Only mark chromatic pixels near this cluster. Neutral printing
                    ' crossing it still belongs to the reading layer.
                    For Each k In cells
                        Dim left = (k Mod cols) * tile
                        Dim top = (k \ cols) * tile
                        For y As System.Int32 = System.Math.Max(0, top - fringe) To System.Math.Min(height, top + tile + fringe) - 1
                            For x As System.Int32 = System.Math.Max(0, left - fringe) To System.Math.Min(width, left + tile + fringe) - 1
                                Dim i = y * width + x
                                Dim c = pixels(i)
                                If Peak(c) >= 104 AndAlso Peak(c) - Low(c) >= 9 Then roles(i) = Mark
                            Next
                        Next
                    Next
                Next
            End Sub

            ' Some imprints have a separate, narrow caption. Require the
            ' same ink colour, alignment and size relative to the imprint.
            Private Sub IncludeCaption(bounds As System.Drawing.Rectangle, words As System.Drawing.Rectangle())
                Dim centre = bounds.Left + bounds.Width \ 2
                Dim parts = words.Where(Function(box) box.Top >= bounds.Bottom - em \ 4 AndAlso box.Bottom <= bounds.Bottom + 2 * em AndAlso
                    box.Height <= em AndAlso box.Left >= bounds.Left - em AndAlso box.Right <= bounds.Right + em).ToArray()
                If parts.Length = 0 Then Return
                Dim caption = parts.Aggregate(Function(a, b) System.Drawing.Rectangle.Union(a, b))
                If caption.Height > em OrElse caption.Width > bounds.Width * 1.3 OrElse caption.Width < bounds.Width * 0.45 OrElse
                   System.Math.Abs(caption.Left + caption.Width \ 2 - centre) > bounds.Width * 0.15 Then Return
                caption.Inflate(2, 2)
                caption.Intersect(extent)
                Dim colour = -1
                Dim saturation As System.Int32 = 0
                For y As System.Int32 = caption.Top To caption.Bottom - 1
                    For x As System.Int32 = caption.Left To caption.Right - 1
                        Dim c = pixels(y * width + x)
                        If Peak(c) < 104 Then Return
                        If Peak(c) - Low(c) <= saturation Then Continue For
                        saturation = Peak(c) - Low(c)
                        colour = c
                    Next
                Next
                If saturation < 30 Then Return
                bounds.Intersect(extent)
                Dim matches As System.Int32 = 0
                For y As System.Int32 = bounds.Top To bounds.Bottom - 1 Step 2
                    For x As System.Int32 = bounds.Left To bounds.Right - 1 Step 2
                        If Near(pixels(y * width + x), colour, 18) Then matches += 1
                    Next
                Next
                If matches < em Then Return
                For y As System.Int32 = caption.Top To caption.Bottom - 1
                    For x As System.Int32 = caption.Left To caption.Right - 1
                        Dim i = y * width + x
                        If Peak(pixels(i)) - Low(pixels(i)) >= 9 Then roles(i) = Mark
                    Next
                Next
            End Sub

            ' A monochrome outline can touch the end of a word. Follow its
            ' outer edge only when the same narrow stroke continues through
            ' clear space both above and below the type. Its thickness is
            ' measured away from the crossing.
            Private Sub DetectContours(lines As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout))
                For Each line In lines
                    stopCheck()
                    If line.WordBoxes.Count = 0 Then Continue For
                    For Each direction As System.Int32 In New System.Int32() {-1, 1}
                        Dim box = If(direction < 0, line.WordBoxes.First(), line.WordBoxes.Last())
                        Dim edge = If(direction < 0, box.Left, box.Right - 1)
                        Dim h = System.Math.Min(box.Height, em)
                        Dim pad = CInt(h * 0.36)
                        Dim top = box.Top - pad
                        Dim bottom = box.Bottom + pad
                        If h < 14 OrElse top < 0 OrElse bottom >= height Then Continue For
                        For stepOut As System.Int32 = -h \ 5 To h
                            Dim x = edge + direction * stepOut
                            If x < 2 OrElse x >= width - 2 Then Continue For
                            Dim k = top * width + x
                            If roles(k) <> 0 OrElse Peak(pixels(k)) >= 170 OrElse Peak(pixels(k + direction)) < 200 Then Continue For
                            If TraceContour(box, edge, direction, top, bottom, x, h) Then Exit For
                        Next
                    Next
                Next
            End Sub

            Private Function TraceContour(box As System.Drawing.Rectangle, edge As System.Int32, direction As System.Int32,
                                          top As System.Int32, bottom As System.Int32, x As System.Int32, h As System.Int32) As System.Boolean
                Dim path(bottom - top) As System.Int32
                Dim thickness As New System.Collections.Generic.List(Of System.Int32)()
                Dim nearest = h
                Dim limit = System.Math.Max(3, h \ 5)
                For y As System.Int32 = top To bottom
                    If x < limit + 4 OrElse x >= width - limit - 4 Then Return False
                    Dim found = False
                    For d As System.Int32 = 2 To -2 Step -1
                        Dim i = y * width + x + direction * d
                        If roles(i) <> 0 OrElse Peak(pixels(i)) >= 170 OrElse Peak(pixels(i + direction)) < 170 Then Continue For
                        x += direction * d
                        path(y - top) = i
                        nearest = System.Math.Min(nearest, (x - edge) * direction)
                        If y < box.Top OrElse y >= box.Bottom Then
                            Dim size As System.Int32 = 1
                            While size <= limit AndAlso Peak(pixels(i - size * direction)) < 170
                                size += 1
                            End While
                            If size > limit Then Return False
                            thickness.Add(size)
                        End If
                        found = True
                        Exit For
                    Next
                    If Not found Then Return False
                Next
                If nearest < -0.16 * h OrElse nearest > 0.8 * h Then Return False
                thickness.Sort()
                Dim stroke = thickness.First()
                If stroke < 2 OrElse thickness.Last() > stroke * 1.7 + 1 Then Return False
                For Each index In path
                    For d As System.Int32 = -1 To stroke - 1
                        Dim k = index - d * direction
                        If roles(k) = 0 AndAlso Low(pixels(k)) < 235 Then roles(k) = Mark
                    Next
                Next
                marks += 1
                Return True
            End Function


            ' A light fill is usable paper only if the same shade dominates both
            ' the word area and its surroundings. Preserve each original paper
            ' pixel and use the measured shade only where lettering was removed.
            Private Sub DetectPaper(lines As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout))
                For Each line In lines
                    stopCheck()
                    If line.WordBoxes.Count = 0 Then Continue For
                    Dim box = line.WordBoxes.Aggregate(Function(a, b) System.Drawing.Rectangle.Union(a, b))
                    Dim margin = System.Math.Max(4, System.Math.Min(em \ 3, box.Height \ 3))
                    Dim area = box
                    area.Inflate(margin, margin)
                    area.Intersect(extent)
                    Dim samples As New System.Collections.Generic.List(Of System.Int32)()
                    Dim stepSize = System.Math.Max(2, area.Width \ 60)
                    For y As System.Int32 = area.Top To area.Bottom - 1 Step System.Math.Max(1, area.Height \ 24)
                        For x As System.Int32 = area.Left To area.Right - 1 Step stepSize
                            samples.Add(pixels(y * width + x))
                        Next
                    Next
                    samples.Sort()
                    Dim paper = samples(samples.Count \ 2)
                    If Low(paper) >= 235 OrElse Low(paper) < 165 OrElse Peak(paper) - Low(paper) > 65 OrElse
                       System.Linq.Enumerable.Count(samples, Function(c) Near(c, paper, 9)) < 0.58 * samples.Count Then Continue For
                    Dim inside, outside, insideCount, outsideCount As System.Int32
                    inside = 0 : outside = 0 : insideCount = 0 : outsideCount = 0
                    For y As System.Int32 = area.Top To area.Bottom - 1
                        For x As System.Int32 = area.Left To area.Right - 1
                            Dim i = y * width + x
                            If box.Contains(x, y) Then
                                insideCount += 1
                                If Near(pixels(i), paper, 12) Then inside += 1
                            Else
                                outsideCount += 1
                                If Near(pixels(i), paper, 12) Then outside += 1
                            End If
                        Next
                    Next
                    If inside < 0.42 * insideCount OrElse outside < 0.75 * outsideCount Then Continue For
                    tones.Add(New System.Collections.Generic.KeyValuePair(Of System.Drawing.Rectangle, System.Int32)(area, paper))
                    For y As System.Int32 = area.Top To area.Bottom - 1
                        For x As System.Int32 = area.Left To area.Right - 1
                            Dim i = y * width + x
                            If roles(i) = 0 AndAlso Near(pixels(i), paper, 14) Then roles(i) = Tint
                        Next
                    Next
                Next
            End Sub

            ' Sample a narrow cross-section of a possible straight rule. A
            ' junction with a letter is not evidence for the stroke thickness.
            Private Function ThinStroke(origin As System.Int32, stride As System.Int32, length As System.Int32,
                                        centre As System.Int32, radius As System.Int32, ByRef thickness As System.Int32) As System.Double
                Dim pos = -1
                For d As System.Int32 = 0 To radius
                    If centre + d >= 0 AndAlso centre + d < length AndAlso Peak(pixels(origin + (centre + d) * stride)) < 175 Then
                        pos = centre + d
                        Exit For
                    End If
                    If centre - d >= 0 AndAlso centre - d < length AndAlso Peak(pixels(origin + (centre - d) * stride)) < 175 Then
                        pos = centre - d
                        Exit For
                    End If
                Next
                If pos < 0 Then Return -1
                Dim lo = pos
                Dim hi = pos
                Dim limit = System.Math.Max(3, em \ 6)
                While lo > 0 AndAlso hi - lo < limit AndAlso Peak(pixels(origin + (lo - 1) * stride)) < 175
                    lo -= 1
                End While
                While hi + 1 < length AndAlso hi - lo < limit AndAlso Peak(pixels(origin + (hi + 1) * stride)) < 175
                    hi += 1
                End While
                thickness = hi - lo + 1
                If thickness > limit Then Return -1
                Return (lo + hi) / 2.0
            End Function

            ' Confirm a long, thin path on both sides of short gaps and letter
            ' junctions. Fit its slope on the source grid instead of deskewing
            ' the page. Long strokes are copied back, never synthesized.
            Private Sub DetectRules(vertical As System.Boolean)
                Dim length = If(vertical, height, width)
                Dim depth = If(vertical, width, height)
                Dim stepX = If(vertical, width, 1)
                Dim stepY = If(vertical, 1, width)
                Dim pitch = System.Math.Max(6, em \ 2)
                Dim radius = System.Math.Max(2, CInt(System.Math.Ceiling(pitch * 0.08)))
                Dim budget = 2L * pixels.Length
                For x As System.Int32 = 0 To length - 6 * pitch - 1 Step pitch
                    stopCheck()
                    For y As System.Int32 = 1 To depth - 2
                        Dim index = x * stepX + y * stepY
                        If roles(index) <> 0 OrElse Peak(pixels(index)) >= 175 OrElse Peak(pixels(index - stepY)) < 175 Then Continue For
                        Dim thick As System.Int32
                        Dim first = ThinStroke(x * stepX, stepY, depth, y, 0, thick)
                        If first < 0 Then Continue For
                        Dim second = ThinStroke((x + pitch) * stepX, stepY, depth, CInt(first), radius, thick)
                        If second < 0 OrElse System.Math.Abs(second - first) > radius Then Continue For
                        Dim slope = (second - first) / pitch
                        Dim last = x + pitch
                        Dim count As System.Int32 = 2
                        Dim sumWidth As System.Int32 = thick * 2
                        For u As System.Int32 = x + 2 * pitch To length - 1 Step pitch
                            Dim cy = CInt(first + (u - x) * slope)
                            Dim position = ThinStroke(u * stepX, stepY, depth, cy, 2, thick)
                            If position < 0 OrElse System.Math.Abs(position - cy) > 2.5 Then
                                If u - last > 2 * pitch Then Exit For
                                Continue For
                            End If
                            slope = (position - first) / (u - x)
                            last = u
                            count += 1
                            sumWidth += thick
                        Next
                        If count < 6 OrElse last - x < 6 * pitch OrElse System.Math.Abs(slope) > 0.08 Then Continue For
                        Dim half = (sumWidth / count - 1.0) / 2.0
                        Dim start = x
                        Dim finish = last
                        For Each direction As System.Int32 In New System.Int32() {-1, 1}
                            Dim u = If(direction < 0, x, last)
                            While u >= 0 AndAlso u < length
                                Dim v = CInt(first + (u - x) * slope)
                                If v < 1 OrElse v >= depth - 1 Then Exit While
                                Dim k = u * stepX + v * stepY
                                If Peak(pixels(k)) >= 190 AndAlso Peak(pixels(k - stepY)) >= 190 AndAlso Peak(pixels(k + stepY)) >= 190 Then Exit While
                                If direction < 0 Then start = u Else finish = u
                                u += direction
                            End While
                        Next
                        budget -= finish - start + 1
                        If budget < 0 Then Return
                        Dim support As System.Int32 = 0
                        For u As System.Int32 = start To finish
                            Dim v = CInt(first + (u - x) * slope)
                            If v <= 0 OrElse v >= depth - 1 Then Continue For
                            Dim k = u * stepX + v * stepY
                            If Peak(pixels(k)) < 190 OrElse Peak(pixels(k - stepY)) < 190 OrElse Peak(pixels(k + stepY)) < 190 Then support += 1
                        Next
                        If support < 0.97 * (finish - start + 1) Then Continue For
                        rules += 1
                        For u As System.Int32 = start To finish
                            Dim predicted = first + (u - x) * slope
                            Dim centre = ThinStroke(u * stepX, stepY, depth, CInt(predicted), 1, thick)
                            Dim band = half
                            If centre < 0 OrElse System.Math.Abs(centre - predicted) > 1.5 OrElse thick > sumWidth / count + 2 Then
                                centre = predicted
                            Else
                                band = (thick - 1) / 2.0
                            End If
                            For v As System.Int32 = System.Math.Max(0, CInt(System.Math.Floor(centre - band - 1))) To _
                                                  System.Math.Min(depth - 1, CInt(System.Math.Ceiling(centre + band + 1)))
                                Dim k = u * stepX + v * stepY
                                If roles(k) = 0 AndAlso Low(pixels(k)) < 235 AndAlso
                                   (System.Math.Abs(v - centre) <= band + 0.65 OrElse Peak(pixels(k)) > 100) Then roles(k) = Rule
                            Next
                        Next
                    Next
                Next
            End Sub

            Private Function IntersectsLayer(area As System.Drawing.Rectangle, graphicsOnly As System.Boolean) As System.Boolean
                area.Intersect(extent)
                For y As System.Int32 = area.Top To area.Bottom - 1
                    For x As System.Int32 = area.Left To area.Right - 1
                        Dim role = roles(y * width + x)
                        If role = Mark OrElse (Not graphicsOnly AndAlso role = Rule) Then Return True
                    Next
                Next
                Return False
            End Function

            Private Function MarkOnly(box As System.Drawing.Rectangle) As System.Boolean
                Dim coloured As System.Int32 = 0
                Dim black As System.Int32 = 0
                For y As System.Int32 = box.Top To box.Bottom - 1
                    For x As System.Int32 = box.Left To box.Right - 1
                        Dim i = y * width + x
                        If roles(i) = Mark Then
                            coloured += 1
                        ElseIf roles(i) = 0 AndAlso Peak(pixels(i)) < 140 Then
                            black += 1
                        End If
                    Next
                Next
                Return coloured >= 6 AndAlso black < 0.04 * coloured
            End Function

            ' For reading only, bridge a thin rule where the same dark
            ' stroke continues on both sides. Keep the true scan for output.
            Private Function CrossesStroke(i As System.Int32, stepSize As System.Int32, offset As System.Int32, length As System.Int32) As System.Boolean
                Dim limit = System.Math.Max(5, em \ 5 + 3)
                Dim a As System.Int32 = 1
                Dim b As System.Int32 = 1
                While a <= offset AndAlso a <= limit AndAlso roles(i - a * stepSize) = Rule
                    a += 1
                End While
                If a > offset OrElse a > limit OrElse Peak(pixels(i - a * stepSize)) > 140 Then Return False
                While b < length - offset AndAlso a + b <= limit AndAlso roles(i + b * stepSize) = Rule
                    b += 1
                End While
                Return b < length - offset AndAlso a + b <= limit AndAlso Peak(pixels(i + b * stepSize)) <= 140
            End Function

            Public Function ExtendProtection(rows As System.Collections.Generic.List(Of ScanRow),
                                             conflicts As System.Collections.Generic.HashSet(Of System.Int32)) As System.Boolean
                Dim changed = False
                For Each index In conflicts
                    stopCheck()
                    For Each word In rows(index).Geometry.WordBoxes
                        Dim zone = word
                        zone.Inflate(em \ 4, em \ 5)
                        zone.Intersect(extent)
                        For y As System.Int32 = zone.Top To zone.Bottom - 1
                            For x As System.Int32 = zone.Left To zone.Right - 1
                                Dim i = y * width + x
                                If roles(i) <> VisibleRule AndAlso roles(i) <> VisibleMark Then Continue For
                                roles(i) = If(roles(i) = VisibleRule, Rule, Mark)
                                changed = True
                            Next
                        Next
                    Next
                Next
                Return changed
            End Function

            Public Sub WriteAnalysis(image As System.Drawing.Bitmap, reading As System.Boolean)
                restoreNeeded = True
                Dim data = image.LockBits(extent, System.Drawing.Imaging.ImageLockMode.WriteOnly, System.Drawing.Imaging.PixelFormat.Format32bppArgb)
                Try
                    Dim row(width - 1) As System.Int32
                    For y As System.Int32 = 0 To height - 1
                        If (y And 127) = 0 Then stopCheck()
                        For x As System.Int32 = 0 To width - 1
                            Dim i = y * width + x
                            Dim keep = roles(i) = 0 OrElse roles(i) = VisibleRule OrElse roles(i) = VisibleMark
                            If roles(i) = Rule AndAlso reading Then
                                keep = CrossesStroke(i, width, y, height) OrElse CrossesStroke(i, 1, x, width)
                            End If
                            row(x) = If(keep, pixels(i), -1)
                        Next
                        System.Runtime.InteropServices.Marshal.Copy(row, 0, System.IntPtr.Add(data.Scan0, y * data.Stride), width)
                    Next
                Finally
                    image.UnlockBits(data)
                End Try
            End Sub

            ' A line through a word can turn it into several fragments. Only
            ' join letters with matching runs on both sides of the split and
            ' evidence for a single word at the same position in the new reading.
            Private Shared Function JoinedFragments(line As Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout, terms As System.Text.RegularExpressions.MatchCollection,
                    box As System.Drawing.Rectangle, word As System.String) As System.Boolean
                If word.Length < 6 OrElse Not word.All(Function(c) System.Char.IsLetter(c)) Then Return False
                Dim count As System.Int32 = 0
                Dim letters As System.Int32 = 0
                Dim offset As System.Int32 = 0
                For i As System.Int32 = 0 To terms.Count - 1
                    Dim part = line.WordBoxes(i)
                    If Not box.Contains(part.Left + part.Width \ 2, part.Top + part.Height \ 2) Then Continue For
                    Dim value = terms(i).Value
                    If value.Length < 3 OrElse Not value.All(Function(c) System.Char.IsLetter(c)) Then Return False
                    Dim length = System.Math.Max(3, value.Length - 2)
                    Dim found As System.Int32 = -1
                    For start As System.Int32 = 0 To value.Length - length
                        found = word.IndexOf(value.Substring(start, length), offset, System.StringComparison.OrdinalIgnoreCase)
                        If found >= 0 Then Exit For
                    Next
                    If found < 0 Then Return False
                    offset = found + length
                    count += 1
                    letters += value.Length
                Next
                Return count >= 2 AndAlso word.Length >= letters AndAlso word.Length <= letters * 1.5
            End Function

            ' A second OCR pass can recover the end of a word under an imprint.
            ' It must account for each earlier word at the same position. A token
            ' away from graphic ink, or a token containing digits, must agree.
            ' A different OCR result far from the seal must not invalidate
            ' a verified local reading where the seal touches a word. Keep
            ' unchanged anchors and require coverage of all dark source ink.
            Private Sub RecoverMarkRows(lines As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout),
                    fresh As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout),
                    page As System.Int32, trace As System.Action(Of System.String))
                If marks = 0 OrElse fresh Is Nothing OrElse fresh.Count = 0 Then Return
                Dim verified As New System.Collections.Generic.List(Of System.Drawing.Rectangle)()
                For n As System.Int32 = 0 To lines.Count - 1
                    stopCheck()
                    Dim old = lines(n)
                    Dim boxes = old.WordBoxes
                    If boxes.Count < 3 OrElse Not IntersectsLayer(boxes.Last(), True) Then Continue For
                    Dim anchors = boxes.Count - 1
                    Dim words = System.Text.RegularExpressions.Regex.Matches(old.Text, "\S+")
                    If words.Count <> boxes.Count OrElse words(anchors).Value.Any(Function(ch) System.Char.IsDigit(ch)) Then Continue For
                    Dim matches = fresh.Where(Function(r) r.ReadingRotation = 0 AndAlso r.PixelWidth = width AndAlso r.PixelHeight = height AndAlso
                        r.WordBoxes.Count >= boxes.Count AndAlso r.WordBoxes.Count <= boxes.Count + 2 AndAlso
                        System.Math.Abs(r.Top - old.Top) < em * 0.45 AndAlso System.Math.Abs(r.Left - old.Left) < em * 0.3).ToArray()
                    If matches.Length <> 1 Then Continue For
                    Dim candidate = matches(0)
                    Dim values = System.Text.RegularExpressions.Regex.Matches(candidate.Text, "\S+")
                    If values.Count <> candidate.WordBoxes.Count OrElse candidate.WordBoxes.Any(Function(r) r.IsEmpty OrElse Not extent.Contains(r)) Then Continue For
                    Dim ok = True
                    For i As System.Int32 = 0 To anchors - 1
                        If words(i).Value <> values(i).Value OrElse Not candidate.WordBoxes(i).Contains(boxes(i).Left + boxes(i).Width \ 2,
                            boxes(i).Top + boxes(i).Height \ 2) Then ok = False
                    Next
                    If Not ok Then Continue For
                    Dim tail = candidate.WordBoxes.Skip(anchors).ToArray()
                    If System.Math.Abs(tail(0).Left - boxes.Last().Left) > 0.5 * em OrElse
                       System.Math.Abs(tail.Last().Right - boxes.Last().Right) > 0.55 * em OrElse
                       Not System.Text.RegularExpressions.Regex.IsMatch(candidate.Text.Substring(values(anchors).Index).Trim(), "^[\p{L}\p{M} '’.-]+$") Then Continue For
                    Dim covered = tail.Select(Function(b)
                        b.Inflate(3, 3)
                        Return b
                    End Function).ToArray()
                    Dim zone = boxes.Last()
                    For y As System.Int32 = zone.Top To zone.Bottom - 1
                        For x As System.Int32 = zone.Left To zone.Right - 1
                            Dim k = y * width + x
                            If roles(k) <> 0 OrElse Peak(pixels(k)) >= 145 Then Continue For
                            Dim included = False
                            For Each b In covered
                                If b.Contains(x, y) Then included = True
                            Next
                            If Not included Then ok = False
                        Next
                    Next
                    If Not ok Then Continue For
                    candidate.PagePng = old.PagePng
                    lines(n) = candidate
                    verified.AddRange(candidate.WordBoxes)
                    trace($"scan layers page={page} localReading=verified row={n + 1} anchors={anchors}")
                Next
                If verified.Count = 0 Then Return
                For n As System.Int32 = lines.Count - 1 To 0 Step -1
                    Dim row = lines(n)
                    If row.WordBoxes.Count = 0 OrElse row.WordBoxes.Any(Function(b) b.Height > 0.74 * em) OrElse
                       Not row.WordBoxes.Any(Function(b) IntersectsLayer(b, True)) OrElse
                       row.WordBoxes.Any(Function(b) verified.Contains(b)) Then Continue For
                    Dim owned = True
                    For Each box In row.WordBoxes
                        For y As System.Int32 = box.Top To box.Bottom - 1
                            For x As System.Int32 = box.Left To box.Right - 1
                                Dim k = y * width + x
                                If roles(k) <> 0 OrElse Peak(pixels(k)) >= 145 Then Continue For
                                Dim found = False
                                For Each b In verified
                                    If b.Contains(x, y) Then found = True
                                Next
                                If Not found Then owned = False
                            Next
                        Next
                    Next
                    If owned Then
                        lines.RemoveAt(n)
                        trace($"scan layers page={page} overlappingCaption=preserved")
                    End If
                Next
            End Sub

            Private Function CoversReading(original As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout),
                                           fresh As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout)) As System.Boolean
                If fresh Is Nothing OrElse fresh.Count = 0 Then Return False
                Dim candidates As New System.Collections.Generic.List(Of System.Collections.Generic.KeyValuePair(Of System.Drawing.Rectangle, System.String))()
                For Each line In fresh
                    If line.ReadingRotation <> 0 OrElse line.PixelWidth <> width OrElse line.PixelHeight <> height Then Return False
                    Dim terms = System.Text.RegularExpressions.Regex.Matches(line.Text, "\S+")
                    If terms.Count <> line.WordBoxes.Count Then Return False
                    For i As System.Int32 = 0 To terms.Count - 1
                        Dim box = line.WordBoxes(i)
                        If box.Width <= 0 OrElse box.Height <= 0 OrElse Not extent.Contains(box) Then Return False
                        candidates.Add(New System.Collections.Generic.KeyValuePair(Of System.Drawing.Rectangle, System.String)(box, terms(i).Value))
                    Next
                Next
                If candidates.Count = 0 Then Return False
                For Each line In original
                    stopCheck()
                    Dim terms = System.Text.RegularExpressions.Regex.Matches(line.Text, "\S+")
                    If terms.Count <> line.WordBoxes.Count Then Return False
                    For i As System.Int32 = 0 To terms.Count - 1
                        Dim box = line.WordBoxes(i)
                        If MarkOnly(box) Then Continue For
                        Dim term = terms(i).Value
                        Dim canExtend = Not term.Any(Function(ch) System.Char.IsDigit(ch))
                        Dim found As System.Boolean = False
                        For Each candidate In candidates
                            If Not candidate.Key.Contains(box.Left + box.Width \ 2, box.Top + box.Height \ 2) Then Continue For
                            If System.String.Equals(term, candidate.Value, System.StringComparison.OrdinalIgnoreCase) Then
                                found = True
                                Exit For
                            End If
                            If Not canExtend OrElse candidate.Value.Length <= term.Length OrElse
                               candidate.Value.Any(Function(ch) System.Char.IsDigit(ch)) Then Continue For
                            Dim vicinity = candidate.Key
                            vicinity.Inflate(em \ 5, em \ 6)
                            If Not IntersectsLayer(vicinity, False) Then Continue For
                            If candidate.Value.IndexOf(term, System.StringComparison.OrdinalIgnoreCase) >= 0 OrElse
                               JoinedFragments(line, terms, candidate.Key, candidate.Value) Then
                                found = True
                                Exit For
                            End If
                        Next
                        If Not found Then Return False
                    Next
                Next
                Return True
            End Function

            ' Keep original obstacles outside the source lines during placement.
            ' This prevents the translated column from expanding into a logo.
            Private Sub LimitToSource(image As System.Drawing.Bitmap, lines As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout))
                For Each line In lines
                    If line.WordBoxes.Count = 0 Then Continue For
                    Dim area = line.WordBoxes.Aggregate(Function(a, b) System.Drawing.Rectangle.Union(a, b))
                    area.Inflate(3, 3)
                    area.Intersect(extent)
                    For y As System.Int32 = area.Top To area.Bottom - 1
                        For x As System.Int32 = area.Left To area.Right - 1
                            Dim i = y * width + x
                            If roles(i) = Rule Then roles(i) = Rule Or InSource
                        Next
                    Next
                    For Each box In line.WordBoxes
                        Dim zone = box
                        zone.Inflate(3, 3)
                        zone.Intersect(extent)
                        For y As System.Int32 = zone.Top To zone.Bottom - 1
                            For x As System.Int32 = zone.Left To zone.Right - 1
                                Dim i = y * width + x
                                If roles(i) = Mark Then roles(i) = Mark Or InSource
                            Next
                        Next
                    Next
                Next
                For i As System.Int32 = 0 To roles.Length - 1
                    If roles(i) = Mark Then roles(i) = VisibleMark
                    If roles(i) = Rule Then roles(i) = VisibleRule
                    roles(i) = roles(i) And Not InSource
                Next
                WriteAnalysis(image, False)
            End Sub

            ' After the word wipes, small JPEG remnants can be left next to
            ' a glyph. Exclude ONLY isolated, pale, neutral components from
            ' layout measurements. Unconfirmed paper specks return in Composite.
            Private restoreNeeded As System.Boolean

            ' Reject a fringe classification unless the component is next to ink
            ' that actually disappeared in this wipe. A grey mark merely inside
            ' the OCR rectangle (or any layer protected by the scanner) is not evidence.
            Private Function NearWipedInk(image As System.Drawing.Bitmap, x0 As System.Int32, y0 As System.Int32,
                                          x1 As System.Int32, y1 As System.Int32, distance As System.Int32) As System.Boolean
                Dim removed As System.Int32 = 0
                For y As System.Int32 = System.Math.Max(0, y0 - distance) To System.Math.Min(height - 1, y1 + distance)
                    For x As System.Int32 = System.Math.Max(0, x0 - distance) To System.Math.Min(width - 1, x1 + distance)
                        Dim k = y * width + x
                        If roles(k) <> 0 OrElse Peak(pixels(k)) >= 140 Then Continue For
                        If LightPaper(image.GetPixel(x, y)) Then
                            removed += 1
                            If removed >= 3 Then Return True
                        End If
                    Next
                Next
                Return False
            End Function

            Public Sub MaskResidualSpecks(image As System.Drawing.Bitmap, areas As System.Drawing.Rectangle(),
                                          page As System.Int32, trace As System.Action(Of System.String))
                Dim limit = System.Math.Max(3, System.Math.Min(16, em \ 5))
                Dim seen As New System.Collections.BitArray(pixels.Length)
                Dim component As New System.Collections.Generic.List(Of System.Int32)()
                Dim count As System.Int32 = 0
                Dim fringes As System.Int32 = 0
                Const fringeThreshold As System.Int32 = 175
                For Each area In areas
                    If area.IsEmpty Then Continue For
                    stopCheck()
                    Dim zone = area
                    zone.Inflate(limit, limit)
                    zone.Intersect(extent)
                    Dim oversized = False
                    For y As System.Int32 = zone.Top To zone.Bottom - 1
                        For x As System.Int32 = zone.Left To zone.Right - 1
                            Dim i = y * width + x
                            If seen(i) OrElse roles(i) <> 0 Then Continue For
                            Dim value = Low(pixels(i))
                            If value >= 235 OrElse value < fringeThreshold OrElse LightPaper(image.GetPixel(x, y)) Then Continue For
                            component.Clear()
                            component.Add(i)
                            seen(i) = True
                            Dim x0 = x
                            Dim x1 = x
                            Dim y0 = y
                            Dim y1 = y
                            Dim pos As System.Int32 = 0
                            Dim isolated = True
                            Dim pale = True
                            While pos < component.Count
                                Dim k = component(pos)
                                Dim a = k Mod width
                                Dim b = k \ width
                                pos += 1
                                x0 = System.Math.Min(x0, a)
                                x1 = System.Math.Max(x1, a)
                                y0 = System.Math.Min(y0, b)
                                y1 = System.Math.Max(y1, b)
                                If Low(pixels(k)) < 202 Then pale = False
                                If Peak(pixels(k)) - Low(pixels(k)) > 8 Then isolated = False
                                For v As System.Int32 = System.Math.Max(0, b - 1) To System.Math.Min(height - 1, b + 1)
                                    For u As System.Int32 = System.Math.Max(0, a - 1) To System.Math.Min(width - 1, a + 1)
                                        Dim nextPixel = v * width + u
                                        If LightPaper(image.GetPixel(u, v)) Then Continue For
                                        If seen(nextPixel) Then
                                            If Not component.Contains(nextPixel) Then isolated = False
                                            Continue For
                                        End If
                                        Dim shade = Low(pixels(nextPixel))
                                        If roles(nextPixel) <> 0 OrElse shade < fringeThreshold OrElse shade >= 235 Then
                                            isolated = False
                                        Else
                                            If component.Count > limit * limit Then
                                                trace($"scan paper page={page} retained=large-component ignoredSpecks={count}")
                                                oversized = True
                                                Exit For
                                            End If
                                            component.Add(nextPixel)
                                            seen(nextPixel) = True
                                        End If
                                    Next
                                    If oversized Then Exit For
                                Next
                                If oversized Then Exit While
                            End While
                            If oversized Then Exit For
                            If Not isolated Then Continue For
                            Dim small = x1 - x0 < limit AndAlso y1 - y0 < limit
                            Dim thin = x1 - x0 < 3 * limit AndAlso y1 - y0 < 0.6 * limit
                            Dim faint = pale AndAlso x1 - x0 < 4 * limit AndAlso y1 - y0 < 0.4 * limit
                            If Not small AndAlso Not thin AndAlso Not faint Then Continue For
                            ' Erase only tiny, neutral remnants directly next to a wipe.
                            ' Grain further away and wider hairlines may be discounted
                            ' for placement only. Composite restores their original pixels.
                            Dim fringe = (small OrElse thin) AndAlso NearWipedInk(image, x0, y0, x1, y1, limit)
                            If Not fringe AndAlso Not (small AndAlso pale) AndAlso
                               Not NearWipedInk(image, x0, y0, x1, y1, CInt(System.Math.Ceiling(limit * 1.75))) Then Continue For
                            For Each k In component
                                If Not fringe Then roles(k) = Tint
                                image.SetPixel(k Mod width, k \ width, System.Drawing.Color.White)
                            Next
                            If fringe Then
                                fringes += 1
                            Else
                                restoreNeeded = True
                                count += 1
                            End If
                        Next
                        If oversized Then Exit For
                    Next
                Next
                If count > 0 Then trace($"scan paper page={page} ignoredSpecks={count}")
                If fringes > 0 Then trace($"scan paper page={page} removedFringes={fringes}")
            End Sub

            Public Shared Async Function PrepareAsync(image As System.Drawing.Bitmap, lines As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout),
                    page As System.Int32, token As System.Threading.CancellationToken, cancel As System.Action,
                    trace As System.Action(Of System.String)) As System.Threading.Tasks.Task(Of ScanInkLayer)
                Dim words = lines.SelectMany(Function(item) item.WordBoxes).ToArray()
                If words.Length = 0 Then Return Nothing
                cancel()
                Dim layer As New ScanInkLayer(image, words, cancel)
                layer.DetectMarks(words)
                layer.DetectPaper(lines)
                layer.DetectRules(False)
                layer.DetectRules(True)
                layer.DetectContours(lines)
                If layer.marks = 0 AndAlso layer.rules = 0 AndAlso layer.tones.Count = 0 Then Return layer
                trace($"scan layers page={page} marks={layer.marks} rules={layer.rules} fills={layer.tones.Count}")
                ' A ruling may hide an entire row during the first pass.
                Dim needsReading = layer.rules > 0 OrElse (layer.marks > 0 AndAlso words.Any(Function(box)
                    box.Inflate(layer.em, layer.em \ 4)
                    Return layer.IntersectsLayer(box, True)
                End Function))
                If Not needsReading AndAlso layer.tones.Count = 0 Then Return layer
                If needsReading Then
                    layer.WriteAnalysis(image, True)
                    Dim fresh As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout) = Nothing
                    Try
                        fresh = Await Global.SharedLibrary.SharedLibrary.SharedMethods.ReadTranslationCropAsync(image, token)
                    Catch ex As System.OperationCanceledException
                        Throw
                    Catch ex As System.IO.InvalidDataException
                        trace($"scan layers page={page} secondReading=unavailable")
                    End Try
                    cancel()
                    If layer.CoversReading(lines, fresh) Then
                        Dim original = lines(0).PagePng
                        For Each line In fresh
                            line.PagePng = original
                        Next
                        trace($"scan layers page={page} secondReading=verified rowsBefore={lines.Count} rowsAfter={fresh.Count}")
                        lines.Clear()
                        lines.AddRange(fresh)
                    Else
                        layer.RecoverMarkRows(lines, fresh, page, trace)
                        Dim retained = lines.Where(Function(item) item.WordBoxes.Count = 0 OrElse
                            Not item.WordBoxes.All(Function(box) layer.MarkOnly(box))).ToList()
                        If retained.Count = 0 Then Throw New System.IO.InvalidDataException($"Page {page}: OCR found no separate text outside the graphic.")
                        trace($"scan layers page={page} secondReading=declined retainedRows={retained.Count} graphicRows={lines.Count - retained.Count}")
                        lines.Clear()
                        lines.AddRange(retained)
                    End If
                End If
                layer.LimitToSource(image, lines)
                Return layer
            End Function

            Public Function ProtectedInk(area As System.Drawing.Rectangle) As System.Boolean
                area.Intersect(extent)
                For y As System.Int32 = area.Top To area.Bottom - 1
                    For x As System.Int32 = area.Left To area.Right - 1
                        Dim role = roles(y * width + x)
                        If role <> 0 AndAlso role <> Tint Then Return True
                    Next
                Next
                Return False
            End Function

            Public Function IsPaper(x As System.Int32, y As System.Int32) As System.Boolean
                Return roles(y * width + x) = Tint
            End Function

            ' Allow the descenders of the target language to clear an existing
            ' underline or table border. Never move a line beyond its margin.
            Public Sub FitRules(placements As System.Collections.Generic.List(Of ScanPlacement), measure As PdfSharp.Drawing.XGraphics,
                                sx As System.Double, sy As System.Double, page As System.Int32, trace As System.Action(Of System.String))
                If rules = 0 Then Return
                For Each item In placements
                    stopCheck()
                    If item.Leader IsNot Nothing OrElse item.EndMark IsNot Nothing Then Continue For
                    Dim box = item.Area
                    Dim advance = measure.MeasureString(item.Text, item.Typeface).Width * item.Ratio
                    Dim baseline = (box.Bottom - box.Height * 0.13 - item.BaselineLift) * sy
                    ' A vertical rule close to the left edge can cut into the
                    ' first glyph. Allow only a small inset within reserved space.
                    Dim left = System.Math.Max(0, box.Left - 3)
                    Dim limit = System.Math.Min(width, box.Left + box.Height \ 3)
                    Dim inset = box.Left
                    Dim hits As System.Int32 = 0
                    For y As System.Int32 = System.Math.Max(0, box.Top) To System.Math.Min(height, box.Bottom) - 1
                        For x As System.Int32 = limit - 1 To left Step -1
                            Dim role = roles(y * width + x)
                            If role <> Rule AndAlso role <> VisibleRule Then Continue For
                            hits += 1
                            inset = System.Math.Max(inset, x + 1 + CInt(System.Math.Ceiling(0.65 / sx)))
                            Exit For
                        Next
                    Next
                    If hits >= 0.7 * box.Height AndAlso inset > box.Left AndAlso inset + advance / sx <= item.Right Then
                        trace($"scan layers page={page} row={item.Number} insetPx={inset - box.Left}")
                        box = System.Drawing.Rectangle.FromLTRB(inset, box.Top, System.Math.Max(inset, box.Right), box.Bottom)
                        item.Area = box
                    End If
                    Dim fitted = FitBaseline(box, advance, item.Typeface.Size, sx, sy, baseline)
                    If fitted < baseline Then
                        item.BaselineLift += (baseline - fitted) / sy
                        trace($"scan layers page={page} row={item.Number} raisedPx={CInt(item.BaselineLift)}")
                    End If
                Next
            End Sub

            Private Function FitBaseline(area As System.Drawing.Rectangle, advance As System.Double, fontSize As System.Double,
                                        sx As System.Double, sy As System.Double, baseline As System.Double) As System.Double
                Dim right = System.Math.Min(width, area.Left + CInt(System.Math.Ceiling(advance / sx)))
                Dim first = System.Math.Max(0, area.Top + CInt(area.Height * 0.76))
                Dim last = System.Math.Min(height - 1, CInt(System.Math.Ceiling((baseline + 0.24 * fontSize + 0.75) / sy)))
                Dim edge = last + 1
                Dim hits As System.Int32 = 0
                For x As System.Int32 = System.Math.Max(0, area.Left) To right - 1
                    For y As System.Int32 = first To last
                        Dim role = roles(y * width + x)
                        If role <> Rule AndAlso role <> VisibleRule Then Continue For
                        edge = System.Math.Min(edge, y)
                        hits += 1
                        Exit For
                    Next
                Next
                If hits < System.Math.Max(4, System.Math.Min(em, (right - area.Left) * 0.4)) Then Return baseline
                Dim desired = edge * sy - fontSize * 0.23 - 0.65
                Return System.Math.Min(baseline, System.Math.Max(desired, area.Top * sy + fontSize * 0.78 - InkMargin))
            End Function

            Public Sub Composite(image As System.Drawing.Bitmap, page As System.Int32, trace As System.Action(Of System.String))
                If Not restoreNeeded Then Return
                Dim data = image.LockBits(extent, System.Drawing.Imaging.ImageLockMode.ReadWrite, System.Drawing.Imaging.PixelFormat.Format32bppArgb)
                Dim restored As System.Int32 = 0
                Try
                    Dim row(width - 1) As System.Int32
                    For y As System.Int32 = 0 To height - 1
                        If (y And 127) = 0 Then stopCheck()
                        Dim address = System.IntPtr.Add(data.Scan0, y * data.Stride)
                        System.Runtime.InteropServices.Marshal.Copy(address, row, 0, width)
                        For Each tone In tones
                            Dim box = tone.Key
                            If y < box.Top OrElse y >= box.Bottom Then Continue For
                            For x As System.Int32 = box.Left To box.Right - 1
                                Dim i = y * width + x
                                If roles(i) = 0 AndAlso Low(row(x)) >= 235 AndAlso Low(pixels(i)) < 235 Then row(x) = tone.Value
                            Next
                        Next
                        For x As System.Int32 = 0 To width - 1
                            Dim i = y * width + x
                            ' A word wipe can extend past the nominal OCR box and
                            ' reach the visible fringe of a protected stamp or rule.
                            If roles(i) = 0 Then Continue For
                            row(x) = pixels(i)
                            restored += 1
                        Next
                        System.Runtime.InteropServices.Marshal.Copy(row, 0, address, width)
                    Next
                Finally
                    image.UnlockBits(data)
                End Try
                trace($"scan layers page={page} restoredPixels={restored}")
            End Sub
        End Class
    End Class
End Namespace
