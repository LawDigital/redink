' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: PdfScanTypography.vb
' Purpose:
'   Derives scan typography from the visible ink and checks ambiguous digit groups.
'
' Architecture:
'   Measures repeated line spacing and stroke widths before scan cleanup. Cross-checks
'   numeric separator candidates against both the hidden OCR and the rendered glyphs.
' =============================================================================

Option Explicit On
Option Strict On
Option Infer On

Imports System.Linq

Namespace Agents
    Partial Public NotInheritable Class PdfFileTranslation
        Private Shared Function Middle(values As System.Collections.Generic.IEnumerable(Of System.Double)) As System.Double
            Dim sorted = values.OrderBy(Function(v) v).ToArray()
            If sorted.Length = 0 Then Return 0
            Return (sorted((sorted.Length - 1) \ 2) + sorted(sorted.Length \ 2)) / 2
        End Function

        ' A gap in justified type can make OCR emit a separate one-word line.
        ' Verify a terminal OCR split against the spacing of this row and a fresh
        ' reading of the scan across the join. Use the final word as a local
        ' baseline reference so a slight page skew does not displace the tail.
        Private Shared Async Function ConfirmScanTailAsync(row As Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout,
                fragment As Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout, bitmap As System.Drawing.Bitmap,
                token As System.Threading.CancellationToken, allowShort As System.Boolean) As System.Threading.Tasks.Task(Of System.Boolean)
            Dim words = row.WordBoxes
            Dim terms = System.Text.RegularExpressions.Regex.Matches(row.Text, "\S+")
            Dim tails = System.Text.RegularExpressions.Regex.Matches(fragment.Text, "\S+")
            If words.Count < If(allowShort, 2, 4) OrElse words.Count <> terms.Count OrElse tails.Count <> fragment.WordBoxes.Count OrElse
                Not System.Text.RegularExpressions.Regex.IsMatch(fragment.Text, "\p{L}") Then Return False
            Dim anchor = words.Last()
            Dim first = fragment.WordBoxes(0)
            Dim h = System.Math.Max(anchor.Height, first.Height)
            Dim gap = first.Left - anchor.Right
            Dim spaces = System.Linq.Enumerable.Range(1, words.Count - 1).
                Select(Function(i) CDbl(words(i).Left - words(i - 1).Right)).ToArray()
            If spaces.Any(Function(space) space < 0) OrElse gap < 0 OrElse gap > h OrElse
                gap > Middle(spaces) * 1.5 + 2 OrElse
                System.Math.Abs(anchor.Bottom - first.Bottom) > 0.4 * h Then Return False
            Dim anchorCount = If(allowShort AndAlso words.Count < 4, 2, 1)
            Dim expected = words.Skip(words.Count - anchorCount).Concat(fragment.WordBoxes).ToArray()
            Dim area = expected.Aggregate(Function(a, b) System.Drawing.Rectangle.Union(a, b))
            If anchorCount = 2 Then
                area = System.Drawing.Rectangle.FromLTRB(area.Left - h \ 6, area.Top - h \ 5, area.Right + h \ 5, area.Bottom + h \ 5)
            Else
                area.Inflate(System.Math.Max(2, h \ 8), System.Math.Max(2, h \ 8))
            End If
            area.Intersect(New System.Drawing.Rectangle(0, 0, bitmap.Width, bitmap.Height))
            If area.IsEmpty Then Return False
            Using crop = bitmap.Clone(area, System.Drawing.Imaging.PixelFormat.Format24bppRgb)
                Dim readings = Await Global.SharedLibrary.SharedLibrary.SharedMethods.ReadTranslationCropAsync(crop, token)
                If readings.Count <> 1 Then Return False
                Dim reading = readings(0)
                Dim values = System.Text.RegularExpressions.Regex.Matches(reading.Text, "\S+")
                If reading.PixelWidth <> crop.Width OrElse reading.PixelHeight <> crop.Height OrElse
                    values.Count <> expected.Length OrElse reading.WordBoxes.Count <> expected.Length Then Return False
                For i As System.Int32 = 0 To expected.Length - 1
                    Dim value = If(i < anchorCount, terms(terms.Count - anchorCount + i).Value, tails(i - anchorCount).Value)
                    Dim box = reading.WordBoxes(i)
                    box.Offset(area.Location)
                    Dim overlap = System.Drawing.Rectangle.Intersect(box, expected(i))
                    If Not System.String.Equals(values(i).Value, value, System.StringComparison.Ordinal) OrElse
                        overlap.Width * overlap.Height < 0.55 * System.Math.Max(box.Width * box.Height, expected(i).Width * expected(i).Height) Then Return False
                Next
                Return True
            End Using
        End Function

        ' Justified prose can yield the same split even when the crop is read again.
        ' Require a locally regular run and a second long line with the same margins.
        Private Shared Function ContinuesJustifiedLine(row As Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout,
                tail As System.Drawing.Rectangle, lines As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout)) As System.Boolean
            Dim words = row.WordBoxes
            If words.Count < 5 Then Return False
            Dim last = words.Last()
            Dim h = System.Math.Max(last.Height, tail.Height)
            Dim gap = tail.Left - last.Right
            If gap <= 0 OrElse gap > h OrElse System.Math.Abs(tail.Bottom - last.Bottom) > 0.42 * h OrElse
                tail.Right - words(0).Left < 14 * h Then Return False
            Dim spaces = System.Linq.Enumerable.Range(1, words.Count - 1).Select(Function(i) CDbl(words(i).Left - words(i - 1).Right)).ToArray()
            Dim typical = Middle(spaces)
            If typical <= 0 OrElse spaces.Any(Function(v) v < 0 OrElse v > 1.5 * h) OrElse
                System.Math.Abs(gap - typical) > System.Math.Max(2, 0.28 * typical) OrElse
                spaces.Count(Function(v) System.Math.Abs(v - typical) <= System.Math.Max(2, 0.28 * typical)) < spaces.Length * 0.7 Then Return False
            For Each peer In lines
                If peer Is row OrElse peer.WordBoxes.Count < 5 OrElse System.Math.Abs(peer.Left - row.Left) > 0.6 * h Then Continue For
                Dim dy = System.Math.Abs(peer.Top - row.Top)
                If dy < h * 0.85 OrElse dy > h * 2.6 Then Continue For
                Dim endBox = peer.WordBoxes.Last()
                If System.Math.Abs(endBox.Right - tail.Right) <= 0.35 * h Then Return True
                ' The neighbouring line can itself still have a detached final word.
                If lines.Any(Function(other) other.WordBoxes.Count = 1 AndAlso
                    System.Math.Abs(other.WordBoxes(0).Bottom - endBox.Bottom) <= 0.42 * h AndAlso
                    other.Left >= endBox.Right AndAlso other.Left - endBox.Right <= h AndAlso
                    System.Math.Abs(other.WordBoxes(0).Right - tail.Right) <= 0.35 * h) Then Return True
            Next
            Return False
        End Function

        ' A word box can cut through antialiasing or scan dust. Keep the strict
        ' empty-gap path, but let a nearly empty seam reach the OCR/layout checks.
        Private Shared Function ScanFragmentSeam(bitmap As System.Drawing.Bitmap, gap As System.Drawing.Rectangle,
                ByRef inkCount As System.Int32, ByRef centralInk As System.Int32) As System.Boolean
            If gap.Width <= 0 Then Return True
            Dim edge = System.Math.Min(gap.Width \ 5, System.Math.Max(1, gap.Height \ 10))
            Dim centralBudget = System.Math.Max(1, gap.Height \ 14)
            Dim budget = System.Math.Max(centralBudget, gap.Width * gap.Height \ 16)
            Dim columnLimit = System.Math.Max(2, gap.Height \ 3)
            Dim eligible = True
            For x As System.Int32 = gap.Left To gap.Right - 1
                Dim columnInk As System.Int32 = 0
                For y As System.Int32 = gap.Top To gap.Bottom - 1
                    If LightPaper(bitmap.GetPixel(x, y)) Then Continue For
                    inkCount += 1
                    columnInk += 1
                    If x >= gap.Left + edge AndAlso x < gap.Right - edge Then centralInk += 1
                Next
                If columnInk > columnLimit Then eligible = False
            Next
            Return eligible AndAlso centralInk <= centralBudget AndAlso inkCount <= budget
        End Function

        ' Join inline fragments before translation assigns an independent text slot.
        ' Windows can segment a widely justified line into separate cells.
        ' Require a repeated column, consistent word gaps and independent
        ' text crossing each proposed seam. Keep columns and list labels apart.
        Private Shared Sub JoinJustifiedScanLines(lines As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout),
               bitmap As System.Drawing.Bitmap, cancel As System.Action, trace As System.Action(Of System.String))
            Dim heights = lines.Where(Function(item) item.Height > 0).Select(Function(item) item.Height).ToArray()
            Dim h = Middle(heights)
            If h <= 0 Then Return
            For Each seed In lines.Where(Function(l) l.WordBoxes.Count > 0 AndAlso l.WordBoxes.Count < 5).ToArray()
                cancel()
                If Not lines.Contains(seed) Then Continue For
                Dim centre = seed.Top + seed.Height / 2
                Dim pieces = lines.Where(Function(l) l.WordBoxes.Count > 0 AndAlso
                    System.Math.Abs(l.Top + l.Height / 2 - centre) < 0.38 * h).OrderBy(Function(l) l.Left).ToArray()
                If pieces.Length < 2 OrElse pieces(0) IsNot seed OrElse
                   pieces.Any(Function(l) ScanPrefix(l.Text.Trim()).Success OrElse
                              l.WordBoxes.Count <> System.Text.RegularExpressions.Regex.Matches(l.Text, "\S+").Count) Then Continue For
                Dim words = pieces.SelectMany(Function(l) l.WordBoxes).ToList()
                If words.Count < 5 OrElse words.Last().Right - words(0).Left < 15 * h Then Continue For
                Dim peers = lines.Where(Function(l) l.WordBoxes.Count >= 5 AndAlso System.Math.Abs(l.Top - seed.Top) >= 0.65 * h AndAlso
                    System.Math.Abs(l.Top - seed.Top) < 5 * h AndAlso System.Math.Abs(l.Left - words(0).Left) < 0.5 * h AndAlso
                    System.Math.Abs(l.WordBoxes.Last().Right - words.Last().Right) < 0.6 * h).ToArray()
                If peers.Length < 2 Then Continue For
                Dim gaps = System.Linq.Enumerable.Range(1, words.Count - 1).Select(Function(i) CDbl(words(i).Left - words(i - 1).Right)).ToArray()
                Dim standard = Middle(gaps)
                If standard <= 0 OrElse standard > 3.0 * h OrElse gaps.Any(Function(g) g < 0 OrElse g > 3.1 * h) Then Continue For
                Dim valid = True
                For j As System.Int32 = 1 To pieces.Length - 1
                    Dim left = pieces(j - 1).WordBoxes.Last().Right
                    Dim right = pieces(j).WordBoxes.First().Left
                    Dim mid = (left + right) \ 2
                    If right - left > System.Math.Max(h, standard * 1.45) OrElse
                       Not peers.Any(Function(p) p.WordBoxes.Any(Function(b) b.Left < mid AndAlso b.Right > mid)) Then
                        valid = False
                        Exit For
                    End If
                    Dim gap = System.Drawing.Rectangle.FromLTRB(left, words.Min(Function(b) b.Top), right, words.Max(Function(b) b.Bottom))
                    Dim ink, middleInk As System.Int32
                    ink = 0
                    middleInk = 0
                    If Not ScanFragmentSeam(bitmap, gap, ink, middleInk) Then
                        valid = False
                        Exit For
                    End If
                Next
                If Not valid Then Continue For
                seed.Text = System.String.Join(" ", pieces.Select(Function(l) l.Text.Trim()))
                seed.WordBoxes = words
                seed.SecondWordLeft = words(1).Left
                seed.Top = words.Min(Function(b) b.Top)
                seed.Height = words.Max(Function(b) b.Bottom) - seed.Top
                For Each part In pieces.Skip(1)
                    lines.Remove(part)
                Next
                trace($"scan justified line fragments={pieces.Length} words={words.Count} topPx={CInt(seed.Top)}")
            Next
        End Sub

        Private Shared Async Function JoinScanFragmentsAsync(lines As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout),
                bitmap As System.Drawing.Bitmap, token As System.Threading.CancellationToken, cancel As System.Action, trace As System.Action(Of System.String)) As System.Threading.Tasks.Task
            Dim candidates = lines.Where(Function(r) r.WordBoxes.Count >= 1 AndAlso r.WordBoxes.Count <= 2 AndAlso Not System.String.IsNullOrWhiteSpace(r.Text) AndAlso
                    Not ScanPrefix(r.Text.Trim()).Success).ToArray()
            Dim candidateBounds = candidates.Select(Function(r) r.WordBoxes.Aggregate(Function(a, b) System.Drawing.Rectangle.Union(a, b))).ToArray()
            For Each fragment In candidates
                cancel()
                If Not lines.Contains(fragment) OrElse fragment.WordBoxes.Count > 2 Then Continue For
                Dim small = fragment.WordBoxes.Aggregate(Function(a, b) System.Drawing.Rectangle.Union(a, b))
                Dim compact = fragment.WordBoxes.Count = 1 AndAlso small.Width <= 4 * small.Height
                Dim neighbours = lines.Where(Function(r) r.WordBoxes.Count >= 2 AndAlso System.Math.Abs(r.Top + r.Height / 2 - small.Top - small.Height / 2) <
                    System.Math.Max(small.Height, r.Height) * 0.4 OrElse
                    (r.WordBoxes.Count >= 4 AndAlso small.Left >= r.WordBoxes.Last().Right AndAlso
                     System.Math.Abs(r.WordBoxes.Last().Bottom - small.Bottom) <= 0.42 * System.Math.Max(small.Height, r.WordBoxes.Last().Height))).ToArray()
                Dim owner As Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout = Nothing
                Dim insertAt As System.Int32 = -1
                Dim prepend As System.Boolean = False
                For Each row In neighbours
                    If row Is fragment Then Continue For
                    Dim first = row.WordBoxes(0)
                    Dim last = row.WordBoxes.Last()
                    Dim left = If(small.Right <= first.Left, small.Right, last.Right)
                    Dim right = If(small.Right <= first.Left, first.Left, small.Left)
                    Dim h = System.Math.Max(row.Height, small.Height)
                    If right < left Then
                        If Not compact Then Continue For
                        ' An isolated word can sit in a gap *within* the other OCR line.
                        ' Require exact text-to-box indexing and support on both sides.
                        Dim terms = System.Text.RegularExpressions.Regex.Matches(row.Text, "\S+")
                        If terms.Count <> row.WordBoxes.Count Then Continue For
                        Dim slot = row.WordBoxes.FindIndex(Function(b) b.Left >= small.Right)
                        If slot < 1 OrElse row.WordBoxes(slot - 1).Right > small.Left OrElse
                            small.Left - row.WordBoxes(slot - 1).Right > 2 * h OrElse row.WordBoxes(slot).Left - small.Right > 2 * h OrElse
                            row.WordBoxes.Any(Function(b) b.IntersectsWith(small)) Then Continue For
                        If owner IsNot Nothing Then
                            owner = Nothing
                            Exit For
                        End If
                        owner = row
                        insertAt = slot
                        Continue For
                    End If
                    If right - left > 3 * h Then Continue For
                    Dim seam = (left + right) / 2.0
                    Dim supports = lines.Where(Function(r) System.Math.Abs(r.Top - row.Top) > h * 0.65 AndAlso
                        System.Math.Abs(r.Top - row.Top) < 4 * h AndAlso r.WordBoxes.Any(Function(b) b.Left < seam AndAlso b.Right > seam)).Take(2).Count()
                    Dim needsProof = supports < 2 OrElse Not compact
                    If needsProof AndAlso small.Left < last.Right Then Continue For
                    Dim gapBounds = System.Drawing.Rectangle.FromLTRB(left, small.Top, right, small.Bottom)
                    Dim inkCount As System.Int32 = 0
                    Dim centralInk As System.Int32 = 0
                    Dim seamEligible = ScanFragmentSeam(bitmap, gapBounds, inkCount, centralInk)
                    If inkCount > 0 Then
                        Dim eligibleTail = seamEligible AndAlso small.Left >= last.Right AndAlso row.WordBoxes.Count >= 4 AndAlso
                            System.Text.RegularExpressions.Regex.IsMatch(fragment.Text, "\p{L}")
                        trace($"scan seam x={small.Left} y={small.Top} gapPx={gapBounds.Width} heightPx={gapBounds.Height} inkPx={inkCount} centralInkPx={centralInk} eligible={eligibleTail}")
                        If Not eligibleTail Then Continue For
                        needsProof = True
                    End If
                    If needsProof Then
                        ' Repeated left alignment with a ragged right edge is evidence of a separate field.
                        Dim separateField = candidateBounds.Any(Function(b) System.Math.Abs(b.Top - small.Top) > h * 0.65 AndAlso
                            System.Math.Abs(b.Top - small.Top) <= 5 * h AndAlso System.Math.Abs(b.Left - small.Left) <= 0.2 * h AndAlso
                            System.Math.Abs(b.Right - small.Right) > 0.6 * h)
                        If separateField Then
                            trace($"scan tail x={small.Left} y={small.Top} reason=field-alignment")
                            Continue For
                        End If
                        Dim shortEnd = supports > 0 AndAlso small.Left >= last.Right AndAlso compact AndAlso
                            right - left <= 0.5 * h AndAlso lines.Where(Function(r) r.WordBoxes.Count >= 4 AndAlso
                                System.Math.Abs(r.Left - row.Left) < 0.45 * h AndAlso System.Math.Abs(r.Top - row.Top) < 8 * h AndAlso
                                r.WordBoxes.Last().Right > small.Right).Take(2).Count() = 2
                        Dim verified = Await ConfirmScanTailAsync(row, fragment, bitmap, token, shortEnd)
                        trace($"scan tail x={small.Left} y={small.Top} gapPx={right - left} words={fragment.WordBoxes.Count} confirmed={verified}")
                        If Not verified Then
                            Dim justified = fragment.WordBoxes.Count = 1 AndAlso ContinuesJustifiedLine(row, small, lines)
                            trace($"scan tail x={small.Left} y={small.Top} justified={justified}")
                            If Not justified Then Continue For
                        End If
                    End If
                    If owner IsNot Nothing Then
                        owner = Nothing
                        Exit For
                    End If
                    owner = row
                    prepend = small.Right <= first.Left
                Next
                If owner Is Nothing Then
                    trace($"scan fragment x={small.Left} y={small.Top} widthPx={small.Width} heightPx={small.Height} words={fragment.WordBoxes.Count} peers={neighbours.Length} outcome=separate")
                    Continue For
                End If
                Dim bottom = System.Math.Max(small.Bottom, owner.Top + owner.Height)
                owner.Top = System.Math.Min(small.Top, owner.Top)
                owner.Height = bottom - owner.Top
                If insertAt > 0 Then
                    Dim terms = System.Text.RegularExpressions.Regex.Matches(owner.Text, "\S+")
                    owner.Text = owner.Text.Insert(terms(insertAt).Index, fragment.Text.Trim() & " ")
                    owner.WordBoxes.Insert(insertAt, small)
                    If insertAt = 1 Then owner.SecondWordLeft = small.Left
                ElseIf prepend Then
                    owner.SecondWordLeft = owner.WordBoxes(0).Left
                    owner.FirstWord = fragment.FirstWord
                    owner.FirstWordRight = small.Right
                    owner.Left = small.Left
                    owner.WordBoxes.Insert(0, small)
                    owner.Text = fragment.Text.Trim() & " " & owner.Text.Trim()
                Else
                    owner.WordBoxes.AddRange(fragment.WordBoxes)
                    owner.Text = owner.Text.Trim() & " " & fragment.Text.Trim()
                End If
                lines.Remove(fragment)
                trace($"scan joined inline OCR fragment at x={small.Left} y={small.Top}")
            Next
        End Function

        Private Shared ReadOnly ScanMonthNames As New System.Lazy(Of System.Collections.Generic.HashSet(Of System.String))(
            Function() New System.Collections.Generic.HashSet(Of System.String)(
                System.Globalization.CultureInfo.GetCultures(System.Globalization.CultureTypes.SpecificCultures).
                SelectMany(Function(c) c.DateTimeFormat.MonthNames.Concat(c.DateTimeFormat.MonthGenitiveNames).
                    Concat(c.DateTimeFormat.AbbreviatedMonthNames)).Where(Function(m) m.Length > 0).Select(Function(m) m.TrimEnd("."c)),
                System.StringComparer.OrdinalIgnoreCase))

        Private Shared Function StartsWithScanDate(source As System.String) As System.Boolean
            Dim datePart = System.Text.RegularExpressions.Regex.Match(source, "\A(?:0?[1-9]|[12][0-9]|3[01])\.\s+([\p{L}\p{M}]+)\.?\s+[0-9]{4}\b")
            Return datePart.Success AndAlso ScanMonthNames.Value.Contains(datePart.Groups(1).Value)
        End Function

        Private Shared Function ScanStroke(bitmap As System.Drawing.Bitmap, boxes As System.Collections.Generic.IEnumerable(Of System.Drawing.Rectangle),
                Optional measured As System.Collections.Generic.Dictionary(Of System.Drawing.Rectangle, System.Double) = Nothing) As System.Double
            Dim widths As New System.Collections.Generic.List(Of System.Double)()
            For Each box In boxes.Where(Function(b) b.Width >= b.Height AndAlso b.Height >= 6)
                Dim runs As New System.Collections.Generic.List(Of System.Double)()
                ' Compare stem width at the midpoint of local ink and paper.
                ' A fixed grey threshold makes pale bold print look regular.
                Dim histogram(255) As System.Int32
                Dim samples As System.Int32 = 0
                For y As System.Int32 = box.Top To box.Bottom - 1 Step System.Math.Max(1, box.Height \ 18)
                    For x As System.Int32 = box.Left To box.Right - 1 Step System.Math.Max(1, box.Width \ 60)
                        histogram(CInt(bitmap.GetPixel(x, y).GetBrightness() * 255)) += 1
                        samples += 1
                    Next
                Next
                Dim ink As System.Int32 = 0
                Dim dark As System.Int32 = histogram(0)
                While ink < 120 AndAlso dark < samples * 0.07
                    ink += 1
                    dark += histogram(ink)
                End While
                Dim threshold = CSng((255 + ink) / 510.0)
                Dim stepY = System.Math.Max(1, box.Height \ 12)
                For y As System.Int32 = box.Top + stepY To box.Bottom - 1 Step stepY
                    Dim run As System.Int32 = 0
                    For x As System.Int32 = box.Left To box.Right - 1
                        If bitmap.GetPixel(x, y).GetBrightness() < threshold Then
                            run += 1
                        ElseIf run > 0 Then
                            runs.Add(run)
                            run = 0
                        End If
                    Next
                    If run > 0 Then runs.Add(run)
                Next
                If runs.Count >= 12 Then
                    Dim width = Middle(runs)
                    widths.Add(width)
                    If measured IsNot Nothing Then measured(box) = width
                End If
            Next
            Return Middle(widths)
        End Function

        ' A cover or contents page may not have enough consecutive body lines to
        ' establish a pitch. Compare strokes within the same size range instead.
        Private Shared Sub MeasureSparseTypography(rows As System.Collections.Generic.List(Of ScanRow), bitmap As System.Drawing.Bitmap,
                scaleY As System.Double, cancel As System.Action, trace As System.Action(Of System.String))
            Dim widths As New System.Collections.Generic.Dictionary(Of ScanRow, System.Double)()
            Dim measured As New System.Collections.Generic.Dictionary(Of System.Drawing.Rectangle, System.Double)()
            For Each row In rows
                cancel()
                If row.Source.Length < 3 OrElse row.Geometry.Height <= 0 Then Continue For
                Dim stroke = ScanStroke(bitmap, row.Geometry.WordBoxes, measured)
                If stroke > 0 Then widths.Add(row, stroke)
            Next
            For Each entry In widths
                Dim row = entry.Key
                Dim h = row.Geometry.Height
                Dim peers = widths.Where(Function(pair) pair.Key.Geometry.Height >= h * 0.75 AndAlso pair.Key.Geometry.Height <= h * 1.32).
                    OrderBy(Function(pair) pair.Value).ToArray()
                If peers.Length < 4 Then
                    Dim body = peers.Where(Function(pair) pair.Key.Geometry.WordBoxes.Count >= 4).Select(Function(pair) pair.Value).ToArray()
                    If body.Length >= 2 Then
                        Dim normal = Middle(body)
                        row.Anchor.Strong = entry.Value >= System.Math.Max(1.4 * normal, normal + 1)
                        MeasureBoldRuns(row, measured, normal)
                    End If
                    If row.Anchor.Centre >= 0 AndAlso entry.Value >= 0.16 * h AndAlso
                       row.Source.Any(Function(ch) System.Char.IsUpper(ch)) AndAlso Not row.Source.Any(Function(ch) System.Char.IsLower(ch)) Then
                        row.Anchor.Strong = True
                        row.Anchor.ScanPointSize = System.Math.Round(2 * h * 1.27 * scaleY) / 2
                    End If
                    Continue For
                End If
                Dim regular = peers(peers.Length \ 4).Value
                row.Anchor.Strong = entry.Value >= 1.4 * regular AndAlso entry.Value >= regular + 1
                MeasureBoldRuns(row, measured, regular)
                If row.Anchor.Strong OrElse row.Anchor.Centre >= 0 OrElse row.Anchor.RightEdge >= 0 Then
                    Dim reference = Middle(peers.Select(Function(pair) pair.Key.Geometry.Height))
                    row.Anchor.ScanPointSize = System.Math.Round(2 * System.Math.Min(h * 1.32, reference * 1.15) * scaleY) / 2
                End If
            Next
            trace($"scan typography sparse samples={widths.Count} bold={rows.Where(Function(r) r.Anchor.Strong).Count()}")
        End Sub

        ' A raised reference can be part of the final OCR box even when its
        ' transcription ends at the full stop. Keep the visible mark as a small
        ' inline graphic. Its identity never has to be guessed by the translator.
        Private NotInheritable Class ScanEndMark
            Public Sample As System.Drawing.Color(,)
            Public Rise As System.Int32
            Public Gap As System.Int32
            Public ReadOnly Property Advance As System.Int32
                Get
                    Return Gap + Sample.GetLength(0)
                End Get
            End Property
        End Class

        Private Shared Sub CaptureScanEndMarks(rows As System.Collections.Generic.List(Of ScanRow), bitmap As System.Drawing.Bitmap,
                number As System.Int32, cancel As System.Action, trace As System.Action(Of System.String), page As UglyToad.PdfPig.Content.Page)
            ' When OCR omitted even the stop, use the search layer only to locate
            ' a possible stop. Both the dot and the raised ink must still be visible.
            Dim hints As New System.Collections.Generic.List(Of System.Drawing.Point)()
            If page IsNot Nothing Then
                For Each group In ScanProofWords(page.Letters.Where(Function(g) IsInvisibleText(g)))
                    Dim term = System.String.Concat(group.Select(Function(g) g.Value))
                    If group.Count <> term.Length OrElse Not System.Text.RegularExpressions.Regex.IsMatch(term, "\p{L}\.[0-9]{1,3}\z") Then Continue For
                    Dim stopGlyph = group(term.LastIndexOf("."c))
                    hints.Add(New System.Drawing.Point(CInt((stopGlyph.StartBaseLine.X + stopGlyph.EndBaseLine.X) * 0.5 * bitmap.Width / page.Width),
                        CInt((page.Height - stopGlyph.StartBaseLine.Y) * bitmap.Height / page.Height)))
                Next
            End If
            For Each row In rows
                cancel()
                If row.Anchor.Leader IsNot Nothing OrElse row.Geometry.WordBoxes.Count = 0 Then Continue For
                Dim word = row.Geometry.WordBoxes.Last()
                Dim suffix = System.Text.RegularExpressions.Regex.Match(row.Source, "(?<=\p{L}\.)\s*(?:[0-9⁰¹²³⁴⁵⁶⁷⁸⁹]{0,3}|[Il|])\z")
                Dim missingStop = Not suffix.Success
                If missingStop Then
                    If Not hints.Any(Function(p) word.Contains(p)) Then Continue For
                    suffix = System.Text.RegularExpressions.Regex.Match(row.Source, "(?<=\p{L})[0-9⁰¹²³⁴⁵⁶⁷⁸⁹]{0,3}\z")
                    If Not suffix.Success Then Continue For
                End If
                Dim h = word.Height
                If h < 15 OrElse word.Width < h Then Continue For
                Dim tail = System.Drawing.Rectangle.FromLTRB(System.Math.Max(word.Left, word.Right - 3 * h), word.Top, word.Right, word.Bottom)
                Dim parts = ScanInkColumns(bitmap, tail)
                Dim start = parts.Count
                While start > 0 AndAlso parts(start - 1).Bottom <= word.Bottom - 0.24 * h
                    start -= 1
                End While
                Dim count = parts.Count - start
                If start < 2 OrElse count < 1 OrElse count > 3 OrElse (suffix.Value.Trim().Length > 0 AndAlso suffix.Value.Trim().Length <> count) Then Continue For
                Dim dot = parts(start - 1)
                If dot.Width > 0.27 * h OrElse dot.Height > 0.27 * h OrElse dot.Width < 0.06 * h OrElse dot.Height < 0.06 * h OrElse
                    dot.Bottom < word.Bottom - 0.16 * h OrElse parts(start - 2).Height < 0.4 * h Then Continue For
                If missingStop AndAlso Not hints.Any(Function(p) System.Math.Abs(p.X - dot.Left - 0.5 * dot.Width) <= 0.32 * h AndAlso
                    System.Math.Abs(p.Y - dot.Bottom) <= 0.25 * h) Then Continue For
                Dim marks = parts.Skip(start).ToArray()
                If marks.Any(Function(m) m.Width < 0.1 * h OrElse m.Width > 0.6 * h OrElse m.Height < 0.3 * h OrElse
                    m.Height > 0.69 * h OrElse m.Top > word.Top + 0.27 * h OrElse dot.Bottom - m.Bottom < 0.2 * h) Then Continue For
                Dim ink = marks.Aggregate(Function(a, b) System.Drawing.Rectangle.Union(a, b))
                If ink.Left - dot.Right > 0.46 * h OrElse ink.Width > 0.65 * count * h Then Continue For
                ink.Inflate(2, 2)
                ink.Intersect(word)
                If ink.Left <= dot.Right Then Continue For
                Dim sample(ink.Width - 1, ink.Height - 1) As System.Drawing.Color
                For x As System.Int32 = 0 To ink.Width - 1
                    For y As System.Int32 = 0 To ink.Height - 1
                        sample(x, y) = bitmap.GetPixel(ink.X + x, ink.Y + y)
                    Next
                Next
                row.EndMark = New ScanEndMark With {.Sample = sample, .Rise = dot.Bottom - ink.Bottom, .Gap = System.Math.Max(1, CInt(0.07 * h))}
                row.Source = row.Source.Substring(0, suffix.Index) & If(missingStop, ".", "")
                trace($"scan end mark page={number} row={row.Number} sourcePx={ink} ocrChars={suffix.Length} stopRecovered={missingStop} mode=preserve_pixels")
            Next
        End Sub

        Private Shared Function MarkAdvance(mark As ScanEndMark) As System.Int32
            Return If(mark Is Nothing, 0, mark.Advance)
        End Function

        Private Shared Sub PaintScanEndMarks(bitmap As System.Drawing.Bitmap, plan As System.Collections.Generic.List(Of ScanPlacement),
                graphics As PdfSharp.Drawing.XGraphics, sx As System.Double, sy As System.Double, number As System.Int32,
                mask As System.Collections.Generic.List(Of System.Drawing.RectangleF), trace As System.Action(Of System.String))
            For Each item In plan
                Dim mark = item.EndMark
                If mark Is Nothing Then Continue For
                Dim area = item.Area
                Dim width = CInt(System.Math.Ceiling(graphics.MeasureString(item.Text, item.Typeface).Width * item.Ratio / sx))
                Dim bottom = CInt(System.Math.Round(area.Bottom - 0.13 * area.Height)) - mark.Rise
                Dim top = System.Math.Max(area.Top, bottom - mark.Sample.GetLength(1))
                Dim target As New System.Drawing.Rectangle(area.Left + width + mark.Gap, top, mark.Sample.GetLength(0), mark.Sample.GetLength(1))
                If target.Right > item.Right OrElse target.Right > bitmap.Width OrElse target.Bottom > area.Bottom OrElse
                    plan.Any(Function(p) p IsNot item AndAlso target.IntersectsWith(System.Drawing.Rectangle.FromLTRB(p.Area.Left, p.Area.Top,
                        p.Area.Left + CInt(System.Math.Ceiling(graphics.MeasureString(p.Text, p.Typeface).Width * p.Ratio / sx)) + MarkAdvance(p.EndMark), p.Area.Bottom))) Then
                    Throw New System.IO.InvalidDataException($"Page {number}, OCR line {item.Number}: no room for raised reference.")
                End If
                For x As System.Int32 = 0 To target.Width - 1
                    For y As System.Int32 = 0 To target.Height - 1
                        If Not LightPaper(bitmap.GetPixel(target.Left + x, target.Top + y)) Then
                            Throw New System.IO.InvalidDataException($"Page {number}, OCR line {item.Number}: ink obstructs raised reference.")
                        End If
                        bitmap.SetPixel(target.Left + x, target.Top + y, mark.Sample(x, y))
                    Next
                Next
                mask.Add(New System.Drawing.RectangleF(CSng(target.Left * sx), CSng(target.Top * sy), CSng(target.Width * sx), CSng(target.Height * sy)))
                trace($"scan end mark page={number} row={item.Number} targetPx={target} result=restored")
            Next
        End Sub

        ' A dotted tab stop is a layout constraint. OCR frequently omits both
        ' the dots and the page reference. Keep the reference in the source image.
        Private NotInheritable Class ScanLeader
            Public LastRow As System.Int32
            Public Strip As System.Drawing.Rectangle
            Public Pitch As System.Double
            Public Dot As System.Drawing.Rectangle
            Public Baseline As System.Int32
            Public ReferenceLeft As System.Int32
            Public Sample As System.Drawing.Color(,)
        End Class

        Private Shared Function FindScanLeader(row As ScanRow, bitmap As System.Drawing.Bitmap) As ScanLeader
            Dim g = row.Geometry
            If g.WordBoxes.Count = 0 OrElse row.Source.Length < 2 OrElse g.Height < 10 Then Return Nothing
            Dim h = g.Height
            Dim left = g.WordBoxes.Max(Function(b) b.Right)
            If bitmap.Width - left < 1.5 * h Then Return Nothing
            Dim top = System.Math.Max(0, CInt(g.Top + 0.12 * h))
            Dim bottom = System.Math.Min(bitmap.Height, CInt(g.Top + h * 1.12))
            Dim dots As New System.Collections.Generic.List(Of System.Drawing.Rectangle)()
            Dim segment As System.Drawing.Rectangle = System.Drawing.Rectangle.Empty
            Dim reference As System.Drawing.Rectangle = System.Drawing.Rectangle.Empty
            Dim last = left
            For x As System.Int32 = left To bitmap.Width - 1
                If x - last > 1.25 * h Then Return Nothing
                Dim start = bottom
                Dim finish = top
                For y As System.Int32 = top To bottom - 1
                    If bitmap.GetPixel(x, y).GetBrightness() >= 0.63F Then Continue For
                    start = System.Math.Min(start, y)
                    finish = y + 1
                Next
                If finish > start Then
                    Dim slice As New System.Drawing.Rectangle(x, start, 1, finish - start)
                    segment = If(segment.IsEmpty, slice, System.Drawing.Rectangle.Union(segment, slice))
                    last = x
                    If segment.Width > 1.4 * h Then Return Nothing
                ElseIf Not segment.IsEmpty Then
                    If segment.Height >= h * 0.46 Then
                        reference = segment
                        Exit For
                    End If
                    If segment.Width > 0.35 * h OrElse segment.Height > 0.35 * h OrElse segment.Top < g.Top + h * 0.44 OrElse
                        segment.Width < 0.055 * h OrElse segment.Height < 0.055 * h Then Return Nothing
                    dots.Add(segment)
                    segment = System.Drawing.Rectangle.Empty
                End If
            Next
            If dots.Count < 4 OrElse reference.IsEmpty Then Return Nothing
            Dim firstDot = dots.First()
            Dim lastDot = dots.Last()
            Dim pitch = (lastDot.Left - firstDot.Left) / (dots.Count - 1)
            Dim mid = dots(dots.Count \ 2)
            If pitch < 0.19 * h OrElse pitch > 0.82 * h OrElse reference.Left - lastDot.Right < 4 OrElse
                System.Math.Abs(reference.Bottom - mid.Bottom) > h * 0.22 Then Return Nothing
            For i As System.Int32 = 0 To dots.Count - 1
                Dim dot = dots(i)
                If System.Math.Abs(dot.Left - firstDot.Left - i * pitch) > 0.26 * pitch OrElse
                    System.Math.Abs(dot.Bottom - mid.Bottom) > 0.12 * h OrElse
                    System.Math.Abs(dot.Height - mid.Height) > 0.1 * h OrElse dot.Width >= 0.78 * pitch Then Return Nothing
            Next
            Dim pad = System.Math.Max(3, CInt(System.Math.Ceiling(h * 0.08)))
            Dim strip = System.Drawing.Rectangle.FromLTRB(System.Math.Max(left, firstDot.Left - pad), dots.Min(Function(d) d.Top) - pad,
                System.Math.Min(reference.Left - 2, lastDot.Right + pad), dots.Max(Function(d) d.Bottom) + pad)
            If strip.Top < 1 OrElse strip.Bottom >= bitmap.Height Then Return Nothing
            For x As System.Int32 = strip.Left To strip.Right - 1
                If bitmap.GetPixel(x, strip.Top - 1).GetBrightness() < 0.84F OrElse bitmap.GetPixel(x, strip.Bottom).GetBrightness() < 0.84F Then Return Nothing
            Next
            Return New ScanLeader With {.LastRow = row.Number, .Strip = strip, .Pitch = pitch, .Dot = lastDot,
                .Baseline = reference.Bottom, .ReferenceLeft = reference.Left}
        End Function

        ' A word box includes accents, descenders and recognition padding. Measure
        ' separated ink components before erasure. Two independent height bands
        ' must imply the same em for the output face (x height and capitals).
        Private Shared Function ScanInkEm(row As ScanRow, bitmap As System.Drawing.Bitmap) As System.Double
            Dim heights As New System.Collections.Generic.List(Of System.Double)()
            For Each word As System.Drawing.Rectangle In row.Geometry.WordBoxes
                If word.Height < 7 OrElse word.Width < 2 OrElse word.Left < 0 OrElse word.Top < 0 OrElse
                   word.Right > bitmap.Width OrElse word.Bottom > bitmap.Height Then Continue For
                For Each part As System.Drawing.Rectangle In ScanInkColumns(bitmap, word)
                    Dim h As System.Double = part.Height
                    If h >= System.Math.Max(5.0, 0.34 * row.Geometry.Height) AndAlso
                       part.Width >= 0.12 * h AndAlso part.Width <= 1.43 * h Then heights.Add(h)
                Next
                If heights.Count >= 100 Then Exit For
            Next
            If heights.Count < 6 Then Return 0
            heights.Sort()
            Dim lower = heights((heights.Count - 1) \ 4)
            Dim tall = heights.Where(Function(h) h >= 1.21 * lower AndAlso h <= 1.55 * lower).ToArray()
            If tall.Length < 2 Then Return 0
            Dim cap = Middle(tall)
            Dim small = heights.Where(Function(h) System.Math.Abs(h - 0.74 * cap) <= System.Math.Max(1.0, 0.085 * cap)).ToArray()
            If small.Length < 2 OrElse small.Length + tall.Length < 0.63 * heights.Count Then Return 0
            Dim xHeight = Middle(small)
            If xHeight < 0.66 * cap OrElse xHeight > 0.81 * cap Then Return 0
            Return (xHeight / 0.52 + cap / 0.72) / 2
        End Function

        ' Calibrate distinct sizes separately. Carry only supported sizes in physical
        ' points within this translation, never pixels, document content or global state.
        Private Shared Sub CalibrateScanType(rows As System.Collections.Generic.List(Of ScanRow), bitmap As System.Drawing.Bitmap,
                scaleY As System.Double, known As System.Collections.Generic.List(Of System.Double),
                page As System.Int32, cancel As System.Action, trace As System.Action(Of System.String))
            Dim measured As New System.Collections.Generic.Dictionary(Of ScanRow, System.Double)()
            For Each row As ScanRow In rows
                cancel()
                If row.Anchor.Leader IsNot Nothing OrElse row.Geometry.WordBoxes.Count = 0 Then Continue For
                Dim size = ScanInkEm(row, bitmap) * scaleY
                row.Anchor.HasInkSample = size > 0
                If size > 0 Then measured.Add(row, size)
            Next
            Dim remaining = measured.Where(Function(pair) pair.Key.Geometry.WordBoxes.Count >= 3 AndAlso
                Not pair.Key.Anchor.Strong AndAlso pair.Key.Anchor.Centre < 0).Select(Function(pair) pair.Value).OrderBy(Function(v) v).ToList()
            Dim local As New System.Collections.Generic.List(Of System.Double)()
            While remaining.Count >= 3
                cancel()
                Dim left As System.Int32 = 0
                Dim first As System.Int32 = 0
                Dim count As System.Int32 = 0
                For i As System.Int32 = 0 To remaining.Count - 1
                    While remaining(i) > remaining(left) * 1.09
                        left += 1
                    End While
                    If i - left + 1 > count Then
                        first = left
                        count = i - left + 1
                    End If
                Next
                If count < 3 Then Exit While
                Dim estimate = Middle(remaining.GetRange(first, count))
                remaining.RemoveRange(first, count)
                Dim nearest = known.OrderBy(Function(v) System.Math.Abs(v - estimate)).FirstOrDefault()
                If System.Math.Abs(nearest - estimate) > 0.035 * estimate Then
                    nearest = System.Math.Round(2 * estimate, System.MidpointRounding.AwayFromZero) / 2
                    If nearest > 0 AndAlso Not known.Contains(nearest) Then known.Add(nearest)
                End If
                local.Add(nearest)
                trace(System.FormattableString.Invariant($"scan ink type page={page} samples={count} estimatePt={estimate:F2} selectedPt={nearest:F2}"))
            End While
            Dim assigned As System.Int32 = 0
            For Each pair In measured
                Dim row = pair.Key
                Dim estimate = pair.Value
                Dim nearest = local.OrderBy(Function(v) System.Math.Abs(v - estimate)).FirstOrDefault()
                If System.Math.Abs(nearest - estimate) > 0.075 * estimate Then
                    nearest = known.OrderBy(Function(v) System.Math.Abs(v - estimate)).FirstOrDefault()
                    If System.Math.Abs(nearest - estimate) > 0.04 * estimate Then Continue For
                End If
                If nearest <= 0 OrElse row.Geometry.Height * scaleY < 0.56 * nearest Then Continue For
                row.Anchor.InkPointSize = nearest
                row.Anchor.ScanPointSize = nearest
                assigned += 1
            Next
            trace($"scan ink type page={page} measured={measured.Count} calibrated={assigned} geometricFallback={rows.Count - assigned}")
        End Sub

        ' A short last line may not supply both height bands. Only inherit
        ' within a verified passage, with no conflicting measured size.
        Private Shared Sub CompletePassageType(rows As System.Collections.Generic.List(Of ScanRow), scaleY As System.Double,
                page As System.Int32, trace As System.Action(Of System.String))
            For Each passage In rows.Where(Function(r) r.Passage > 0).GroupBy(Function(r) r.Passage)
                Dim samples = passage.Where(Function(r) r.Anchor.InkPointSize > 0).ToArray()
                If samples.Length < 2 OrElse samples.Length * 2 < passage.Count() OrElse samples.Length = passage.Count() Then Continue For
                Dim pt As System.Double = samples(0).Anchor.InkPointSize
                If samples.Any(Function(r) r.Anchor.InkPointSize <> pt OrElse r.Anchor.Strong) Then Continue For
                For Each row As ScanRow In passage
                    Dim a = row.Anchor
                    If a.HasInkSample OrElse a.Strong OrElse a.Leader IsNot Nothing OrElse a.Centre >= 0 OrElse a.RightEdge >= 0 OrElse
                       a.StartsItem OrElse row.StartsLabel OrElse row.Marker.Length > 0 OrElse row.Geometry.WordBoxes.Count > 3 Then Continue For
                    Dim height = row.Geometry.Height * scaleY
                    If height < 0.6 * pt OrElse height > 1.09 * pt Then Continue For
                    a.ScanPointSize = pt
                    trace(System.FormattableString.Invariant($"scan passage type page={page} row={row.Number} samples={samples.Length} selectedPt={pt:F2}"))
                Next
            Next
        End Sub

        Private Shared Sub MeasureScanTypography(rows As System.Collections.Generic.List(Of ScanRow), bitmap As System.Drawing.Bitmap,
                scaleY As System.Double, cancel As System.Action, trace As System.Action(Of System.String),
                known As System.Collections.Generic.List(Of System.Double), page As System.Int32)
            MeasureScanBodyType(rows, bitmap, scaleY, cancel, trace)
            CalibrateScanType(rows, bitmap, scaleY, known, page, cancel, trace)
            Dim found As New System.Collections.Generic.Dictionary(Of ScanRow, ScanLeader)()
            For Each row In rows
                cancel()
                Dim leader = FindScanLeader(row, bitmap)
                If leader IsNot Nothing Then found.Add(row, leader)
            Next
            If found.Count < 3 Then Return
            For Each pair In found
                Dim row = pair.Key
                Dim tab = pair.Value
                Dim g = row.Geometry
                Dim peers = found.Where(Function(p) System.Math.Abs(p.Value.ReferenceLeft - tab.ReferenceLeft) < 1.3 * g.Height AndAlso
                    System.Math.Abs(p.Value.Pitch - tab.Pitch) < 0.22 * tab.Pitch AndAlso
                    System.Math.Abs(p.Key.Geometry.Height - g.Height) < 0.4 * g.Height).ToArray()
                If peers.Length < 3 OrElse peers.Max(Function(p) p.Key.Geometry.Top) - peers.Min(Function(p) p.Key.Geometry.Top) < 2 * g.Height Then Continue For
                Dim sample = peers.Select(Function(p) p.Key.Geometry.Height).OrderBy(Function(v) v).ToArray()
                Dim size = System.Math.Round(2 * sample((sample.Length - 1) * 3 \ 4) * scaleY * 1.08) / 2
                Dim entry As New System.Collections.Generic.List(Of ScanRow) From {row}
                Dim index = rows.IndexOf(row)
                If index > 0 AndAlso row.Marker.Length = 0 AndAlso Not row.Anchor.StartsItem Then
                    Dim prior = rows(index - 1)
                    Dim gap = g.Top - prior.Geometry.Top
                    If Not found.ContainsKey(prior) AndAlso prior.Source.Length > 0 AndAlso
                        prior.Anchor.Strong = row.Anchor.Strong AndAlso System.Math.Abs(prior.Geometry.Left - g.Left) <= 0.4 * g.Height AndAlso
                        gap >= 0.9 * g.Height AndAlso gap <= 1.68 * g.Height Then entry.Add(prior)
                End If
                For Each part In entry
                    part.Anchor.Leader = tab
                    part.Anchor.Centre = -1
                    part.Anchor.BodyLeft = -1
                    part.Anchor.RightEdge = -1
                    part.Anchor.InkPointSize = 0
                    part.Anchor.ScanPointSize = size
                Next
                trace(System.FormattableString.Invariant($"scan leader row={row.Number} bands={entry.Count} tabPx={tab.ReferenceLeft} pitchPx={tab.Pitch:F2} sizePt={size:F2}"))
            Next
        End Sub

        Private Shared Sub ClearScanLeader(bitmap As System.Drawing.Bitmap, tab As ScanLeader,
                mask As System.Collections.Generic.List(Of System.Drawing.RectangleF), sx As System.Double, sy As System.Double)
            Dim strip = tab.Strip
            Dim dot = tab.Dot
            Dim stamp(dot.Width - 1, dot.Height - 1) As System.Drawing.Color
            For x As System.Int32 = 0 To dot.Width - 1
                For y As System.Int32 = 0 To dot.Height - 1
                    stamp(x, y) = bitmap.GetPixel(dot.Left + x, dot.Top + y)
                Next
            Next
            tab.Sample = stamp
            For x As System.Int32 = strip.Left To strip.Right - 1
                Dim paper = bitmap.GetPixel(x, strip.Bottom)
                If Not LightPaper(paper) Then paper = System.Drawing.Color.White
                For y As System.Int32 = strip.Top To strip.Bottom - 1
                    bitmap.SetPixel(x, y, paper)
                Next
            Next
            mask.Add(New System.Drawing.RectangleF(CSng(strip.Left * sx), CSng(strip.Top * sy), CSng(strip.Width * sx), CSng(strip.Height * sy)))
        End Sub

        ' Keep one physical reference per entry. Never borrow rows from an
        ' adjacent entry or move its number when the translation is longer.
        Private Shared Sub FitLeaderEntry(lines As System.Collections.Generic.List(Of ScanPlacement),
                measure As PdfSharp.Drawing.XGraphics, sx As System.Double, page As System.Int32)
            Dim last = lines.Last()
            If last.Leader.LastRow <> last.Number Then Throw New System.IO.InvalidDataException($"Page {page}: incomplete dotted entry at row {last.Number}.")
            Dim text = System.String.Join(" ", lines.Select(Function(p) p.Text)).Trim()
            If lines.Count = 2 AndAlso last.Passage > 0 AndAlso lines.First().Passage = last.Passage Then
                Dim first = lines.First()
                Dim ideal = first.Area.Width / CDbl(first.Area.Width + last.Area.Width)
                Dim best = System.Double.MaxValue
                Dim split As System.Int32 = -1
                For k As System.Int32 = 1 To text.Length - 2
                    If Not System.Char.IsWhiteSpace(text(k)) Then Continue For
                    Dim a = measure.MeasureString(text.Substring(0, k), first.Typeface).Width
                    Dim b = measure.MeasureString(text.Substring(k + 1), last.Typeface).Width
                    Dim stretch = System.Math.Max(a / ((first.Right - first.Area.Left) * sx), b / ((last.Right - last.Area.Left) * sx))
                    Dim score = System.Math.Max(0, stretch - 1) * 10 + System.Math.Abs(a / (a + b) - ideal)
                    If score < best Then
                        best = score
                        split = k
                    End If
                Next
                first.Text = If(split > 0, text.Substring(0, split).Trim(), "")
                last.Text = If(split > 0, text.Substring(split + 1).Trim(), text)
            End If
            If last.Text.Length = 0 OrElse CanonicalText(text) <> CanonicalText(System.String.Concat(lines.Select(Function(p) p.Text))) Then
                Throw New System.IO.InvalidDataException($"Page {page}: missing text in dotted entry at row {last.Number}.")
            End If
            Dim ratio = 1.0
            For Each item In lines
                If item.Text.Length = 0 Then Continue For
                ratio = System.Math.Min(ratio, (item.Right - item.Area.Left) * sx / System.Math.Max(0.01, measure.MeasureString(item.Text, item.Typeface).Width))
            Next
            If ratio < 0.79 Then
                Dim factor = System.Math.Max(0.85, ratio / 0.86)
                For Each item In lines
                    Dim selected As System.String = Nothing
                    If ratio / factor < 0.79 OrElse item.Typeface.Size * factor < 7 Then Throw New System.IO.InvalidDataException($"Page {page}: no legible fit before the reference at row {last.Number}.")
                    item.Typeface = ResolveFont(If(item.IsStrong, "Arial-Bold", "Arial"), item.Typeface.Size * factor,
                        If(item.IsStrong, PdfSharp.Drawing.XFontStyleEx.Bold, PdfSharp.Drawing.XFontStyleEx.Regular), selected)
                Next
                ratio /= factor
            End If
            For Each item In lines
                item.Ratio = ratio
            Next
        End Sub

        Private Shared Sub PaintScanLeaders(bitmap As System.Drawing.Bitmap, plan As System.Collections.Generic.List(Of ScanPlacement),
                measure As PdfSharp.Drawing.XGraphics, sx As System.Double, sy As System.Double, page As System.Int32,
                mask As System.Collections.Generic.List(Of System.Drawing.RectangleF), trace As System.Action(Of System.String))
            For Each item In plan
                Dim tab = item.Leader
                If tab Is Nothing OrElse tab.LastRow <> item.Number Then Continue For
                Dim endX = item.Area.Left + measure.MeasureString(item.Text, item.Typeface).Width * item.Ratio / sx
                Dim dot = tab.Dot
                Dim count = CInt(System.Math.Floor((dot.Left - endX - tab.Pitch * 0.7) / tab.Pitch)) + 1
                If count < 2 Then Throw New System.IO.InvalidDataException($"Page {page}: no space before the reference at row {item.Number}.")
                Dim start = dot.Left - CInt(System.Math.Round((count - 1) * tab.Pitch))
                For x As System.Int32 = start To dot.Right - 1
                    For y As System.Int32 = dot.Top To dot.Bottom - 1
                        If bitmap.GetPixel(x, y).GetBrightness() < 0.84F Then Throw New System.IO.InvalidDataException($"Page {page}: ink obstructs the dotted tab at row {item.Number}.")
                    Next
                Next
                For i As System.Int32 = 0 To count - 1
                    Dim left = dot.Left - CInt(System.Math.Round(i * tab.Pitch))
                    For x As System.Int32 = 0 To dot.Width - 1
                        For y As System.Int32 = 0 To dot.Height - 1
                            bitmap.SetPixel(left + x, dot.Top + y, tab.Sample(x, y))
                        Next
                    Next
                Next
                mask.Add(New System.Drawing.RectangleF(CSng(start * sx), CSng(dot.Top * sy), CSng((dot.Right - start) * sx), CSng(dot.Height * sy)))
                trace($"scan leader page={page} row={item.Number} dots={count} startPx={start} endPx={dot.Right} referencePx={tab.ReferenceLeft}")
            Next
        End Sub

        ' Keep mixed weights within a line. Require regular neighbours and
        ' consistent stems across a run, or one long, unambiguous bold word.
        Private Shared Sub MeasureBoldRuns(row As ScanRow, samples As System.Collections.Generic.Dictionary(Of System.Drawing.Rectangle, System.Double),
                                           normal As System.Double)
            Dim skip = If(row.Marker.Length > 0 AndAlso row.Geometry.FirstWord = row.Marker, 1, 0)
            Dim words = row.Geometry.WordBoxes.Skip(skip).ToArray()
            If words.Length < 3 OrElse row.Anchor.Leader IsNot Nothing Then Return
            Dim widths = words.Select(Function(w) If(samples.ContainsKey(w), samples(w), 0.0)).ToArray()
            If widths.Where(Function(w) w > 0 AndAlso w <= 1.15 * normal).Count() < 2 Then Return
            Dim threshold = System.Math.Max(normal * If(normal >= 5, 1.3, 1.38), normal + 1.0)
            Dim first As System.Int32 = -1
            For i As System.Int32 = 0 To words.Length
                If i < words.Length AndAlso widths(i) >= threshold AndAlso widths(i) <= normal * 2.3 Then
                    If first < 0 Then first = i
                ElseIf first >= 0 Then
                    If i - first >= 2 OrElse (words(first).Width >= 2.6 * row.Geometry.Height AndAlso widths(first) >= 1.48 * normal) Then
                        row.BoldWords.Add(New System.Drawing.Point(first, i - 1))
                    End If
                    first = -1
                End If
            Next
            If row.BoldWords.Count > 0 Then row.Anchor.Strong = False
        End Sub

        Private Shared Sub MarkScanBold(rows As System.Collections.Generic.List(Of ScanRow), page As System.Int32, trace As System.Action(Of System.String))
            If rows.Any(Function(r) r.Source.Contains(BoldOpen) OrElse r.Source.Contains(BoldClose)) Then
                For Each row In rows
                    row.BoldWords.Clear()
                Next
                Return
            End If
            For Each row In rows
                If row.BoldWords.Count = 0 OrElse row.Anchor.Leader IsNot Nothing Then Continue For
                Dim terms = System.Text.RegularExpressions.Regex.Matches(row.Source, "\S+")
                Dim skip = If(row.Marker.Length > 0 AndAlso row.Geometry.FirstWord = row.Marker, 1, 0)
                If terms.Count <> row.Geometry.WordBoxes.Count - skip Then Continue For
                For Each span In row.BoldWords.OrderByDescending(Function(item) item.X)
                    Dim first = terms(span.X)
                    Dim last = terms(span.Y)
                    row.Source = row.Source.Insert(last.Index + last.Length, BoldClose).Insert(first.Index, BoldOpen)
                    trace($"scan bold page={page} row={row.Number} words={span.X + 1}-{span.Y + 1}")
                Next
            Next
        End Sub

        Private Shared Sub MeasureScanBodyType(rows As System.Collections.Generic.List(Of ScanRow), bitmap As System.Drawing.Bitmap,
                scaleY As System.Double, cancel As System.Action, trace As System.Action(Of System.String))
            Dim evidence = rows.Where(Function(r) r.Geometry.WordBoxes.Count >= 4 AndAlso r.Anchor.Centre < 0).
                OrderBy(Function(r) r.Geometry.Top).ToArray()
            If evidence.Length < 5 Then
                MeasureSparseTypography(rows, bitmap, scaleY, cancel, trace)
                Return
            End If
            Dim height = Middle(evidence.Select(Function(r) r.Geometry.Height))
            Dim spacings As New System.Collections.Generic.List(Of System.Double)()
            For i As System.Int32 = 1 To evidence.Length - 1
                Dim a = evidence(i - 1).Geometry
                Dim b = evidence(i).Geometry
                Dim stepY = b.Top + b.Height / 2 - a.Top - a.Height / 2
                If stepY >= 0.92 * height AndAlso stepY <= 1.8 * height AndAlso System.Math.Abs(b.Left - a.Left) <= height * 2 Then spacings.Add(stepY)
            Next
            Dim pitch = Middle(spacings)
            If spacings.Count < 4 OrElse spacings.Where(Function(s) System.Math.Abs(s - pitch) <= pitch * 0.12).Count() < spacings.Count * 0.7 Then
                MeasureSparseTypography(rows, bitmap, scaleY, cancel, trace)
                Return
            End If
            Dim strokes As New System.Collections.Generic.Dictionary(Of ScanRow, System.Double)()
            Dim measured As New System.Collections.Generic.Dictionary(Of System.Drawing.Rectangle, System.Double)()
            For Each row In rows
                cancel()
                strokes(row) = ScanStroke(bitmap, row.Geometry.WordBoxes, measured)
            Next
            Dim stroke = Middle(evidence.Where(Function(r) strokes(r) > 0 AndAlso System.Math.Abs(r.Geometry.Height - height) < height * 0.25).
                Select(Function(r) strokes(r)))
            Dim pointSize = System.Math.Round(2 * System.Math.Min(0.76 * pitch, 1.18 * height) * scaleY, System.MidpointRounding.AwayFromZero) / 2
            Dim cap = ScanCapHeight(bitmap, evidence, pitch, cancel)
            If cap > 0 Then
                ' Arial caps fill approximately 72 percent of the em square.
                pointSize = System.Math.Round(2 * System.Math.Min(0.88 * pitch, cap / 0.72) * scaleY,
                                              System.MidpointRounding.AwayFromZero) / 2
            End If
            If stroke <= 0 OrElse pointSize <= 0 Then Return
            For Each row In rows
                If row.Anchor.Centre >= 0 OrElse row.Geometry.Height < height * 0.62 OrElse row.Geometry.Height > height * 1.23 Then Continue For
                row.Anchor.ScanPointSize = pointSize
                If cap > 0 Then row.Anchor.BodyPitch = pitch
                Dim strongLimit = If(row.Geometry.WordBoxes.Count >= 2 AndAlso stroke >= 5, 1.3, 1.4)
                row.Anchor.Strong = strokes(row) >= stroke * strongLimit AndAlso strokes(row) >= stroke + 1
                MeasureBoldRuns(row, measured, stroke)
            Next
            trace(System.FormattableString.Invariant($"scan typography capPx={cap:F2} pitchPx={pitch:F2} bodyPt={pointSize:F2} strokePx={stroke:F2} assigned={rows.Where(Function(r) r.Anchor.ScanPointSize > 0).Count()} bold={rows.Where(Function(r) r.Anchor.Strong).Count()}"))
        End Sub

        ' Word boxes may include quotation marks and punctuation. Require
        ' independent full-height, solid stems before accepting an OCR label.
        ' A single decimal 1 is never converted on shape alone.
        Private Shared Function QuotedScanNumeral(bitmap As System.Drawing.Bitmap, box As System.Drawing.Rectangle,
                terms As System.Text.RegularExpressions.MatchCollection, index As System.Int32) As System.String
            If index = 0 OrElse box.Left < 0 OrElse box.Top < 0 OrElse box.Right > bitmap.Width OrElse box.Bottom > bitmap.Height Then Return Nothing
            Dim candidate = System.Text.RegularExpressions.Regex.Match(terms(index).Value,
                "\A([lI|1]{1,4})([\u0022\u0027\u2019\u201C\u201D\u00BB\u00AB\u203A\u2039][,.:;!?)]*|\.)\z")
            If Not candidate.Success Then Return Nothing
            Dim before = terms(index - 1).Value
            Dim quoted = candidate.Groups(2).Value <> "."
            If Not System.Text.RegularExpressions.Regex.IsMatch(before, "[\p{L}\p{M}]{2,}$") Then Return Nothing
            Dim stem = candidate.Groups(1).Value
            If stem.Length = 1 Then
                If stem = "1" Then Return Nothing
                If Not quoted AndAlso (index + 1 >= terms.Count OrElse
                    Not System.Text.RegularExpressions.Regex.IsMatch(terms(index + 1).Value, "^\p{Lu}\p{L}")) Then Return Nothing
            End If
            Dim parts = ScanInkColumns(bitmap, box)
            If parts.Count <= stem.Length Then Return Nothing
            For k As System.Int32 = 0 To stem.Length - 1
                Dim p = parts(k)
                If p.Height < 0.8 * box.Height OrElse p.Width < 0.07 * p.Height OrElse p.Width > 0.215 * p.Height OrElse
                   System.Math.Abs(p.Top - parts(0).Top) > 0.12 * p.Height OrElse
                   (k > 0 AndAlso p.Left - parts(k - 1).Right > 0.43 * p.Height) Then Return Nothing
                Dim ink As System.Int32 = 0
                For y As System.Int32 = p.Top To p.Bottom - 1
                    For x As System.Int32 = p.Left To p.Right - 1
                        If bitmap.GetPixel(x, y).GetBrightness() < 0.55F Then ink += 1
                    Next
                Next
                If ink < 0.7 * p.Height * p.Width Then Return Nothing
            Next
            Dim suffix = parts.Skip(stem.Length).ToArray()
            If suffix.Any(Function(p) p.Height > 0.49 * parts(0).Height) Then Return Nothing
            If Not quoted AndAlso (suffix.Length <> 1 OrElse suffix(0).Height > 0.26 * parts(0).Height OrElse
                suffix(0).Bottom < parts(0).Bottom - 0.15 * parts(0).Height) Then Return Nothing
            Return New System.String("I"c, stem.Length)
        End Function

        ' OCR can turn straight stems into decimal digits and flatten raised
        ' numerals. Accept a correction only when separate ink components
        ' prove the distinction. Never infer a reference from the language.
        Private Shared Sub ReadScanGlyphs(bitmap As System.Drawing.Bitmap,
                lines As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout),
                identifiers As System.Collections.Generic.HashSet(Of System.String), cancel As System.Action,
                trace As System.Action(Of System.String))
            For Each line In lines
                cancel()
                Dim terms = System.Text.RegularExpressions.Regex.Matches(line.Text, "\S+")
                If line.WordBoxes.Count <> terms.Count Then Continue For
                For i As System.Int32 = terms.Count - 1 To 0 Step -1
                    Dim word = terms(i)
                    Dim box = line.WordBoxes(i)
                    If box.Height < 21 OrElse box.Width < 5 Then Continue For
                    Dim numeral = QuotedScanNumeral(bitmap, box, terms, i)
                    If numeral IsNot Nothing Then
                        identifiers.Add(numeral)
                        line.Text = line.Text.Remove(word.Index, numeral.Length).Insert(word.Index, numeral)
                        trace($"scan glyph x={box.Left} y={box.Top} verified=roman-label stems={numeral.Length}")
                        Continue For
                    End If
                    Dim reference = i > 0 AndAlso System.Text.RegularExpressions.Regex.IsMatch(word.Value, "^1{2,4}\.?$") AndAlso
                        System.Text.RegularExpressions.Regex.IsMatch(terms(i - 1).Value, "^\p{L}{2,}\.?$")
                    Dim power = System.Text.RegularExpressions.Regex.IsMatch(word.Value, "^\p{L}{1,6}[23]$")
                    If Not reference AndAlso Not power Then Continue For
                    Dim parts = ScanInkColumns(bitmap, box)
                    Dim value As System.String = Nothing
                    If reference Then
                        Dim digits = word.Value.TrimEnd("."c).Length
                        If parts.Count <> word.Length OrElse parts.Take(digits).Any(Function(p) p.Height < 0.88 * box.Height OrElse
                            p.Width < 0.07 * p.Height OrElse p.Width > 0.23 * p.Height) Then Continue For
                        If parts.Count > digits AndAlso (parts.Last().Height > 0.25 * box.Height OrElse
                           parts.Last().Bottom < box.Bottom - 0.12 * box.Height) Then Continue For
                        Dim straight = True
                        For k As System.Int32 = 0 To digits - 1
                            Dim p = parts(k)
                            Dim filled As System.Int32 = 0
                            For y As System.Int32 = p.Top To p.Bottom - 1
                                For x As System.Int32 = p.Left To p.Right - 1
                                    If bitmap.GetPixel(x, y).GetBrightness() < 0.55F Then filled += 1
                                Next
                            Next
                            If filled < 0.76 * p.Height * p.Width OrElse (k > 0 AndAlso p.Left - parts(k - 1).Right > 0.43 * p.Height) Then straight = False
                        Next
                        If Not straight Then Continue For
                        value = New System.String("I"c, digits)
                        identifiers.Add(value)
                        value &= word.Value.Substring(digits)
                    Else
                        If parts.Count < 2 Then Continue For
                        Dim top = parts.Last()
                        Dim body = parts(parts.Count - 2)
                        If top.Top > box.Top + 0.15 * box.Height OrElse top.Bottom > body.Bottom - 0.22 * box.Height OrElse
                           body.Bottom < box.Bottom - 0.12 * box.Height OrElse body.Height < 0.48 * box.Height OrElse
                           top.Height < 0.31 * box.Height OrElse top.Height > 0.71 * box.Height OrElse
                           top.Width > 0.55 * box.Height OrElse top.Left - body.Right > 0.3 * box.Height Then Continue For
                        value = word.Value.Substring(0, word.Length - 1) & If(word.Value.EndsWith("2", System.StringComparison.Ordinal), "²", "³")
                    End If
                    line.Text = line.Text.Remove(word.Index, word.Length).Insert(word.Index, value)
                    If i = 0 Then line.FirstWord = value
                    trace($"scan glyph x={box.Left} y={box.Top} verified={If(reference, "roman", "superscript")}")
                Next
            Next
        End Sub

        ' In a dense text column the median cap height is independent of
        ' descenders, line skew, whitespace and OCR's variable line boxes.
        Private Shared Function ScanCapHeight(bitmap As System.Drawing.Bitmap, rows As ScanRow(), pitch As System.Double,
                cancel As System.Action) As System.Double
            Dim heights As New System.Collections.Generic.List(Of System.Double)()
            Dim rowCount As System.Int32 = 0
            For Each row In rows
                cancel()
                Dim terms = System.Text.RegularExpressions.Regex.Matches(row.Geometry.Text, "\S+")
                If terms.Count <> row.Geometry.WordBoxes.Count Then Continue For
                Dim start = heights.Count
                For i As System.Int32 = 0 To terms.Count - 1
                    Dim w = row.Geometry.WordBoxes(i)
                    If w.Height < 0.38 * pitch OrElse w.Height > 0.85 * pitch OrElse w.Width < w.Height OrElse
                        Not System.Text.RegularExpressions.Regex.IsMatch(terms(i).Value, "^[A-Z][a-fh-ik-or-xz]{2,}\.?$|^[A-Z]{2,}\.?$") Then Continue For
                    Dim first = w.Bottom
                    Dim last = w.Top
                    For y As System.Int32 = w.Top To w.Bottom - 1
                        Dim hits As System.Int32 = 0
                        For x As System.Int32 = w.Left To w.Right - 1
                            If bitmap.GetPixel(x, y).GetBrightness() >= 0.55F Then Continue For
                            hits += 1
                            If hits < 2 Then Continue For
                            first = System.Math.Min(first, y)
                            last = y + 1
                            Exit For
                        Next
                    Next
                    If last > first Then heights.Add(last - first)
                Next
                If heights.Count <> start Then rowCount += 1
            Next
            If heights.Count < 10 OrElse rowCount < 6 Then Return 0
            Dim cap = Middle(heights)
            If cap < 0.5 * pitch OrElse cap > 0.7 * pitch OrElse
               heights.Where(Function(h) System.Math.Abs(h - cap) < 0.1 * cap).Count() < 0.75 * heights.Count Then Return 0
            Return cap
        End Function

        ' A line can end prematurely when OCR skips the final word. Look only
        ' within an established text column and require a fresh reading of the
        ' two preceding anchors as well as the unowned ink on the same baseline.
        Private Shared Async Function RecoverScanTailsAsync(bitmap As System.Drawing.Bitmap,
                lines As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout),
                token As System.Threading.CancellationToken, trace As System.Action(Of System.String)) As System.Threading.Tasks.Task
            Dim occupied = lines.SelectMany(Function(r) r.WordBoxes).ToList()
            For Each row In lines
                token.ThrowIfCancellationRequested()
                Dim words = row.WordBoxes
                Dim terms = System.Text.RegularExpressions.Regex.Matches(row.Text, "\S+")
                If words.Count < 2 OrElse words.Count <> terms.Count OrElse
                   Not System.Text.RegularExpressions.Regex.IsMatch(terms(terms.Count - 1).Value, "\p{L}$") Then Continue For
                Dim last = words.Last()
                Dim prior = words(words.Count - 2)
                Dim h = System.Math.Max(last.Height, prior.Height)
                If h < 14 OrElse last.Width < 0.8 * h OrElse last.Left < prior.Right OrElse last.Left - prior.Right > h OrElse
                   System.Math.Abs(last.Bottom - prior.Bottom) > h * 0.42 OrElse last.Right + h >= bitmap.Width Then Continue For
                Dim peers = lines.Where(Function(r) r.WordBoxes.Count >= 4 AndAlso
                    System.Math.Abs(r.WordBoxes(0).Left - words(0).Left) < 0.5 * h AndAlso
                    System.Math.Abs(r.Top - row.Top) < 8 * h AndAlso System.Math.Abs(r.Top - row.Top) > 0.65 * h AndAlso
                    r.WordBoxes.Last().Right > last.Right + h AndAlso r.WordBoxes.Last().Right - r.WordBoxes(0).Left >= 12 * h).ToArray()
                If peers.Length < 2 Then Continue For
                Dim right = System.Math.Min(last.Right + 14 * h, peers.Max(Function(r) r.WordBoxes.Last().Right) + h \ 4)
                Dim top = System.Math.Max(0, System.Math.Min(last.Top, prior.Top) - h \ 5)
                Dim bottom = System.Math.Min(bitmap.Height, System.Math.Max(last.Bottom, prior.Bottom) + h \ 5)
                right = System.Math.Min(right, bitmap.Width)
                For Each other In occupied
                    If other.Left >= last.Right AndAlso other.Top < last.Bottom AndAlso other.Bottom > last.Top Then right = System.Math.Min(right, other.Left)
                Next
                If right - last.Right < 0.7 * h Then Continue For
                Dim firstX As System.Int32 = -1
                Dim endX As System.Int32 = -1
                Dim hits As System.Int32 = 0
                For x As System.Int32 = last.Right + System.Math.Max(2, h \ 12) To right - 1
                    If x - If(endX < 0, last.Right, endX) > h * 0.82 Then Exit For
                    For y As System.Int32 = top To bottom - 1
                        Dim pixel = bitmap.GetPixel(x, y)
                        If System.Math.Max(pixel.R, System.Math.Max(pixel.G, pixel.B)) > 150 Then Continue For
                        If firstX < 0 Then firstX = x
                        endX = x
                        hits += 1
                    Next
                Next
                If firstX < 0 OrElse endX - firstX < 0.45 * h OrElse hits < 0.065 * h * h OrElse
                   firstX - last.Right > System.Math.Max(0.48 * h, 1.45 * (last.Left - prior.Right)) Then Continue For
                Dim cropBox = System.Drawing.Rectangle.FromLTRB(System.Math.Max(0, prior.Left - h \ 6), top,
                    System.Math.Min(right, endX + h \ 4), bottom)
                Using crop = bitmap.Clone(cropBox, System.Drawing.Imaging.PixelFormat.Format24bppRgb)
                    Dim candidates As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout)
                    Try
                        candidates = Await Global.SharedLibrary.SharedLibrary.SharedMethods.ReadTranslationCropAsync(crop, token)
                    Catch ex As System.IO.InvalidDataException
                        trace($"scan tail x={firstX} y={last.Top} proof=unavailable")
                        Continue For
                    End Try
                    If candidates.Count <> 1 Then Continue For
                    Dim c = candidates(0)
                    Dim t = System.Text.RegularExpressions.Regex.Matches(c.Text, "\S+")
                    If c.PixelWidth <> crop.Width OrElse c.PixelHeight <> crop.Height OrElse t.Count < 3 OrElse t.Count <> c.WordBoxes.Count OrElse
                       t(0).Value <> terms(terms.Count - 2).Value OrElse t(1).Value <> terms(terms.Count - 1).Value Then Continue For
                    Dim added As New System.Collections.Generic.List(Of System.Drawing.Rectangle)()
                    Dim valid = True
                    For j As System.Int32 = 0 To c.WordBoxes.Count - 1
                        Dim b = c.WordBoxes(j)
                        b.Offset(cropBox.Location)
                        If j < 2 Then
                            Dim anchor = If(j = 0, prior, last)
                            Dim hit = System.Drawing.Rectangle.Intersect(anchor, b)
                            If hit.Width * hit.Height < 0.64 * System.Math.Max(anchor.Width * anchor.Height, b.Width * b.Height) Then valid = False
                        Else
                            If Not cropBox.Contains(b) OrElse occupied.Any(Function(r) r.IntersectsWith(b)) OrElse
                               b.Left < If(j = 2, last.Right, added.Last().Right) OrElse b.Height < 0.55 * h OrElse
                               b.Height > 1.4 * h OrElse System.Math.Abs(b.Bottom - last.Bottom) > 0.38 * h OrElse
                               Not System.Text.RegularExpressions.Regex.IsMatch(t(j).Value, "^\p{L}[\p{L}\p{M}’'-]+[.,!?;:]?$") Then valid = False
                            added.Add(b)
                        End If
                    Next
                    If Not valid OrElse System.Math.Abs(added(0).Left - firstX) > h * 0.15 OrElse
                       System.Math.Abs(added.Last().Right - endX) > h * 0.15 Then Continue For
                    Dim lower = System.Math.Max(row.Top + row.Height, added.Max(Function(b) b.Bottom))
                    row.Top = System.Math.Min(row.Top, added.Min(Function(b) b.Top))
                    row.Height = lower - row.Top
                    row.Text = row.Text.TrimEnd() & " " & c.Text.Substring(t(2).Index)
                    words.AddRange(added)
                    occupied.AddRange(added)
                    trace($"scan tail x={firstX} y={last.Top} proof=two_anchors newWords={added.Count}")
                End Using
            Next
        End Function

        ' Recover words missed between two OCR anchors. Validate text and coordinates
        ' from the second reading together before changing either representation.
        Private Shared Async Function RecoverScanGapsAsync(bitmap As System.Drawing.Bitmap,
                lines As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout),
                token As System.Threading.CancellationToken, trace As System.Action(Of System.String)) As System.Threading.Tasks.Task
            Dim occupied = lines.SelectMany(Function(line) line.WordBoxes).ToList()
            For Each line In lines
                token.ThrowIfCancellationRequested()
                Dim boxes = line.WordBoxes
                Dim terms = System.Text.RegularExpressions.Regex.Matches(line.Text, "\S+")
                If boxes.Count < 2 OrElse boxes.Count <> terms.Count Then Continue For
                Dim originalCount = boxes.Count
                For i As System.Int32 = originalCount - 1 To 1 Step -1
                    Dim left = boxes(i - 1)
                    Dim right = boxes(i)
                    Dim gap = System.Drawing.Rectangle.FromLTRB(left.Right, System.Math.Min(left.Top, right.Top),
                        right.Left, System.Math.Max(left.Bottom, right.Bottom))
                    If gap.Width < gap.Height * 0.45 OrElse gap.Width > 12 * gap.Height OrElse
                        occupied.Any(Function(b) b.IntersectsWith(gap)) Then Continue For
                    Dim ink As System.Int32 = 0
                    For y As System.Int32 = gap.Top To gap.Bottom - 1
                        For x As System.Int32 = gap.Left To gap.Right - 1
                            If bitmap.GetPixel(x, y).GetBrightness() < 0.52F Then ink += 1
                        Next
                        If ink >= gap.Height Then Exit For
                    Next
                    If ink < gap.Height Then Continue For
                    Dim bounds = System.Drawing.Rectangle.Union(left, right)
                    bounds.Inflate(System.Math.Max(2, gap.Height \ 8), System.Math.Max(2, gap.Height \ 8))
                    bounds.Intersect(New System.Drawing.Rectangle(0, 0, bitmap.Width, bitmap.Height))
                    Using crop = bitmap.Clone(bounds, System.Drawing.Imaging.PixelFormat.Format24bppRgb)
                        Dim proof = Await Global.SharedLibrary.SharedLibrary.SharedMethods.ReadTranslationCropAsync(crop, token)
                        Dim additions As New System.Collections.Generic.List(Of System.Drawing.Rectangle)()
                        Dim values As New System.Collections.Generic.List(Of System.String)()
                        Dim matches As System.Int32 = 0
                        For Each row In proof
                            If row.PixelWidth <> crop.Width OrElse row.PixelHeight <> crop.Height Then Continue For
                            Dim parts = System.Text.RegularExpressions.Regex.Matches(row.Text, "\S+")
                            If parts.Count <> row.WordBoxes.Count Then Continue For
                            Dim coordinates = row.WordBoxes.Select(Function(b)
                                b.Offset(bounds.Location)
                                Return b
                            End Function).ToArray()
                            Dim a = System.Array.FindIndex(coordinates, Function(b) left.Contains(b.Left + b.Width \ 2, b.Top + b.Height \ 2))
                            Dim z = System.Array.FindLastIndex(coordinates, Function(b) right.Contains(b.Left + b.Width \ 2, b.Top + b.Height \ 2))
                            If a < 0 OrElse z <= a + 1 OrElse parts(a).Value <> terms(i - 1).Value OrElse parts(z).Value <> terms(i).Value Then Continue For
                            Dim candidates = coordinates.Skip(a + 1).Take(z - a - 1).ToArray()
                            If candidates.Any(Function(b) b.Width <= 0 OrElse b.Height <= 0 OrElse b.Left < gap.Left OrElse b.Right > gap.Right OrElse
                                b.Top + b.Height / 2 < gap.Top OrElse b.Top + b.Height / 2 >= gap.Bottom OrElse occupied.Any(Function(other) other.IntersectsWith(b))) Then Continue For
                            If System.Linq.Enumerable.Range(1, candidates.Length - 1).Any(Function(j) candidates(j).Left < candidates(j - 1).Right) Then Continue For
                            matches += 1
                            additions.AddRange(candidates)
                            values.AddRange(parts.Cast(Of System.Text.RegularExpressions.Match)().Skip(a + 1).Take(z - a - 1).Select(Function(m) m.Value))
                        Next
                        If matches = 1 Then
                            boxes.InsertRange(i, additions)
                            occupied.AddRange(additions)
                            line.Text = line.Text.Insert(terms(i).Index, System.String.Join(" ", values) & " ")
                            If i = 1 Then line.SecondWordLeft = additions(0).Left
                            Dim bottom = System.Math.Max(line.Top + line.Height, additions.Max(Function(b) b.Bottom))
                            line.Top = System.Math.Min(line.Top, additions.Min(Function(b) b.Top))
                            line.Height = bottom - line.Top
                        End If
                        trace($"scan gap x={gap.Left} y={gap.Top} proofMatches={matches} inserted={If(matches = 1, values.Count, 0)}")
                    End Using
                Next
            Next
        End Function

        ' A disconnected letter stroke can fall outside both original word boxes.
        ' Reread the visible word pair and change text and bounds as a unit only
        ' when the crop confirms the surrounding letters and the unowned pixels.
        Private Shared Async Function RepairScanWordBoundsAsync(bitmap As System.Drawing.Bitmap,
                lines As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout),
                token As System.Threading.CancellationToken, trace As System.Action(Of System.String)) As System.Threading.Tasks.Task
            Dim occupied = lines.SelectMany(Function(line) line.WordBoxes).ToList()
            For Each line In lines
                Dim boxes = line.WordBoxes
                For i As System.Int32 = boxes.Count - 2 To 0 Step -1
                    token.ThrowIfCancellationRequested()
                    Dim terms = System.Text.RegularExpressions.Regex.Matches(line.Text, "\S+")
                    If boxes.Count <> terms.Count Then Exit For
                    Dim left = boxes(i)
                    Dim right = boxes(i + 1)
                    Dim area = System.Drawing.Rectangle.Union(left, right)
                    Dim gap = System.Drawing.Rectangle.FromLTRB(left.Right, System.Math.Max(left.Top, right.Top),
                        right.Left, System.Math.Min(left.Bottom, right.Bottom))
                    If gap.Width < 1 OrElse gap.Height < area.Height * 0.45 OrElse gap.Width > area.Height OrElse
                        occupied.Any(Function(b) b.IntersectsWith(gap)) Then Continue For
                    Dim ink = System.Drawing.Rectangle.Empty
                    For x As System.Int32 = gap.Left To gap.Right - 1
                        For y As System.Int32 = gap.Top To gap.Bottom - 1
                            If bitmap.GetPixel(x, y).GetBrightness() >= 0.65F Then Continue For
                            Dim pixel As New System.Drawing.Rectangle(x, y, 1, 1)
                            ink = If(ink.IsEmpty, pixel, System.Drawing.Rectangle.Union(ink, pixel))
                        Next
                    Next
                    If ink.Height < 0.4 * gap.Height OrElse ink.Width > 0.35 * area.Height Then Continue For
                    Dim bounds = area
                    bounds.Inflate(System.Math.Max(2, area.Height \ 8), System.Math.Max(2, area.Height \ 8))
                    bounds.Intersect(New System.Drawing.Rectangle(0, 0, bitmap.Width, bitmap.Height))
                    Using crop = bitmap.Clone(bounds, System.Drawing.Imaging.PixelFormat.Format24bppRgb)
                        Dim readings = Await Global.SharedLibrary.SharedLibrary.SharedMethods.ReadTranslationCropAsync(crop, token)
                        If readings.Count <> 1 Then Continue For
                        Dim reading = readings(0)
                        Dim parts = System.Text.RegularExpressions.Regex.Matches(reading.Text, "\S+")
                        If reading.PixelWidth <> crop.Width OrElse reading.PixelHeight <> crop.Height OrElse
                            parts.Count <> reading.WordBoxes.Count OrElse (parts.Count <> 1 AndAlso parts.Count <> 2) Then Continue For
                        Dim oldA = terms(i).Value
                        Dim oldB = terms(i + 1).Value
                        Dim merged = parts.Count = 1
                        Dim newBoxes = reading.WordBoxes.Select(Function(b)
                            b.Offset(bounds.Location)
                            Return b
                        End Function).ToArray()
                        Dim valid = newBoxes.Any(Function(b) b.Contains(ink))
                        For j As System.Int32 = 0 To newBoxes.Length - 1
                            Dim prior = If(merged, area, If(j = 0, left, right))
                            Dim fresh = newBoxes(j)
                            Dim overlap = System.Drawing.Rectangle.Intersect(fresh, prior)
                            If overlap.Width * overlap.Height < 0.65 * prior.Width * prior.Height Then valid = False
                            newBoxes(j) = System.Drawing.Rectangle.Union(fresh, prior)
                            Dim expanded = newBoxes(j)
                            If occupied.Any(Function(b) b <> left AndAlso b <> right AndAlso b.IntersectsWith(expanded)) Then valid = False
                        Next
                        If Not valid Then Continue For
                        If merged Then
                            Dim term = parts(0).Value
                            If Not term.StartsWith(oldA, System.StringComparison.OrdinalIgnoreCase) OrElse
                                Not term.EndsWith(oldB, System.StringComparison.OrdinalIgnoreCase) OrElse
                                term.Length < oldA.Length + oldB.Length OrElse term.Length > oldA.Length + oldB.Length + 1 OrElse
                                Not System.Text.RegularExpressions.Regex.IsMatch(term, "\A\p{L}+\z") Then Continue For
                        ElseIf newBoxes(0).Right > newBoxes(1).Left OrElse
                            Not System.String.Equals(oldA, parts(0).Value, System.StringComparison.OrdinalIgnoreCase) OrElse
                            Not System.String.Equals(oldB, parts(1).Value, System.StringComparison.OrdinalIgnoreCase) Then
                            Continue For
                        End If
                        Dim finish = terms(i + 1).Index + terms(i + 1).Length
                        If merged Then line.Text = line.Text.Remove(terms(i).Index, finish - terms(i).Index).Insert(terms(i).Index, parts(0).Value)
                        occupied.Remove(left)
                        occupied.Remove(right)
                        occupied.AddRange(newBoxes)
                        boxes.RemoveRange(i, 2)
                        boxes.InsertRange(i, newBoxes)
                        Dim extent = boxes.Aggregate(Function(a, b) System.Drawing.Rectangle.Union(a, b))
                        line.Top = extent.Top
                        line.Height = extent.Height
                        line.Left = boxes(0).Left
                        line.FirstWord = System.Text.RegularExpressions.Regex.Match(line.Text, "\S+").Value
                        line.FirstWordRight = boxes(0).Right
                        line.SecondWordLeft = If(boxes.Count > 1, boxes(1).Left, -1)
                        trace($"scan word bounds x={ink.Left} y={ink.Top} width={ink.Width} height={ink.Height} merged={merged}")
                    End Using
                Next
            Next
        End Function

        Private Shared Iterator Function ScanProofWords(letters As System.Collections.Generic.IEnumerable(Of UglyToad.PdfPig.Content.Letter)) As System.Collections.Generic.IEnumerable(Of System.Collections.Generic.List(Of UglyToad.PdfPig.Content.Letter))
            Dim group As New System.Collections.Generic.List(Of UglyToad.PdfPig.Content.Letter)()
            For Each glyph In letters
                Dim blank = System.String.IsNullOrWhiteSpace(glyph.Value)
                If group.Count > 0 Then
                    Dim prior = group.Last()
                    Dim gap = glyph.StartBaseLine.X - prior.EndBaseLine.X
                    If blank OrElse gap < -0.35 * prior.PointSize OrElse gap > 0.30 * prior.PointSize OrElse
                        System.Math.Abs(glyph.StartBaseLine.Y - prior.StartBaseLine.Y) > 0.28 * prior.PointSize Then
                        Yield group
                        group = New System.Collections.Generic.List(Of UglyToad.PdfPig.Content.Letter)()
                    End If
                End If
                If Not blank Then group.Add(glyph)
            Next
            If group.Count > 0 Then Yield group
        End Function

        ' Search-layer text proposes a location only. A second read must identify
        ' the word in visible pixels before changing text or its cleanup rectangle.
        Private Shared Async Function CheckScanTokensAsync(page As UglyToad.PdfPig.Content.Page, bitmap As System.Drawing.Bitmap,
                lines As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout),
                identifiers As System.Collections.Generic.HashSet(Of System.String), inspect As System.Func(Of System.String, System.Threading.Tasks.Task(Of System.String)), token As System.Threading.CancellationToken,
                cancel As System.Action, trace As System.Action(Of System.String)) As System.Threading.Tasks.Task
            Dim hidden = page.Letters.Where(Function(g) IsInvisibleText(g)).ToList()
            If hidden.Count = 0 Then Return
            Dim sx = bitmap.Width / page.Width
            Dim sy = bitmap.Height / page.Height
            Dim words = ScanProofWords(hidden)
            Dim allBoxes = lines.SelectMany(Function(l) l.WordBoxes).ToList()
            Dim readings As New System.Collections.Generic.Dictionary(Of System.Drawing.Rectangle, System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout))()
            For Each hint In words
                cancel()
                Dim term = System.String.Concat(hint.Select(Function(g) g.Value))
                Dim digit = System.Text.RegularExpressions.Regex.IsMatch(term, "\A[0-9]\z")
                Dim sectionSign = term = "§"
                If Not digit AndAlso Not sectionSign AndAlso (term.Length < 3 OrElse term.Length > 40 OrElse Not System.Text.RegularExpressions.Regex.IsMatch(term, "\A\p{L}+\z") OrElse
                    Not System.Text.RegularExpressions.Regex.IsMatch(term.Normalize(System.Text.NormalizationForm.FormD), "\p{M}")) Then Continue For
                Dim identifier = Not digit AndAlso System.Text.RegularExpressions.Regex.IsMatch(term, "\p{Ll}\p{Lu}")
                Dim x = (hint.First().StartBaseLine.X + hint.Last().EndBaseLine.X) * 0.5 * sx
                Dim y = page.Height * sy - hint.First().StartBaseLine.Y * sy
                Dim found As Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout = Nothing
                Dim position As System.Int32 = -1
                Dim addWord As System.Boolean = False
                Dim region As System.Drawing.Rectangle = System.Drawing.Rectangle.Empty
                For Each line In lines
                    Dim boxes = line.WordBoxes
                    If boxes.Count = 0 OrElse line.Height <= 0 OrElse y < line.Top + line.Height * 0.42 OrElse
                        y > line.Top + 1.22 * line.Height OrElse x < boxes(0).Left - line.Height * 0.3 OrElse x > boxes.Last().Right + line.Height * 0.3 Then Continue For
                    Dim terms = System.Text.RegularExpressions.Regex.Matches(line.Text, "\S+")
                    If terms.Count <> boxes.Count Then Continue For
                    Dim at = boxes.FindIndex(Function(b) b.Right >= x - line.Height * 0.22)
                    If at < 0 Then Continue For
                    Dim missing = x < boxes(at).Left - line.Height * 0.22
                    Dim area As System.Drawing.Rectangle
                    If missing Then
                        If Not digit OrElse at = 0 OrElse boxes(at).Left - boxes(at - 1).Right > 2.8 * line.Height Then Continue For
                        area = System.Drawing.Rectangle.FromLTRB(boxes(at - 1).Right, CInt(System.Math.Floor(line.Top)), boxes(at).Left,
                            CInt(System.Math.Ceiling(line.Top + line.Height)))
                        If allBoxes.Any(Function(b) b.IntersectsWith(area)) Then Continue For
                        area = IsolatedScanDigit(bitmap, area, x, line.Height)
                        If area.IsEmpty Then Continue For
                    Else
                        Dim current = terms(at).Value
                        If identifier AndAlso System.String.Equals(current, term, System.StringComparison.Ordinal) Then identifiers.Add(term)
                        If digit Then
                            If Not System.Text.RegularExpressions.Regex.IsMatch(current, "\A[Il|]\z") Then Continue For
                        ElseIf sectionSign Then
                            If Not System.Text.RegularExpressions.Regex.IsMatch(current, "\A[5Ss$]\z") OrElse at + 1 >= terms.Count OrElse
                                Not System.Char.IsDigit(terms(at + 1).Value(0)) Then Continue For
                        Else
                            If term.Length <> current.Length OrElse System.Linq.Enumerable.Range(0, term.Length).
                                Count(Function(j) term(j) <> current(j)) <> 1 Then Continue For
                        End If
                        area = boxes(at)
                    End If
                    If found IsNot Nothing Then
                        found = Nothing
                        Exit For
                    End If
                    found = line
                    position = at
                    addWord = missing
                    region = area
                Next
                If found Is Nothing Then Continue For
                Dim pad = System.Math.Max(2, CInt(System.Math.Round(found.Height * 0.10)))
                Dim lineArea = found.WordBoxes.Aggregate(Function(a, b) System.Drawing.Rectangle.Union(a, b))
                lineArea.Inflate(pad, pad)
                Dim extent As New System.Drawing.Rectangle(0, 0, bitmap.Width, bitmap.Height)
                lineArea.Intersect(extent)
                Dim confirmed As System.Boolean = False
                Using crop = bitmap.Clone(lineArea, System.Drawing.Imaging.PixelFormat.Format24bppRgb)
                    Dim proof As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout) = Nothing
                    If Not readings.TryGetValue(lineArea, proof) Then
                        proof = Await Global.SharedLibrary.SharedLibrary.SharedMethods.ReadTranslationCropAsync(crop, token)
                        readings.Add(lineArea, proof)
                    End If
                    For Each reading In proof
                        Dim terms = System.Text.RegularExpressions.Regex.Matches(reading.Text, "\S+")
                        If terms.Count <> reading.WordBoxes.Count OrElse reading.PixelWidth <> crop.Width OrElse reading.PixelHeight <> crop.Height Then Continue For
                        For i As System.Int32 = 0 To terms.Count - 1

                            Dim candidateBox = reading.WordBoxes(i)
                            candidateBox.Offset(lineArea.Location)
                            Dim intersection = System.Drawing.Rectangle.Intersect(region, candidateBox)
                            If intersection.Width * intersection.Height < System.Math.Max(region.Width * region.Height, candidateBox.Width * candidateBox.Height) * 0.55 Then Continue For
                            If System.String.Equals(terms(i).Value, term, System.StringComparison.Ordinal) Then
                                confirmed = True
                                region = System.Drawing.Rectangle.Union(region, candidateBox)
                            ElseIf hint.Count = term.Length AndAlso terms(i).Value.Length = term.Length Then
                                Dim accent = term.Normalize(System.Text.NormalizationForm.FormD)
                                If accent.Length = term.Length + 1 AndAlso accent.Contains(Microsoft.VisualBasic.ChrW(&H308)) AndAlso
                                    accent.Replace(Microsoft.VisualBasic.ChrW(&H308).ToString(), "") = terms(i).Value Then
                                    Dim glyph = hint(accent.IndexOf(Microsoft.VisualBasic.ChrW(&H308)) - 1)
                                    Dim marks As System.Drawing.Rectangle
                                    If HasScanDiaeresis(bitmap, region, glyph.StartBaseLine.X * sx, glyph.EndBaseLine.X * sx, marks) Then
                                        confirmed = True
                                        region = System.Drawing.Rectangle.Union(region, marks)
                                    End If
                                End If
                            End If
                        Next
                    Next
                End Using
                If Not confirmed AndAlso sectionSign AndAlso HasScanSectionSign(bitmap, region) Then
                    confirmed = True
                    trace($"scan proof page={page.Number} x={region.Left} y={region.Top} confirmed=section_shape")
                End If
                If Not confirmed AndAlso (digit OrElse identifier OrElse sectionSign) AndAlso inspect IsNot Nothing Then
                    ' Send visible neighbouring words and point to the disputed word without suggesting an answer.
                    Dim span = region
                    If position > 0 Then span = System.Drawing.Rectangle.Union(span, found.WordBoxes(position - 1))
                    Dim following = If(addWord, position, position + 1)
                    If following < found.WordBoxes.Count Then span = System.Drawing.Rectangle.Union(span, found.WordBoxes(following))
                    Dim bounds = span
                    bounds.Inflate(pad, pad)
                    bounds.Intersect(extent)
                    Dim path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "RedInk-ocr-" & System.Guid.NewGuid().ToString("N") & ".png")
                    Try
                        Using crop As New System.Drawing.Bitmap(bounds.Width, bounds.Height + 12),
                                graphics = System.Drawing.Graphics.FromImage(crop)
                            graphics.Clear(System.Drawing.Color.White)
                            graphics.DrawImage(bitmap, New System.Drawing.Rectangle(0, 0, bounds.Width, bounds.Height), bounds, System.Drawing.GraphicsUnit.Pixel)
                            Dim centreX = region.Left + region.Width \ 2 - bounds.Left
                            graphics.FillPolygon(System.Drawing.Brushes.Red, New System.Drawing.Point() {
                                New System.Drawing.Point(centreX, bounds.Height), New System.Drawing.Point(centreX - 5, bounds.Height + 9),
                                New System.Drawing.Point(centreX + 5, bounds.Height + 9)})
                            crop.Save(path, System.Drawing.Imaging.ImageFormat.Png)
                        End Using
                        Dim transcript = Await inspect(path)
                        confirmed = System.String.Equals(If(transcript, "").Trim(), term, System.StringComparison.Ordinal)
                    Catch ex As System.OperationCanceledException
                        Throw
                    Catch ex As System.Exception
                        cancel()
                        trace($"scan proof page={page.Number} imageRead={ex.GetType().Name}")
                    Finally
                        If System.IO.File.Exists(path) Then System.IO.File.Delete(path)
                    End Try
                End If
                cancel()
                If confirmed Then
                    If identifier Then identifiers.Add(term)
                    Dim original = System.Text.RegularExpressions.Regex.Matches(found.Text, "\S+")(position)
                    If addWord Then
                        found.Text = found.Text.Insert(original.Index, term & " ")
                        found.WordBoxes.Insert(position, region)
                        allBoxes.Add(region)
                        If position = 1 Then found.SecondWordLeft = region.Left
                    Else
                        found.Text = found.Text.Remove(original.Index, original.Length).Insert(original.Index, term)
                        Dim previous = found.WordBoxes(position)
                        If previous <> region AndAlso Not allBoxes.Any(Function(b) b <> previous AndAlso b.IntersectsWith(region)) Then
                            found.WordBoxes(position) = region
                            allBoxes.Remove(previous)
                            allBoxes.Add(region)
                            Dim bottom = System.Math.Max(found.Top + found.Height, region.Bottom)
                            found.Top = System.Math.Min(found.Top, region.Top)
                            found.Height = bottom - found.Top
                            If position = 0 Then
                                found.Left = region.Left
                                found.FirstWordRight = region.Right
                            ElseIf position = 1 Then
                                found.SecondWordLeft = region.Left
                            End If
                        End If
                        If position = 0 Then found.FirstWord = term
                    End If
                End If
                trace($"scan proof page={page.Number} x={region.Left} y={region.Top} missing={addWord} confirmed={confirmed}")
            Next
        End Function

        ' A normalized OCR reading sometimes omits a diaeresis. Only accept the
        ' accented form when two detached dots sit over the corresponding letter.
        Private Shared Function HasScanDiaeresis(bitmap As System.Drawing.Bitmap, box As System.Drawing.Rectangle,
                left As System.Double, right As System.Double, ByRef marks As System.Drawing.Rectangle) As System.Boolean
            Dim x0 = System.Math.Max(box.Left, CInt(System.Math.Floor(left)))
            Dim x1 = System.Math.Min(box.Right, CInt(System.Math.Ceiling(right)))
            Dim y0 = System.Math.Max(0, box.Top - CInt(System.Math.Ceiling(box.Height * 0.25)))
            Dim last = System.Math.Min(box.Bottom - 1, box.Top + box.Height \ 3)
            If x1 <= x0 OrElse last <= y0 Then Return False
            Dim columns(x1 - x0 - 1) As System.Boolean
            Dim start As System.Int32 = -1
            Dim bottom As System.Int32 = -1
            For y As System.Int32 = y0 To last
                Dim occupied As System.Boolean = False
                For x As System.Int32 = x0 To x1 - 1
                    If bitmap.GetPixel(x, y).GetBrightness() < 0.55F Then
                        occupied = True
                        columns(x - x0) = True
                    End If
                Next
                If occupied Then
                    If start < 0 Then start = y
                    bottom = y + 1
                ElseIf start >= 0 Then
                    Dim height = bottom - start
                    If height < 2 OrElse height > box.Height * 0.23 Then Return False
                    Dim widths As New System.Collections.Generic.List(Of System.Int32)()
                    Dim run As System.Int32 = 0
                    For Each ink In columns.Concat({False})
                        If ink Then
                            run += 1
                        ElseIf run > 0 Then
                            widths.Add(run)
                            run = 0
                        End If
                    Next
                    If widths.Count <> 2 OrElse Not widths.All(Function(w) w >= height * 0.5 AndAlso w <= height * 1.8) Then Return False
                    marks = System.Drawing.Rectangle.FromLTRB(x0 + System.Array.IndexOf(columns, True), start,
                        x0 + System.Array.LastIndexOf(columns, True) + 1, bottom)
                    Return True
                End If
            Next
            Return False
        End Function

        Private Shared Function IsolatedScanDigit(bitmap As System.Drawing.Bitmap, area As System.Drawing.Rectangle,
                centre As System.Double, height As System.Double) As System.Drawing.Rectangle
            Dim ink = System.Drawing.Rectangle.Empty
            Dim closed As System.Boolean = False
            For x As System.Int32 = area.Left To area.Right - 1
                Dim top = area.Bottom
                Dim bottom = area.Top
                For y As System.Int32 = area.Top To area.Bottom - 1
                    If bitmap.GetPixel(x, y).GetBrightness() < 0.55F Then
                        top = System.Math.Min(top, y)
                        bottom = y + 1
                    End If
                Next
                If bottom <= top Then
                    If Not ink.IsEmpty Then closed = True
                Else
                    If closed Then Return System.Drawing.Rectangle.Empty
                    Dim stripe = System.Drawing.Rectangle.FromLTRB(x, top, x + 1, bottom)
                    ink = If(ink.IsEmpty, stripe, System.Drawing.Rectangle.Union(ink, stripe))
                End If
            Next
            If ink.IsEmpty OrElse ink.Left <= area.Left OrElse ink.Right >= area.Right OrElse ink.Width > height * 0.85 OrElse
                ink.Height < height * 0.45 OrElse System.Math.Abs(ink.Left + ink.Width / 2.0 - centre) > height * 0.48 Then Return System.Drawing.Rectangle.Empty
            Return ink
        End Function

        ' Use the same ink projection for punctuation, numeric separators and small references.
        Private Shared Function ScanInkColumns(bitmap As System.Drawing.Bitmap, word As System.Drawing.Rectangle) As System.Collections.Generic.List(Of System.Drawing.Rectangle)
            Dim marks As New System.Collections.Generic.List(Of System.Drawing.Rectangle)()
            Dim part As System.Drawing.Rectangle = System.Drawing.Rectangle.Empty
            For x As System.Int32 = word.Left To word.Right - 1
                Dim top = word.Bottom
                Dim bottom = word.Top
                For y As System.Int32 = word.Top To word.Bottom - 1
                    If bitmap.GetPixel(x, y).GetBrightness() < 0.55F Then
                        top = System.Math.Min(top, y)
                        bottom = y + 1
                    End If
                Next
                If bottom > top Then
                    Dim stripe = System.Drawing.Rectangle.FromLTRB(x, top, x + 1, bottom)
                    part = If(part.IsEmpty, stripe, System.Drawing.Rectangle.Union(part, stripe))
                ElseIf Not part.IsEmpty Then
                    marks.Add(part)
                    part = System.Drawing.Rectangle.Empty
                End If
            Next
            If Not part.IsEmpty Then marks.Add(part)
            Return marks
        End Function

        ' An isolated section sign has an open top and bottom curve around a central
        ' loop. Require all three strokes and their handedness, not just a hole in a 5.
        Private Shared Function HasScanSectionSign(bitmap As System.Drawing.Bitmap, region As System.Drawing.Rectangle) As System.Boolean
            Dim parts = ScanInkColumns(bitmap, region)
            If parts.Count <> 1 Then Return False
            Dim box = parts(0)
            If box.Height < 15 OrElse box.Width < 0.3 * box.Height OrElse box.Width > 0.84 * box.Height Then Return False
            Dim upper As System.Int32 = 0
            Dim lower As System.Int32 = 0
            Dim middleRows As System.Int32 = 0
            Dim bars(3) As System.Boolean
            For y As System.Int32 = 0 To box.Height - 1
                Dim left = False, right = False, centre = False
                For x As System.Int32 = 0 To box.Width - 1
                    If bitmap.GetPixel(box.Left + x, box.Top + y).GetBrightness() >= 0.55F Then Continue For
                    Dim u = (x + 0.5) / box.Width
                    If u < 0.36 Then left = True
                    If u > 0.64 Then right = True
                    If u >= 0.43 AndAlso u <= 0.57 Then centre = True
                Next
                Dim v = (y + 0.5) / box.Height
                If left AndAlso Not right AndAlso Not centre AndAlso v < 0.32 Then upper += 1
                If right AndAlso Not left AndAlso Not centre AndAlso v > 0.68 Then lower += 1
                If left AndAlso right AndAlso Not centre AndAlso v > 0.32 AndAlso v < 0.68 Then middleRows += 1
                If centre Then
                    If v < 0.15 Then bars(0) = True
                    If v > 0.2 AndAlso v < 0.45 Then bars(1) = True
                    If v > 0.55 AndAlso v < 0.8 Then bars(2) = True
                    If v > 0.85 Then bars(3) = True
                End If
            Next
            Return bars.All(Function(b) b) AndAlso upper >= 0.07 * box.Height AndAlso lower >= 0.07 * box.Height AndAlso middleRows >= 0.1 * box.Height
        End Function

        Private Shared Function ConfirmRaisedSeparators(bitmap As System.Drawing.Bitmap, word As System.Drawing.Rectangle, candidate As System.String) As System.Boolean
            Dim marks = ScanInkColumns(bitmap, word)
            If marks.Count <> candidate.Length Then Return False
            Dim digits = marks.Where(Function(m, i) System.Char.IsDigit(candidate(i))).ToArray()
            Dim height = Middle(digits.Select(Function(m) CDbl(m.Height)))
            Dim topY = Middle(digits.Select(Function(m) CDbl(m.Top)))
            If height < 6 OrElse digits.Any(Function(m) m.Height < 0.7 * height) Then Return False
            For i As System.Int32 = 0 To marks.Count - 1
                If Not System.Char.IsDigit(candidate(i)) AndAlso (marks(i).Height > 0.5 * height OrElse marks(i).Bottom > topY + height * 0.55 OrElse
                    marks(i).Width > 0.45 * height OrElse System.Math.Abs(marks(i).Top - topY) > height * 0.25) Then Return False
            Next
            Return True
        End Function

        Private Shared Sub ReconcileScanNumbers(page As UglyToad.PdfPig.Content.Page, bitmap As System.Drawing.Bitmap,
                lines As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout),
                cancel As System.Action, trace As System.Action(Of System.String))
            Dim hidden = page.Letters.Where(Function(g) IsInvisibleText(g)).ToArray()
            If hidden.Length = 0 Then Return
            Dim candidates As New System.Collections.Generic.List(Of (Text As System.String, X As System.Double, Y As System.Double))()
            Dim digits As New System.Text.StringBuilder()
            Dim first As UglyToad.PdfPig.Content.Letter = Nothing
            Dim previous As UglyToad.PdfPig.Content.Letter = Nothing
            For Each glyph In hidden.Concat({CType(Nothing, UglyToad.PdfPig.Content.Letter)})
                Dim numeric = glyph IsNot Nothing AndAlso System.Text.RegularExpressions.Regex.IsMatch(glyph.Value, "\A[0-9'’]\z")
                Dim contiguous = numeric AndAlso previous IsNot Nothing AndAlso System.Math.Abs(glyph.StartBaseLine.Y - previous.StartBaseLine.Y) < previous.PointSize * 0.3 AndAlso
                    System.Math.Abs(glyph.StartBaseLine.X - previous.EndBaseLine.X) < previous.PointSize * 0.4
                If Not contiguous AndAlso first IsNot Nothing Then
                    Dim value = digits.ToString()
                    If System.Text.RegularExpressions.Regex.IsMatch(value, "\A[0-9]{1,3}(?:['’][0-9]{3})+\z") Then
                        candidates.Add((value, (first.StartBaseLine.X + previous.EndBaseLine.X) * 0.5 * bitmap.Width / page.Width,
                            (page.Height - first.StartBaseLine.Y) * bitmap.Height / page.Height))
                    End If
                    digits.Clear()
                    first = Nothing
                End If
                If numeric Then
                    If first Is Nothing Then first = glyph
                    digits.Append(glyph.Value)
                End If
                previous = glyph
            Next
            If candidates.Count = 0 Then Return
            For Each line In lines
                cancel()
                Dim words = System.Text.RegularExpressions.Regex.Matches(line.Text, "\S+")
                If words.Count <> line.WordBoxes.Count Then Continue For
                For i As System.Int32 = words.Count - 1 To 0 Step -1
                    Dim literal = words(i).Value
                    If Not System.Text.RegularExpressions.Regex.IsMatch(literal, "\A[0-9]{5,}\z") Then Continue For
                    Dim box = line.WordBoxes(i)
                    Dim matches = candidates.Where(Function(c) c.Text.Length = literal.Length AndAlso c.X >= box.Left AndAlso c.X <= box.Right AndAlso
                        c.Y >= box.Top AndAlso c.Y <= box.Bottom + box.Height * 0.25 AndAlso
                        System.Linq.Enumerable.Range(0, literal.Length).All(Function(k) Not System.Char.IsDigit(c.Text(k)) OrElse c.Text(k) = literal(k))).ToArray()
                    If matches.Length <> 1 Then Continue For
                    If Not ConfirmRaisedSeparators(bitmap, box, matches(0).Text) Then Continue For
                    line.Text = line.Text.Remove(words(i).Index, literal.Length).Insert(words(i).Index, matches(0).Text)
                    If i = 0 Then line.FirstWord = matches(0).Text
                    trace($"scan page={page.Number} numeric separator confirmed by image at x={box.X} y={box.Y}")
                Next
            Next
        End Sub
    End Class
End Namespace
