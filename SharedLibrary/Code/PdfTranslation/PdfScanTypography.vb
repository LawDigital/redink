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
                token As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of System.Boolean)
            Dim words = row.WordBoxes
            Dim terms = System.Text.RegularExpressions.Regex.Matches(row.Text, "\S+")
            Dim tails = System.Text.RegularExpressions.Regex.Matches(fragment.Text, "\S+")
            If words.Count < 4 OrElse words.Count <> terms.Count OrElse tails.Count <> fragment.WordBoxes.Count OrElse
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
            Dim expected = (New System.Drawing.Rectangle() {anchor}).Concat(fragment.WordBoxes).ToArray()
            Dim area = expected.Aggregate(Function(a, b) System.Drawing.Rectangle.Union(a, b))
            area.Inflate(System.Math.Max(2, h \ 8), System.Math.Max(2, h \ 8))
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
                    Dim value = If(i = 0, terms(terms.Count - 1).Value, tails(i - 1).Value)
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
        Private Shared Async Function JoinScanFragmentsAsync(lines As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.SharedMethods.OcrLineLayout),
                bitmap As System.Drawing.Bitmap, token As System.Threading.CancellationToken, cancel As System.Action, trace As System.Action(Of System.String)) As System.Threading.Tasks.Task
            Dim candidates = lines.Where(Function(r) r.WordBoxes.Count >= 1 AndAlso r.WordBoxes.Count <= 2 AndAlso Not System.String.IsNullOrWhiteSpace(r.Text) AndAlso
                    Not ListPrefix.IsMatch(r.Text.Trim())).ToArray()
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
                        Dim verified = Await ConfirmScanTailAsync(row, fragment, bitmap, token)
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

        Private Shared Function ScanStroke(bitmap As System.Drawing.Bitmap, boxes As System.Collections.Generic.IEnumerable(Of System.Drawing.Rectangle)) As System.Double
            Dim widths As New System.Collections.Generic.List(Of System.Double)()
            For Each box In boxes.Where(Function(b) b.Width >= b.Height AndAlso b.Height >= 6)
                Dim runs As New System.Collections.Generic.List(Of System.Double)()
                Dim stepY = System.Math.Max(1, box.Height \ 12)
                For y As System.Int32 = box.Top + stepY To box.Bottom - 1 Step stepY
                    Dim run As System.Int32 = 0
                    For x As System.Int32 = box.Left To box.Right - 1
                        If bitmap.GetPixel(x, y).GetBrightness() < 0.52F Then
                            run += 1
                        ElseIf run > 0 Then
                            runs.Add(run)
                            run = 0
                        End If
                    Next
                    If run > 0 Then runs.Add(run)
                Next
                If runs.Count >= 12 Then widths.Add(Middle(runs))
            Next
            Return Middle(widths)
        End Function

        Private Shared Sub MeasureScanTypography(rows As System.Collections.Generic.List(Of ScanRow), bitmap As System.Drawing.Bitmap,
                scaleY As System.Double, cancel As System.Action, trace As System.Action(Of System.String))
            Dim evidence = rows.Where(Function(r) r.Geometry.WordBoxes.Count >= 4 AndAlso r.Anchor.Centre < 0).
                OrderBy(Function(r) r.Geometry.Top).ToArray()
            If evidence.Length < 5 Then Return
            Dim height = Middle(evidence.Select(Function(r) r.Geometry.Height))
            Dim spacings As New System.Collections.Generic.List(Of System.Double)()
            For i As System.Int32 = 1 To evidence.Length - 1
                Dim a = evidence(i - 1).Geometry
                Dim b = evidence(i).Geometry
                Dim stepY = b.Top + b.Height / 2 - a.Top - a.Height / 2
                If stepY >= 0.92 * height AndAlso stepY <= 1.8 * height AndAlso System.Math.Abs(b.Left - a.Left) <= height * 2 Then spacings.Add(stepY)
            Next
            If spacings.Count < 4 Then Return
            Dim pitch = Middle(spacings)
            If spacings.Where(Function(s) System.Math.Abs(s - pitch) <= pitch * 0.12).Count() < spacings.Count * 0.7 Then Return
            Dim strokes As New System.Collections.Generic.Dictionary(Of ScanRow, System.Double)()
            For Each row In rows
                cancel()
                strokes(row) = ScanStroke(bitmap, row.Geometry.WordBoxes)
            Next
            Dim stroke = Middle(evidence.Where(Function(r) strokes(r) > 0 AndAlso System.Math.Abs(r.Geometry.Height - height) < height * 0.25).
                Select(Function(r) strokes(r)))
            Dim pointSize = System.Math.Round(2 * 0.81 * pitch * scaleY, System.MidpointRounding.AwayFromZero) / 2
            If stroke <= 0 OrElse pointSize <= 0 Then Return
            For Each row In rows
                If row.Anchor.Centre >= 0 OrElse row.Geometry.Height < height * 0.62 OrElse row.Geometry.Height > height * 1.23 Then Continue For
                row.Anchor.ScanPointSize = pointSize
                row.Anchor.Strong = strokes(row) >= stroke * 1.4 AndAlso strokes(row) >= stroke + 1
            Next
            trace(System.FormattableString.Invariant($"scan typography pitchPx={pitch:F2} bodyPt={pointSize:F2} strokePx={stroke:F2} assigned={rows.Where(Function(r) r.Anchor.ScanPointSize > 0).Count()} bold={rows.Where(Function(r) r.Anchor.Strong).Count()}"))
        End Sub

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
                If Not digit AndAlso (term.Length < 3 OrElse term.Length > 40 OrElse Not System.Text.RegularExpressions.Regex.IsMatch(term, "\A\p{L}+\z") OrElse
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
                If Not confirmed AndAlso (digit OrElse identifier) AndAlso inspect IsNot Nothing Then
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

        Private Shared Function ConfirmRaisedSeparators(bitmap As System.Drawing.Bitmap, word As System.Drawing.Rectangle, candidate As System.String) As System.Boolean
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
