' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.DirectoryLinks.vb
' Purpose: Keep Analyze TXT links portable and optionally pair extracts with PDFs.
' Architecture: Resolve converter names against a user-selected PDF tree once.
'   Store relative paths locally. Workbook formulas use editable folder cells.
'   Neither source folders nor the PDF inventory enter requests to the model.
' =============================================================================

Option Strict On
Option Explicit On
Option Infer On

Imports XL = Microsoft.Office.Interop.Excel
Imports SLib = SharedLibrary.SharedLibrary.SharedMethods
Imports SourceIO = SharedLibrary.SharedLibrary.ConversionFiles

Partial Public Class ThisAddIn
    Private NotInheritable Class DirectoryLinks
        Public ReportLabels As System.Collections.Generic.Dictionary(Of System.String, System.String)
        Public ReadOnly TextRoot As System.String
        Public ReadOnly PdfRoot As System.String
        Public ReadOnly Portable As System.Boolean
        Public TextReference As System.String
        Public PdfReference As System.String
        Public WithoutLink As System.Int32
        Public DoubleClickCells As System.Int32
        Private plainPaths As System.Int32

        Public ReadOnly Property MissingOriginals As System.Int32
            Get
                Return unresolved.Count
            End Get
        End Property
        Private ReadOnly originals As New System.Collections.Generic.Dictionary(Of System.String, System.String)(System.StringComparer.OrdinalIgnoreCase)
        Private ReadOnly unresolved As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)

        Public Sub New(textFolder As System.String, pdfFolder As System.String, relative As System.Boolean)
            TextRoot = textFolder
            PdfRoot = pdfFolder
            Portable = relative
        End Sub

        Public ReadOnly Property WithPdf As System.Boolean
            Get
                Return Not System.String.IsNullOrEmpty(PdfRoot)
            End Get
        End Property

        Public ReadOnly Property Summary As System.String
            Get
                Dim result = If(Portable, vbCrLf & "Save the workbook in the selected text folder for relative links.", System.String.Empty)
                If unresolved.Count > 0 Then result &= vbCrLf & $"Missing or ambiguous PDF matches: {unresolved.Count}."
                If DoubleClickCells > 0 Then result &= vbCrLf & $"To open long paths or paths containing #, double-click the blue file name with Red Ink active ({DoubleClickCells} cells)."
                If WithoutLink > plainPaths Then result &= vbCrLf & $"Excel could not create {WithoutLink - plainPaths} file links."
                If plainPaths > 0 Then result &= vbCrLf & $"Excel could not store the link formula in {plainPaths} cell(s). Use the displayed relative paths with the folder cells."
                Return result
            End Get
        End Property

        Private Sub Register(stem As System.String, original As System.String)
            Dim known As System.String = Nothing
            If Not originals.TryGetValue(stem, known) Then
                originals.Add(stem, original)
            ElseIf Not System.String.Equals(known, original, System.StringComparison.Ordinal) Then
                ' Never guess between two different originals for one extract.
                originals(stem) = Nothing
            End If
        End Sub

        Public Sub IndexOriginals(search As System.IO.SearchOption, conversionRoot As System.String,
                skipped As System.Collections.Generic.List(Of System.String), token As System.Threading.CancellationToken)
            Dim roots = New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase) From {TextRoot}
            If Not System.String.IsNullOrWhiteSpace(conversionRoot) Then roots.Add(conversionRoot)
            For Each path In SourceIO.InventoryWithoutLinks(PdfRoot, search, skipped, token)
                token.ThrowIfCancellationRequested()
                If Not System.String.Equals(System.IO.Path.GetExtension(path), ".pdf", System.StringComparison.OrdinalIgnoreCase) Then Continue For
                Dim relative = DirectorySourceName(PdfRoot, path)
                Register(relative, relative)
                For Each root In roots
                    ' All calculations are lexical. Never access the old location.
                    Dim logical = System.IO.Path.Combine(root, relative)
                    If Not NeedsFittedStem(logical) Then Continue For
                    Register(DirectorySourceName(root, FittedStem(logical, root)), relative)
                    Register(DirectorySourceName(root, FittedStem(logical, System.String.Empty)), relative)
                    Dim previous = FormerRootStem(logical, root)
                    If previous IsNot Nothing Then Register(DirectorySourceName(root, previous), relative)
                Next
            Next
        End Sub

        Public Function CheckPdfSelection(files As System.String(), first As System.Int32, last As System.Int32,
                token As System.Threading.CancellationToken) As System.String
            Dim expected As System.Int32 = 0
            Dim matched As System.Int32 = 0
            For i As System.Int32 = first - 1 To last - 1
                token.ThrowIfCancellationRequested()
                Dim stem = ExtractStem(DirectorySourceName(TextRoot, files(i)))
                If Not stem.EndsWith(".pdf", System.StringComparison.OrdinalIgnoreCase) Then Continue For
                expected += 1
                Dim original As System.String = Nothing
                If originals.TryGetValue(stem, original) AndAlso original IsNot Nothing Then matched += 1
            Next
            If expected = 0 Then Return "No selected text file has a PDF extract name (.pdf.txt or .pdf.md)."
            If matched = expected Then Return System.String.Empty
            Return $"Matched {matched} of {expected} selected PDF extracts. Check the original folder. Missing or ambiguous matches will be marked in the PDF column."
        End Function

        Private Shared Function ExtractStem(relative As System.String) As System.String
            Return relative.Substring(0, relative.Length - System.IO.Path.GetExtension(relative).Length)
        End Function

        Private Function BaseText(folder As System.String) As System.String
            If Not Portable Then Return folder
            Dim anchor = TextRoot.TrimEnd("\"c)
            Dim target = folder.TrimEnd("\"c)
            If System.String.Equals(anchor, target, System.StringComparison.OrdinalIgnoreCase) Then Return "."
            If anchor.StartsWith(target & "\", System.StringComparison.OrdinalIgnoreCase) Then
                Dim depth = anchor.Substring(target.Length + 1).Split("\"c).Length
                Return System.String.Join("\", System.Linq.Enumerable.Repeat("..", depth))
            End If
            If target.StartsWith(anchor & "\", System.StringComparison.OrdinalIgnoreCase) Then Return "." & target.Substring(anchor.Length)
            Dim parent = SourceIO.Parent(anchor)
            If Not System.String.IsNullOrEmpty(parent) AndAlso target.StartsWith(parent.TrimEnd("\"c) & "\", System.StringComparison.OrdinalIgnoreCase) Then
                Return "..\" & DirectorySourceName(parent, target)
            End If
            ' A separate drive or share needs its own editable base.
            Return folder
        End Function

        Private Shared Function WriteBase(sheet As XL.Worksheet, row As System.Int32, col As System.Int32,
                title As System.String, folder As System.String, original As System.String) As System.String
            Dim labelCell = DirectCast(sheet.Cells(row, col), XL.Range)
            Dim valueCell = DirectCast(sheet.Cells(row, col + 1), XL.Range)
            labelCell.Value2 = title
            valueCell.NumberFormat = "@"
            valueCell.Value2 = folder
            RegisterDirectoryBase(valueCell, original, folder)
            valueCell.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(255, 242, 204))
            valueCell.WrapText = True
            Return "'" & sheet.Name.Replace("'", "''") & "'!" & valueCell.Address(True, True, XL.XlReferenceStyle.xlA1)
        End Function

        Public Sub WriteBases(sheet As XL.Worksheet, row As System.Int32, col As System.Int32, profile As System.Boolean)
            If profile AndAlso ReportLabels Is Nothing Then ReportLabels = DirectoryAnalysisProfile.DirectoryDefaultLabels()
            TextReference = WriteBase(sheet, row, col, If(profile, ReportLabels("textRoot"), "Text folder (editable)"), BaseText(TextRoot), TextRoot)
            If WithPdf Then PdfReference = WriteBase(sheet, row + 1, col, If(profile, ReportLabels("pdfRoot"), "PDF folder (editable)"), BaseText(PdfRoot), PdfRoot)
        End Sub

        ' Quote only literal filename components. Split long Excel string constants
        ' without dividing a UTF-16 surrogate pair.
        Private Shared Function Literal(value As System.String) As System.String
            Dim parts As New System.Collections.Generic.List(Of System.String)()
            Dim offset As System.Int32 = 0
            Dim quote = System.Convert.ToChar(34).ToString()
            While offset < value.Length
                Dim length = System.Math.Min(240, value.Length - offset)
                If System.Char.IsHighSurrogate(value(offset + length - 1)) Then length -= 1
                If length = 0 Then Throw New System.IO.InvalidDataException("Invalid filename.")
                parts.Add(quote & value.Substring(offset, length).Replace(quote, quote & quote) & quote)
                offset += length
            End While
            Return System.String.Join("&", parts)
        End Function

        ' One range assignment per link column. No model or file text is a formula.
        Public Sub WriteBlock(sheet As XL.Worksheet, firstRow As System.Int32, fileColumn As System.Int32,
                pdfColumn As System.Int32, paths As System.String(), preview As System.Boolean,
                warn As System.Action(Of System.Int32, System.String))
            Dim textLinks(paths.Length - 1, 0) As System.Object
            Dim pdfLinks(paths.Length - 1, 0) As System.Object
            Dim specialCount As System.Int32 = 0
            Try
                Dim textBase = TextRoot
                Dim pdfBase = PdfRoot
                For i As System.Int32 = 0 To paths.Length - 1
                    Dim relative = DirectorySourceName(TextRoot, paths(i))
                    textLinks(i, 0) = LinkFormula(TextReference, relative, NeedsDoubleClick(textBase, relative))
                    If NeedsDoubleClick(textBase, relative) Then
                        specialCount += 1
                    End If
                    If Not WithPdf Then Continue For
                    Dim stem = ExtractStem(relative)
                    Dim original As System.String = Nothing
                    If originals.TryGetValue(stem, original) AndAlso original IsNot Nothing Then
                        pdfLinks(i, 0) = LinkFormula(PdfReference, original, NeedsDoubleClick(pdfBase, original))
                        If NeedsDoubleClick(pdfBase, original) Then
                            specialCount += 1
                        End If
                    ElseIf stem.EndsWith(".pdf", System.StringComparison.OrdinalIgnoreCase) Then
                        pdfLinks(i, 0) = If(originals.ContainsKey(stem), "[PDF ambiguous]", "[PDF missing]")
                        unresolved.Add(relative)
                    End If
                Next
                WriteFormulaColumn(sheet, firstRow, fileColumn, textLinks)
                If WithPdf Then WriteFormulaColumn(sheet, firstRow, pdfColumn, pdfLinks)
            Catch ex As System.Exception
                LogDirectoryEvent($"Link block at row {firstRow}: {ex.GetType().Name}. Trying individual cells.")
                Dim startCount = WithoutLink
                Dim startPlain = plainPaths
                Dim startSpecial = DoubleClickCells
                For i As System.Int32 = 0 To paths.Length - 1
                    Dim priorPlain = plainPaths
                    WriteLinks(sheet, firstRow + i, fileColumn, pdfColumn, paths(i))
                    If Not preview AndAlso plainPaths > priorPlain Then
                        If ReportLabels Is Nothing Then
                            warn(i, $"Excel konnte in «{sheet.Name}», Zeile {firstRow + i}, keinen Link speichern. Öffnen Sie den angezeigten Pfad im Text- bzw. PDF-Ordner über den Explorer.")
                        Else
                            warn(i, ReportLabels("noFormula") &
                                " · " & sheet.Name & " · " & ReportLabels("line") & " " & (firstRow + i).ToString())
                        End If
                    End If
                Next
                If preview Then
                    WithoutLink = startCount
                    plainPaths = startPlain
                    DoubleClickCells = startSpecial
                End If
                Return
            End Try
            If preview Then Return
            DoubleClickCells += specialCount
        End Sub

        Private Shared Function NeedsDoubleClick(folder As System.String, relative As System.String) As System.Boolean
            Dim address = System.IO.Path.Combine(folder, relative)
            Return address.Length > 255 OrElse address.Contains("#")
        End Function

        Private Shared Sub WriteFormulaColumn(sheet As XL.Worksheet, firstRow As System.Int32, column As System.Int32, formulas As System.Object(,))
            Dim area = DirectoryArea(sheet, firstRow, column, formulas.GetLength(0), 1)
            area.NumberFormat = "General"
            area.Formula = formulas
            area.Font.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(5, 99, 193))
            area.Font.Underline = XL.XlUnderlineStyle.xlUnderlineStyleSingle
        End Sub

        Private Shared Function LinkFormula(reference As System.String, relative As System.String, special As System.Boolean) As System.String
            Dim part = Literal(relative)
            Dim location = reference & "&IF(RIGHT(" & reference & ",1)=" & Literal("\") & ",""""," & Literal("\") & ")&" & part
            ' Excel can treat an IF containing an unused HYPERLINK as a link with
            ' no destination. Emit a direct hyperlink or a plain marked formula.
            Dim formula = If(special, DirectoryLinkPrefix & reference & ")=0)," & part & "," & part & ")",
                DirectLinkPrefix & location & "," & part & ")")
            If formula.Length > 8192 Then Throw New System.IO.InvalidDataException("Excel formula limit.")
            Return formula
        End Function

        Private Function PutLink(cell As XL.Range, reference As System.String, relative As System.String, root As System.String) As System.Boolean
            cell.NumberFormat = "@"
            cell.Value2 = relative
            cell.WrapText = True
            Try
                Dim formula = LinkFormula(reference, relative, NeedsDoubleClick(root, relative))
                cell.NumberFormat = "General"
                cell.Formula = formula
                cell.Font.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(5, 99, 193))
                cell.Font.Underline = XL.XlUnderlineStyle.xlUnderlineStyleSingle
                If NeedsDoubleClick(root, relative) Then DoubleClickCells += 1
                Return True
            Catch ex As System.Exception
                plainPaths += 1
                cell.NumberFormat = "@"
                cell.Value2 = relative
                LogDirectoryEvent("Excel link formula failed (" & ex.GetType().Name & "). Kept the relative path.")
            End Try
            WithoutLink += 1
            Return False
        End Function

        Public Function WriteLinks(sheet As XL.Worksheet, row As System.Int32, fileColumn As System.Int32,
                pdfColumn As System.Int32, fullPath As System.String) As System.Boolean
            Dim relative = DirectorySourceName(TextRoot, fullPath)
            Dim success = PutLink(DirectCast(sheet.Cells(row, fileColumn), XL.Range), TextReference, relative, TextRoot)
            If Not WithPdf Then Return success
            Dim cell = DirectCast(sheet.Cells(row, pdfColumn), XL.Range)
            Dim stem = ExtractStem(relative)
            Dim original As System.String = Nothing
            If originals.TryGetValue(stem, original) AndAlso original IsNot Nothing Then
                If Not PutLink(cell, PdfReference, original, PdfRoot) Then success = False
            ElseIf System.String.Equals(System.IO.Path.GetExtension(stem), ".pdf", System.StringComparison.OrdinalIgnoreCase) Then
                cell.NumberFormat = "@"
                cell.Value2 = If(originals.ContainsKey(stem), "[PDF ambiguous]", "[PDF missing]")
                unresolved.Add(relative)
            Else
                cell.ClearContents()
            End If
            Return success
        End Function
    End Class

    ' Retain only the two generated base cells for the first save. Never retain
    ' the PDF inventory, checkpoint or report rows through an Excel event.
    Private NotInheritable Class PendingDirectoryBase
        Public Book As XL.Workbook
        Public Cell As XL.Range
        Public Absolute As System.String
        Public Relative As System.String
    End Class

    Private Shared ReadOnly pendingDirectoryBases As New System.Collections.Generic.List(Of PendingDirectoryBase)()
    Private Shared directorySaveEvents As System.Boolean

    Private Shared Sub RegisterDirectoryBase(cell As XL.Range, absolute As System.String, relative As System.String)
        If Not directorySaveEvents OrElse absolute = relative Then Return
        Dim book = DirectCast(cell.Worksheet.Parent, XL.Workbook)
        If Not System.String.IsNullOrEmpty(book.Path) OrElse Not Globals.ThisAddIn.Application.EnableEvents Then Return
        pendingDirectoryBases.Add(New PendingDirectoryBase With {.Book = book, .Cell = cell, .Absolute = absolute, .Relative = relative})
        cell.Value2 = absolute
    End Sub

    Private Shared Sub MakeDirectoryPortable(book As XL.Workbook)
        For i As System.Int32 = pendingDirectoryBases.Count - 1 To 0 Step -1
            Dim item = pendingDirectoryBases(i)
            If item.Book IsNot book Then Continue For
            Try
                If Not System.Convert.ToBoolean(item.Cell.HasFormula) AndAlso
                        System.String.Equals(TryCast(item.Cell.Value2, System.String), item.Absolute, System.StringComparison.Ordinal) Then
                    item.Cell.Value2 = item.Relative
                End If
            Catch ex As System.Exception
                LogDirectoryEvent("Portable base conversion failed: " & ex.GetType().Name)
                SLib.ShowCustomMessageBox("Check the yellow folder cells before moving this report. Excel could not make a link base relative.")
            Finally
                pendingDirectoryBases.RemoveAt(i)
            End Try
        Next
    End Sub

    Private Sub DirectoryWorkbookBeforeSave(book As XL.Workbook, saveAsUI As System.Boolean, ByRef cancel As System.Boolean)
        If Not cancel Then MakeDirectoryPortable(book)
    End Sub

    Private Sub DirectoryWorkbookBeforeClose(book As XL.Workbook, ByRef cancel As System.Boolean)
        If Not cancel Then MakeDirectoryPortable(book)
    End Sub

    ' Only an explicit double-click on a marked Analyze TXT formula can reach this
    ' fallback. Normal Excel links are usable without the add-in.
    Private Const DirectLinkPrefix As System.String = "=HYPERLINK(T(N(""RI_TXT_LINK""))&"
    Private Const DirectoryLinkPrefix As System.String = "=IF(OR(N(""RI_TXT_LINK""),LEN("

    Private Sub DirectoryLinkDoubleClick(sh As System.Object, target As XL.Range, ByRef cancel As System.Boolean)
        If cancel OrElse target Is Nothing Then Return
        Try
            If System.Convert.ToInt64(target.CountLarge) <> 1 Then Return
            Dim formula = TryCast(target.Formula, System.String)
            If formula Is Nothing Then Return
            Dim direct = formula.StartsWith(DirectLinkPrefix, System.StringComparison.OrdinalIgnoreCase)
            If Not direct AndAlso Not formula.StartsWith(DirectoryLinkPrefix, System.StringComparison.OrdinalIgnoreCase) Then Return
            Dim current = TryCast(sh, XL.Worksheet)
            If current Is Nothing Then Return
            Dim expression = formula.Substring(If(direct, DirectLinkPrefix.Length, DirectoryLinkPrefix.Length))
            Dim match = System.Text.RegularExpressions.Regex.Match(expression,
                "\A(?:(?:'((?:[^']|'')+)'|([^'!(),]+))!)?(\$[A-Za-z]{1,3}\$[1-9][0-9]{0,6})(?:\)=0\)?,|&IF\()")
            If Not match.Success Then Return
            Dim sheetName = If(match.Groups(1).Success, match.Groups(1).Value.Replace("''", "'"), match.Groups(2).Value)
            Dim book = DirectCast(current.Parent, XL.Workbook)
            Dim owner = If(sheetName.Length = 0, current, DirectCast(book.Worksheets.Item(sheetName), XL.Worksheet))
            Dim rootCell = owner.Range(match.Groups(3).Value)
            If System.Convert.ToBoolean(rootCell.HasFormula) Then Return
            Dim root = TryCast(rootCell.Value2, System.String)
            Dim relative = TryCast(target.Value2, System.String)
            If System.String.IsNullOrWhiteSpace(root) OrElse System.String.IsNullOrWhiteSpace(relative) Then Return
            If System.IO.Path.IsPathRooted(relative) OrElse relative.Contains(":") OrElse relative.Contains("/") Then Return
            For Each segment In relative.Split("\"c)
                If segment.Length = 0 OrElse segment = "." OrElse segment = ".." OrElse segment.EndsWith(".") OrElse segment.EndsWith(" ") OrElse
                        segment.IndexOfAny(System.IO.Path.GetInvalidFileNameChars()) >= 0 Then Return
            Next
            Select Case System.IO.Path.GetExtension(relative).ToLowerInvariant()
                Case ".txt", ".md", ".pdf"
                Case Else
                    Return
            End Select
            cancel = True
            root = root.Trim().Replace("/"c, "\"c)
            If Not System.IO.Path.IsPathRooted(root) Then
                If System.String.IsNullOrEmpty(book.Path) Then
                    SLib.ShowCustomMessageBox("Save the workbook in the text folder before opening relative links.")
                    Return
                End If
                root = System.IO.Path.GetFullPath(System.IO.Path.Combine(book.Path, root))
            End If
            If Not System.Text.RegularExpressions.Regex.IsMatch(root, "\A(?:[A-Za-z]:\\|\\\\[^\\?.][^\\]*\\[^\\]+)") Then Return
            Dim path = System.IO.Path.Combine(root, relative)
            If path.IndexOf(":"c, 2) >= 0 OrElse path.IndexOfAny(System.IO.Path.GetInvalidPathChars()) >= 0 Then Return
            If SLib.ShowCustomYesNoBox("Open this document in its default application?" & vbCrLf & path,
                    "Open file", "Cancel", "Analyze TXT") <> 1 Then Return
            If Not SourceIO.Exists(path) Then Throw New System.IO.FileNotFoundException("Check the editable folder cell and the file name.")
            Dim openPath = SourceIO.ShellFilePath(path)
            Using opened = System.Diagnostics.Process.Start(New System.Diagnostics.ProcessStartInfo(openPath) With {.UseShellExecute = True, .Verb = "open"})
            End Using
        Catch ex As System.Exception
            If cancel Then SLib.ShowCustomMessageBox("Could not open the file. " & ex.Message, "Analyze TXT")
        End Try
    End Sub
End Class
