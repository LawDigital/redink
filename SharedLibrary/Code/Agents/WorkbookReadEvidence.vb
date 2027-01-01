' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: WorkbookReadEvidence.vb
' Purpose: Verify literal worksheet data returned by an alternative reader.
' Architecture: Resolve worksheet parts through the workbook relationships. Bind
' the expected cells to a bounded source snapshot. Leave uncertain reads open.
' =============================================================================
Option Strict On
Option Explicit On

Imports System.Linq
Imports DocumentFormat.OpenXml.Packaging
Imports Newtonsoft.Json.Linq
Imports System.Xml.Linq

Namespace Agents
    Public NotInheritable Class WorkbookReadEvidence
        Public Const MaxCells As System.Int32 = 16384
        Public Const MaxSourceBytes As System.Int32 = 4194304
        Private Shared ReadOnly Main As System.Xml.Linq.XNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        Private Shared ReadOnly Rel As System.Xml.Linq.XNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

        Public Shared Function RequestIdentity(path As System.String, version As System.String, sheet As System.String,
                                               liveAddress As System.String) As System.String
            If System.String.IsNullOrEmpty(version) Then Return Nothing
            Dim key = Newtonsoft.Json.JsonConvert.SerializeObject(New System.String() {
                System.IO.Path.GetFullPath(path).ToUpperInvariant(), version, If(sheet, "").ToUpperInvariant(), liveAddress?.ToUpperInvariant()})
            Return TextFileSnapshot.ComputeHash(System.Text.Encoding.UTF8.GetBytes(key))
        End Function

        Public Shared Function Version(path As System.String) As System.String
            Try
                If System.String.IsNullOrEmpty(path) OrElse Not System.String.Equals(System.IO.Path.GetExtension(path), ".xlsx", System.StringComparison.OrdinalIgnoreCase) Then Return Nothing
                Using stream As New System.IO.FileStream(path, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.Read)
                    If stream.Length > MaxSourceBytes Then Return Nothing
                    Return RedInkPythonAgentClient.ComputeSha256(stream)
                End Using
            Catch ex As System.Exception
                Return Nothing
            End Try
        End Function

        Private Shared Function LoadPart(part As OpenXmlPart) As System.Xml.Linq.XElement
            Using stream = part.GetStream(System.IO.FileMode.Open, System.IO.FileAccess.Read)
                Dim settings As New System.Xml.XmlReaderSettings With {
                    .DtdProcessing = System.Xml.DtdProcessing.Prohibit, .XmlResolver = Nothing, .MaxCharactersInDocument = 16777216}
                Using reader = System.Xml.XmlReader.Create(stream, settings)
                    Return System.Xml.Linq.XElement.Load(reader, System.Xml.Linq.LoadOptions.PreserveWhitespace)
                End Using
            End Using
        End Function

        Private Shared Function ColumnNumber(letters As System.String) As System.Int32
            Dim value As System.Int32 = 0
            For Each letter In letters
                value = value * 26 + System.Convert.ToInt32(letter) - 64
            Next
            Return value
        End Function

        Private Shared Function ColumnLetters(index As System.Int32) As System.String
            Dim value As System.String = ""
            While index > 0
                index -= 1
                value = System.Convert.ToChar(65 + index Mod 26) & value
                index \= 26
            End While
            Return value
        End Function

        Private Shared Function RangeCells(address As System.String) As System.Collections.Generic.HashSet(Of System.String)
            Dim match = System.Text.RegularExpressions.Regex.Match(address.ToUpperInvariant(),
                "\A\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})(?::\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6}))?\z")
            If Not match.Success Then Return Nothing
            Dim c1 = ColumnNumber(match.Groups(1).Value)
            Dim r1 = System.Int32.Parse(match.Groups(2).Value, System.Globalization.CultureInfo.InvariantCulture)
            Dim c2 = If(match.Groups(3).Success, ColumnNumber(match.Groups(3).Value), c1)
            Dim r2 = If(match.Groups(4).Success, System.Int32.Parse(match.Groups(4).Value, System.Globalization.CultureInfo.InvariantCulture), r1)
            If c1 > c2 OrElse r1 > r2 OrElse c2 > 16384 OrElse r2 > 1048576 OrElse CLng(c2-c1+1) * (r2-r1+1) > MaxCells Then Return Nothing
            Dim cells As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.Ordinal)
            For col As System.Int32 = c1 To c2
                Dim prefix = ColumnLetters(col)
                For row As System.Int32 = r1 To r2
                    cells.Add(prefix & row.ToString(System.Globalization.CultureInfo.InvariantCulture))
                Next
            Next
            Return cells
        End Function

        ' The generic alternative result is a map of sheet names to absolute A1 cell maps.
        ' An explicit range includes empty positions. A whole sheet includes every populated cell.
        Public Shared Function Capture(path As System.String, originalVersion As System.String, sheet As System.String,
                                       Optional liveAddress As System.String = Nothing) As ToolCallSequencing.InputReadRequirement
            If System.String.IsNullOrEmpty(originalVersion) Then Return Nothing
            Try
                Dim requested As System.Collections.Generic.HashSet(Of System.String) = Nothing
                If liveAddress IsNot Nothing Then
                    requested = RangeCells(liveAddress)
                    If requested Is Nothing Then Return Nothing
                End If
                Dim fileLength As System.Int64
                Dim expected As New Newtonsoft.Json.Linq.JObject()
                Using source As New System.IO.FileStream(path, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.Read)
                    fileLength = source.Length
                    If source.Length > MaxSourceBytes OrElse Not System.String.Equals(originalVersion, RedInkPythonAgentClient.ComputeSha256(source), System.StringComparison.Ordinal) Then Return Nothing
                    source.Position = 0
                    Using zip As New System.IO.Compression.ZipArchive(source, System.IO.Compression.ZipArchiveMode.Read, True)
                        If zip.Entries.Count > 512 OrElse zip.Entries.Sum(Function(e) e.Length) > 16777216L Then Return Nothing
                    End Using
                    source.Position = 0
                    Using package = SpreadsheetDocument.Open(source, False)
                        If package.DocumentType <> DocumentFormat.OpenXml.SpreadsheetDocumentType.Workbook Then Return Nothing
                        Dim book = package.WorkbookPart
                        If requested IsNot Nothing AndAlso (book.ExternalRelationships.Any() OrElse book.Parts.Any(
                            Function(link) Not (TypeOf link.OpenXmlPart Is WorksheetPart OrElse TypeOf link.OpenXmlPart Is SharedStringTablePart OrElse
                            TypeOf link.OpenXmlPart Is WorkbookStylesPart OrElse TypeOf link.OpenXmlPart Is ThemePart))) Then Return Nothing
                        Dim bookXml = LoadPart(book)
                        If requested IsNot Nothing AndAlso bookXml.Elements(Main + "definedNames").Elements(Main + "definedName").Any() Then Return Nothing
                        Dim strings As System.Xml.Linq.XElement() = {}
                        If book.SharedStringTablePart IsNot Nothing Then strings = LoadPart(book.SharedStringTablePart).Elements(Main + "si").ToArray()
                        Dim size As System.Int32 = 0
                        For Each item In bookXml.Element(Main + "sheets").Elements(Main + "sheet")
                            Dim name = CStr(item.Attribute("name"))
                            If Not System.String.IsNullOrEmpty(sheet) AndAlso Not System.String.Equals(name, sheet, System.StringComparison.OrdinalIgnoreCase) Then Continue For
                            If requested IsNot Nothing AndAlso System.String.IsNullOrWhiteSpace(sheet) AndAlso expected.Count > 0 Then Exit For
                            Dim part = TryCast(book.GetPartById(CStr(item.Attribute(Rel + "id"))), WorksheetPart)
                            If part Is Nothing Then Return Nothing
                            Dim xml = LoadPart(part)
                            If xml.Name <> Main + "worksheet" OrElse xml.Element(Main + "sheetData") Is Nothing Then Return Nothing
                            If requested IsNot Nothing AndAlso (part.Parts.Any() OrElse part.HyperlinkRelationships.Any() OrElse
                                part.ExternalRelationships.Any() OrElse xml.Elements().Any(Function(el) el.Name <> Main + "sheetData" AndAlso
                                el.Name <> Main + "dimension" AndAlso el.Name <> Main + "sheetViews" AndAlso el.Name <> Main + "sheetFormatPr" AndAlso
                                el.Name <> Main + "pageMargins" AndAlso el.Name <> Main + "sheetPr")) Then Return Nothing
                            Dim sheetData = xml.Element(Main + "sheetData")
                            If sheetData.Elements().Any(Function(child) child.Name <> Main + "row" OrElse child.Elements().Any(Function(c) c.Name <> Main + "c")) Then Return Nothing
                            Dim seenCells As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.Ordinal)
                            Dim cells As New Newtonsoft.Json.Linq.JObject()
                            For Each node In sheetData.Elements(Main + "row").SelectMany(Function(row) row.Elements(Main + "c"))
                                size += 1
                                If size > MaxCells Then Return Nothing
                                Dim addr = CStr(node.Attribute("r"))
                                If System.String.IsNullOrEmpty(addr) OrElse Not System.Text.RegularExpressions.Regex.IsMatch(addr, "\A[A-Z]{1,3}[1-9][0-9]{0,6}\z") Then Return Nothing
                                If Not seenCells.Add(addr) Then Return Nothing
                                Dim formula = node.Element(Main + "f")
                                If formula IsNot Nothing AndAlso (requested IsNot Nothing OrElse formula.HasAttributes OrElse
                                    formula.Value.Length = 0 OrElse node.Element(Main + "v") Is Nothing OrElse node.Element(Main + "v").Value.Length = 0) Then Return Nothing
                                If node.Elements().Any(Function(el) el.Name <> Main + "f" AndAlso el.Name <> Main + "is" AndAlso el.Name <> Main + "v") OrElse node.Attributes().Any(Function(a) a.Name.LocalName <> "r" AndAlso a.Name.LocalName <> "t" AndAlso a.Name.LocalName <> "s") Then Return Nothing
                                If requested IsNot Nothing AndAlso Not requested.Contains(addr) Then Continue For
                                Dim value = If(CStr(node.Element(Main + "v")), "")
                                Select Case If(CStr(node.Attribute("t")), "n")
                                    Case "s"
                                        Dim index As System.Int32
                                        If Not System.Int32.TryParse(value, index) OrElse index < 0 OrElse index >= strings.Length Then Return Nothing
                                        value = SimpleString(strings(index))
                                    Case "inlineStr"
                                        value = SimpleString(node.Element(Main + "is"))
                                    Case "n", "str"
                                    Case "b"
                                        If value <> "0" AndAlso value <> "1" Then Return Nothing
                                        value = If(value = "1", "True", "False")
                                    Case Else
                                        Return Nothing
                                End Select
                                If value Is Nothing OrElse (node.Element(Main + "is") IsNot Nothing AndAlso CStr(node.Attribute("t")) <> "inlineStr") Then Return Nothing
                                If formula IsNot Nothing Then
                                    cells.Add(addr, New Newtonsoft.Json.Linq.JObject From {{"formula", "=" & formula.Value}, {"value", value}})
                                ElseIf value.Length > 0 OrElse requested IsNot Nothing Then
                                    cells.Add(addr, New Newtonsoft.Json.Linq.JValue(value))
                                End If
                            Next
                            If requested IsNot Nothing Then
                                For Each addr In requested
                                    If cells.Property(addr) Is Nothing Then cells.Add(addr, New Newtonsoft.Json.Linq.JValue(""))
                                Next
                            End If
                            expected.Add(name, cells)
                        Next
                    End Using
                End Using
                If expected.Count = 0 OrElse Not expected.Properties().Any(Function(p) DirectCast(p.Value, Newtonsoft.Json.Linq.JObject).Count > 0) Then Return Nothing
                Dim exactSheets = requested Is Nothing AndAlso System.String.IsNullOrEmpty(sheet)
                Dim wholeSheets = requested Is Nothing
                Return New ToolCallSequencing.InputReadRequirement(System.IO.Path.GetFullPath(path), originalVersion, fileLength, RequestIdentity(path, originalVersion, sheet, liveAddress),
                    Function(actual) CoversCells(TryCast(actual("sheets"), Newtonsoft.Json.Linq.JObject), expected, exactSheets, wholeSheets),
                    "Use a permitted read-only operation on the same input, separate from writing any output. For a single Python input, return a JSON object with a sheets property mapping worksheet names to A1 cell addresses and string values. For formula cells return an object with formula (including the initial equals sign) and value (the saved value as a string). Include all requested cells, including empty positions for a range.")
            Catch ex As System.Exception
                ' This optional proof never changes the original error.
                Return Nothing
            End Try
        End Function

        Private Shared Function SimpleString(element As System.Xml.Linq.XElement) As System.String
            If element Is Nothing Then Return Nothing
            Dim plain = element.Element(Main + "t")
            If plain IsNot Nothing AndAlso element.Elements().Count() = 1 Then Return plain.Value
            If Not element.Elements().Any() OrElse element.Elements().Any(Function(run) run.Name <> Main + "r" OrElse
                run.Element(Main + "t") Is Nothing OrElse run.Elements().Any(Function(child) child.Name <> Main + "t" AndAlso child.Name <> Main + "rPr")) Then Return Nothing
            Return System.String.Concat(element.Elements(Main + "r").Select(Function(run) run.Element(Main + "t").Value))
        End Function

        Private Shared Function CoversCells(actual As Newtonsoft.Json.Linq.JObject, expected As Newtonsoft.Json.Linq.JObject,
                                            exactSheets As System.Boolean, wholeSheets As System.Boolean) As System.Boolean
            If actual Is Nothing OrElse (exactSheets AndAlso actual.Count <> expected.Count) Then Return False
            For Each sheet In expected.Properties()
                Dim returned = TryCast(actual(sheet.Name), Newtonsoft.Json.Linq.JObject)
                Dim wanted = DirectCast(sheet.Value, Newtonsoft.Json.Linq.JObject)
                If returned Is Nothing Then Return False
                ' Canonicalize only A1 addresses. A second spelling of the same
                ' address cannot provide independent evidence, even for an empty cell.
                Dim mapped As New System.Collections.Generic.Dictionary(Of System.String, Newtonsoft.Json.Linq.JToken)(System.StringComparer.Ordinal)
                For Each cell In returned.Properties()
                    Dim address = cell.Name
                    If wanted.Property(address) Is Nothing AndAlso address.Length <= 12 AndAlso
                       System.Text.RegularExpressions.Regex.IsMatch(cell.Name, "\A\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}\z") Then
                        address = address.Replace("$", "").ToUpperInvariant()
                    End If
                    If wanted.Property(address) Is Nothing Then
                        If wholeSheets AndAlso (cell.Value.Type <> Newtonsoft.Json.Linq.JTokenType.String OrElse cell.Value.ToString().Length > 0) Then Return False
                        Continue For
                    End If
                    If mapped.ContainsKey(address) Then Return False
                    mapped.Add(address, cell.Value)
                Next
                For Each cell In wanted.Properties()
                    Dim actualValue As Newtonsoft.Json.Linq.JToken = Nothing
                    If Not mapped.TryGetValue(cell.Name, actualValue) OrElse Not Newtonsoft.Json.Linq.JToken.DeepEquals(cell.Value, actualValue) Then Return False
                Next
            Next
            Return True
        End Function
    End Class
End Namespace
