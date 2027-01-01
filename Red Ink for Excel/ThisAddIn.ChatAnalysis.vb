' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.ChatAnalysis.vb
' Purpose: Verify Excel filters and PivotTables and track new output ranges.
' Architecture: Validate the target and retain inverse actions before publishing highlights.
' =============================================================================

Option Strict On
Option Explicit On
Option Infer On

Partial Public Class ThisAddIn
    Partial Friend NotInheritable Class SheetObjects
        Friend ReadOnly Tables As New System.Collections.Generic.Dictionary(Of System.String, Microsoft.Office.Interop.Excel.PivotTable)(System.StringComparer.OrdinalIgnoreCase)
        Private ReadOnly _states As New System.Collections.Generic.Dictionary(Of System.String, System.String)(System.StringComparer.OrdinalIgnoreCase)

        Friend Shared Function PivotState(table As Microsoft.Office.Interop.Excel.PivotTable) As System.String
            Dim fields As New System.Collections.Generic.List(Of System.String)()
            For Each entry As Microsoft.Office.Interop.Excel.PivotField In DirectCast(table.VisibleFields, Microsoft.Office.Interop.Excel.PivotFields)
                fields.Add(entry.Name & " " & CInt(entry.Orientation).ToString(System.Globalization.CultureInfo.InvariantCulture))
            Next
            For Each field As Microsoft.Office.Interop.Excel.PivotField In DirectCast(table.DataFields, Microsoft.Office.Interop.Excel.PivotFields)
                fields.Add(field.Name & " " & field.NumberFormat & " " & CInt(field.Function).ToString(System.Globalization.CultureInfo.InvariantCulture))
            Next
            Return Newtonsoft.Json.JsonConvert.SerializeObject(New With {.name = table.Name, .range = table.TableRange2.Address(False, False),
                .style = CStr(table.TableStyle2), .rowTotals = table.RowGrand, .columnTotals = table.ColumnGrand,
                .stripes = table.ShowTableStyleRowStripes, .values = fields})
        End Function

        Friend Sub ReadAnalysis(index As System.Text.StringBuilder)
            Try
                For Each table As Microsoft.Office.Interop.Excel.PivotTable In DirectCast(Sheet.PivotTables(), Microsoft.Office.Interop.Excel.PivotTables)
                    If Not Includes(table.TableRange2) Then Continue For
                    Dim state = PivotState(table)
                    Tables.Add(table.Name, table)
                    _states.Add(table.Name, state)
                    index.AppendLine("PivotTable " & state)
                Next
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine("ExcelChat.PivotInventory " & ex.HResult.ToString("X8"))
            End Try
            Try
                DescribeFilter(Sheet.AutoFilter, index)
                For Each table As Microsoft.Office.Interop.Excel.ListObject In Sheet.ListObjects
                    If table.ShowAutoFilter Then DescribeFilter(table.AutoFilter, index)
                Next
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine("ExcelChat.FilterInventory " & ex.HResult.ToString("X8"))
            End Try
        End Sub

        Private Sub DescribeFilter(filter As Microsoft.Office.Interop.Excel.AutoFilter, output As System.Text.StringBuilder)
            If filter Is Nothing OrElse Not Includes(filter.Range) Then Return
            Dim active As New System.Collections.Generic.List(Of System.Int32)()
            For i As System.Int32 = 1 To filter.Filters.Count
                If filter.Filters.Item(i).On Then active.Add(i)
            Next
            Dim key = "filter " & filter.Range.Address(False, False)
            If _states.ContainsKey(key) Then Return
            _states(key) = StateOfFilter(filter)
            output.AppendLine("AutoFilter " & filter.Range.Address(False, False) & " active columns " & Newtonsoft.Json.JsonConvert.SerializeObject(active))
        End Sub

        Friend Shared Function StateOfFilter(filter As Microsoft.Office.Interop.Excel.AutoFilter) As System.String
            If filter Is Nothing Then Return ""
            Dim list As New System.Collections.Generic.List(Of System.Object)()
            For i As System.Int32 = 1 To filter.Filters.Count
                Dim entry = filter.Filters.Item(i)
                If Not entry.On Then Continue For
                Dim snapshot As New FilterImage(entry)
                list.Add(New System.Object() {i, CInt(snapshot.OperatorType), snapshot.First, snapshot.Second})
            Next
            Return Newtonsoft.Json.JsonConvert.SerializeObject(list)
        End Function

        Friend Sub CheckState(key As System.String, actual As System.String)
            Dim expected As System.String = Nothing
            _states.TryGetValue(key, expected)
            If If(expected, "") <> actual Then Throw New System.InvalidOperationException("The filter or PivotTable changed. Read the sheet again.")
        End Sub
    End Class

    Private NotInheritable Class FilterImage
        Friend ReadOnly OperatorType As Microsoft.Office.Interop.Excel.XlAutoFilterOperator
        Friend ReadOnly First, Second As System.Object

        Friend Sub New(item As Microsoft.Office.Interop.Excel.Filter)
            If item Is Nothing OrElse Not item.On Then Return
            OperatorType = item.Operator
            Select Case CInt(OperatorType)
                Case 0, CInt(Microsoft.Office.Interop.Excel.XlAutoFilterOperator.xlAnd), CInt(Microsoft.Office.Interop.Excel.XlAutoFilterOperator.xlOr),
                     CInt(Microsoft.Office.Interop.Excel.XlAutoFilterOperator.xlFilterValues)
                    First = item.Criteria1
                    If First Is Nothing Then Throw New System.InvalidOperationException("An existing filter cannot be restored.")
                    If OperatorType = Microsoft.Office.Interop.Excel.XlAutoFilterOperator.xlAnd OrElse OperatorType = Microsoft.Office.Interop.Excel.XlAutoFilterOperator.xlOr Then Second = item.Criteria2
                Case Else
                    Throw New System.InvalidOperationException("A special filter is active. It was preserved.")
            End Select
        End Sub

        Friend Sub New(op As System.String, a As System.String, b As System.String, values As System.String())
            Select Case op
                Case "in"
                    OperatorType = Microsoft.Office.Interop.Excel.XlAutoFilterOperator.xlFilterValues
                    First = values
                Case "between"
                    OperatorType = Microsoft.Office.Interop.Excel.XlAutoFilterOperator.xlAnd
                    First = ">=" & a
                    Second = "<=" & b
                Case "empty"
                    First = "="
                Case "notempty"
                    First = "<>"
                Case Else
                    Dim literal = a.Replace("~", "~~").Replace("*", "~*").Replace("?", "~?")
                    Select Case op
                        Case "equals"
                            First = "=" & literal
                        Case "notequal"
                            First = "<>" & literal
                        Case "contains"
                            First = "=*" & literal & "*"
                        Case "starts"
                            First = "=" & literal & "*"
                        Case "ends"
                            First = "=*" & literal
                        Case "gt", "ge", "lt", "le"
                            First = If(op = "gt", ">", If(op = "ge", ">=", If(op = "lt", "<", "<="))) & literal
                        Case Else
                            Throw New System.FormatException()
                    End Select
            End Select
        End Sub

        Friend Sub Put(area As Microsoft.Office.Interop.Excel.Range, field As System.Int32)
            If First Is Nothing Then
                area.AutoFilter(Field:=field)
            ElseIf Second IsNot Nothing Then
                area.AutoFilter(Field:=field, Criteria1:=First, Operator:=OperatorType, Criteria2:=Second)
            ElseIf CInt(OperatorType) <> 0 Then
                area.AutoFilter(Field:=field, Criteria1:=First, Operator:=OperatorType)
            Else
                area.AutoFilter(Field:=field, Criteria1:=First)
            End If
        End Sub
    End Class

    Partial Friend NotInheritable Class ChatActions
        Partial Private NotInheritable Class ObjectEdit
            Private _owner As SheetObjects
            Private _area, _destination As Microsoft.Office.Interop.Excel.Range
            Private _list As Microsoft.Office.Interop.Excel.ListObject
            Private _pivot As Microsoft.Office.Interop.Excel.PivotTable
            Private _field As System.Int32
            Private _newFilter As FilterImage
            Private _headers As System.String()
            Private Shared ReadOnly Aggregates As New System.Collections.Generic.Dictionary(Of System.String, Microsoft.Office.Interop.Excel.XlConsolidationFunction)(System.StringComparer.OrdinalIgnoreCase) From {
                {"sum", Microsoft.Office.Interop.Excel.XlConsolidationFunction.xlSum}, {"count", Microsoft.Office.Interop.Excel.XlConsolidationFunction.xlCount},
                {"average", Microsoft.Office.Interop.Excel.XlConsolidationFunction.xlAverage}, {"min", Microsoft.Office.Interop.Excel.XlConsolidationFunction.xlMin},
                {"max", Microsoft.Office.Interop.Excel.XlConsolidationFunction.xlMax}, {"product", Microsoft.Office.Interop.Excel.XlConsolidationFunction.xlProduct},
                {"countnums", Microsoft.Office.Interop.Excel.XlConsolidationFunction.xlCountNums}, {"stddev", Microsoft.Office.Interop.Excel.XlConsolidationFunction.xlStDev}}

            Private Sub Only(keys As System.String)
                Dim valid = ("action " & keys).Split(" "c)
                If Fields.Properties().Any(Function(p) Not valid.Contains(p.Name)) Then Throw New System.FormatException()
            End Sub

            Private Function Flag(key As System.String) As System.Boolean
                Dim result As System.Boolean
                If Not System.Boolean.TryParse(Fields(key).ToString(), result) Then Throw New System.FormatException()
                Fields(key) = result
                Return result
            End Function

            Private Function Word(key As System.String, allowed As System.String) As System.String
                Dim value = Required(key).Trim().ToLowerInvariant()
                If Not allowed.Split(" "c).Contains(value) Then Throw New System.FormatException()
                Fields(key) = value
                Return value
            End Function

            Private Shared Function ShortText(token As Newtonsoft.Json.Linq.JToken) As System.String
                Dim v = Literal(token)
                If v Is Nothing Then Throw New System.FormatException()
                Dim text = System.Convert.ToString(v, Invariant)
                If System.String.IsNullOrWhiteSpace(text) OrElse text.Length > 250 Then Throw New System.FormatException()
                Return text
            End Function

            Private Function NamesOf(key As System.String) As System.String()
                If Not Has(key) Then Return System.Array.Empty(Of System.String)()
                Dim data = TryCast(Fields(key), Newtonsoft.Json.Linq.JArray)
                If data Is Nothing Then Return {ShortText(Fields(key))}
                If data.Count = 0 OrElse data.Count > 256 Then Throw New System.FormatException()
                Return data.Children().Select(Function(v) ShortText(v)).ToArray()
            End Function

            Private Sub ValidateAnalysis()
                If Tag = "filter" Then
                    Fields("range") = AddressOfField(Fields("range"), False)
                    Select Case Operation
                        Case "apply"
                            If Not Has("op") Then Fields("op") = "equals"
                            Dim op = Word("op", "equals notequal contains starts ends gt ge lt le between in empty notempty")
                            Dim a As System.String = Nothing, b As System.String = Nothing
                            Select Case op
                                Case "empty", "notempty"
                                    Only("range field op")
                                Case "in"
                                    Only("range field op values")
                                    If Not Has("values") Then Throw New System.FormatException()
                                Case Else
                                    Only("range field op value" & If(op = "between", " second", ""))
                                    If Not Has("value") OrElse (op = "between" AndAlso Not Has("second")) Then Throw New System.FormatException()
                                    a = ShortText(Fields("value"))
                                    If op = "between" Then b = ShortText(Fields("second"))
                            End Select
                            _newFilter = New FilterImage(op, a, b, NamesOf("values"))
                        Case "clear"
                            Only("range field")
                        Case "clearall"
                            Only("range")
                            Return
                        Case Else
                            Throw New System.FormatException()
                    End Select
                    If Not Has("field") Then Throw New System.FormatException()
                    If Fields("field").Type = Newtonsoft.Json.Linq.JTokenType.String Then
                        Required("field")
                    Else
                        Number("field", 1, 16384, True)
                    End If
                    Return
                End If
                If Operation = "create" Then
                    Only("source anchor rows columns pages values aggregate style rowtotals columntotals stripes layout numberformat")
                    Fields("source") = AddressOfField(Fields("source"), False)
                    If Has("anchor") Then Fields("anchor") = AddressOfField(Fields("anchor"), True)
                    If Not Has("values") Then Throw New System.FormatException()
                    If Not Has("aggregate") Then Fields("aggregate") = "sum"
                    If Not Aggregates.ContainsKey(Required("aggregate")) Then Throw New System.FormatException()
                    If Has("layout") Then Word("layout", "tabular compact outline")
                    For Each key In {"rows", "columns", "pages", "values"}
                        If Has(key) Then Fields(key) = New Newtonsoft.Json.Linq.JArray(NamesOf(key))
                    Next
                ElseIf Operation = "update" Then
                    Only("name style rowtotals columntotals stripes numberformat")
                    If Fields.Count < 3 Then Throw New System.FormatException()
                    Required("name")
                Else
                    Throw New System.FormatException()
                End If
                For Each key In {"rowtotals", "columntotals", "stripes"}
                    If Has(key) Then Flag(key)
                Next
                If Has("numberformat") AndAlso Required("numberformat").Length > 255 Then Throw New System.FormatException()
                If Has("style") AndAlso Required("style").Length > 255 Then Throw New System.FormatException()
            End Sub

            Private Shared Function Headers(area As Microsoft.Office.Interop.Excel.Range) As System.String()
                If area.Rows.Count < 2 OrElse area.Columns.Count > 1024 Then Throw New System.InvalidOperationException("Include headers and data, up to 1024 columns.")
                Dim row = DirectCast(area.Cells.Item(1, 1), Microsoft.Office.Interop.Excel.Range).Resize(1, area.Columns.Count)
                Dim raw = row.Value2
                Dim cells = TryCast(raw, System.Object(,))
                Dim names As New System.Collections.Generic.List(Of System.String)()
                For i As System.Int32 = 0 To area.Columns.Count - 1
                    Dim v = If(cells Is Nothing, raw, cells(cells.GetLowerBound(0), cells.GetLowerBound(1) + i))
                    names.Add(System.Convert.ToString(v, Invariant))
                Next
                Return names.ToArray()
            End Function

            Private Function FindColumn(name As System.String) As System.Int32
                Dim found = System.Array.FindIndex(_headers, Function(item) System.String.Equals(item, name, System.StringComparison.OrdinalIgnoreCase))
                If found < 0 OrElse found <> System.Array.FindLastIndex(_headers, Function(item) System.String.Equals(item, name, System.StringComparison.OrdinalIgnoreCase)) Then
                    Throw New System.InvalidOperationException("The column header '" & name & "' is missing or ambiguous.")
                End If
                Return found + 1
            End Function

            Private Function CurrentFilter() As Microsoft.Office.Interop.Excel.AutoFilter
                Dim existing = If(_list Is Nothing, _owner.Sheet.AutoFilter, _list.AutoFilter)
                If existing IsNot Nothing AndAlso existing.Range.Address <> _area.Address Then Throw New System.InvalidOperationException("Use the exact existing AutoFilter range, including its header.")
                Return existing
            End Function

            Friend Sub CheckAnalysis(scope As SheetObjects, unique As System.Collections.Generic.HashSet(Of System.String))
                _owner = scope
                Dim sheet = scope.Sheet
                If Tag = "pivot" AndAlso Operation = "update" Then
                    If Not scope.Tables.TryGetValue(Required("name"), _pivot) OrElse Not unique.Add("pivot:" & _pivot.Name) Then Throw New System.InvalidOperationException("Include the whole PivotTable and combine its changes.")
                    VerifyAnalysis()
                    Return
                End If
                _area = sheet.Range(Required(If(Tag = "filter", "range", "source")))
                If Not scope.Includes(_area) Then Throw New System.InvalidOperationException("Include the full data range in Selection or Worksheet.")
                _headers = Headers(_area)
                If Tag = "filter" Then
                    For Each table As Microsoft.Office.Interop.Excel.ListObject In sheet.ListObjects
                        If sheet.Application.Intersect(table.Range, _area) Is Nothing Then Continue For
                        If Not table.ShowAutoFilter OrElse table.AutoFilter.Range.Address <> _area.Address Then Throw New System.InvalidOperationException("Select the table's full filter range and enable its filter arrows.")
                        _list = table
                    Next
                    Dim key = "filter " & _area.Address(False, False)
                    If Operation <> "clearall" Then
                        _field = If(Fields("field").Type = Newtonsoft.Json.Linq.JTokenType.String, FindColumn(Required("field")), CInt(Fields("field")))
                        If _field > _headers.Length Then Throw New System.InvalidOperationException("Filter column outside the range.")
                    End If
                    If (_field = 0 AndAlso unique.Any(Function(k) k.StartsWith(key & "/", System.StringComparison.Ordinal))) OrElse
                        unique.Contains(key & "/0") OrElse Not unique.Add(key & "/" & _field.ToString(Invariant)) Then Throw New System.InvalidOperationException("Conflicting filter changes.")
                    VerifyAnalysis()
                    Return
                End If
                If Not unique.Add("new pivot") Then Throw New System.InvalidOperationException("Create one PivotTable per request.")
                If _headers.Any(Function(h) System.String.IsNullOrWhiteSpace(h)) OrElse _headers.Distinct(System.StringComparer.OrdinalIgnoreCase).Count() <> _headers.Length Then
                    Throw New System.InvalidOperationException("Pivot sources need unique nonempty column headers.")
                End If
                Dim used As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
                For Each key In {"rows", "columns", "pages", "values"}
                    If key = "values" Then used.Clear()
                    For Each header In NamesOf(key)
                        FindColumn(header)
                        If Not used.Add(header) Then Throw New System.InvalidOperationException("A PivotTable field was assigned twice in the same role.")
                    Next
                Next
                Dim area = sheet.UsedRange
                Dim nextRow = area.Row + area.Rows.Count + 1 + NamesOf("pages").Length
                _destination = If(Has("anchor"), sheet.Range(Required("anchor")), DirectCast(sheet.Cells.Item(nextRow, 1), Microsoft.Office.Interop.Excel.Range))
                RequireSpace()
            End Sub

            Private Sub RequireSpace()
                Dim used = _owner.Sheet.UsedRange
                Dim gap = NamesOf("pages").Length
                If gap > 0 Then gap += 1
                If _destination.Row < used.Row + used.Rows.Count + gap AndAlso _destination.Column < used.Column + used.Columns.Count Then
                    Throw New System.InvalidOperationException("Choose an empty PivotTable anchor below or to the right of the used range, or omit anchor.")
                End If
            End Sub

            Friend Sub VerifyAnalysis()
                If _pivot IsNot Nothing Then
                    _owner.CheckState(_pivot.Name, SheetObjects.PivotState(_pivot))
                Else
                    If Not _headers.SequenceEqual(Headers(_area)) Then Throw New System.InvalidOperationException("Column headers changed.")
                    If Tag = "filter" Then _owner.CheckState("filter " & _area.Address(False, False), SheetObjects.StateOfFilter(CurrentFilter()))
                End If
            End Sub

            Private Sub ApplyFilter(batch As ChatUndoStep)
                Dim current = CurrentFilter()
                Dim before = SheetObjects.StateOfFilter(current)
                If current Is Nothing AndAlso Operation <> "apply" Then Throw New System.InvalidOperationException("There is no filter to clear.")
                Dim saved As New System.Collections.Generic.Dictionary(Of System.Int32, FilterImage)()
                For i As System.Int32 = 1 To _headers.Length
                    If _field <> 0 AndAlso _field <> i Then Continue For
                    Dim prior = If(current Is Nothing, Nothing, current.Filters.Item(i))
                    If Operation = "apply" OrElse (prior IsNot Nothing AndAlso prior.On) Then saved.Add(i, New FilterImage(prior))
                Next
                If saved.Count = 0 Then Return
                Dim expected As System.String = Nothing
                batch.Actions.Push(Sub()
                                       Dim live = CurrentFilter()
                                       Dim actual = SheetObjects.StateOfFilter(live)
                                       If expected IsNot Nothing AndAlso expected <> actual Then Throw New System.InvalidOperationException("The filter changed. It was preserved.")
                                       If before = actual Then Return
                                       If current Is Nothing Then
                                           If live IsNot Nothing Then _area.AutoFilter()
                                       Else
                                           For Each pair In saved
                                               pair.Value.Put(_area, pair.Key)
                                           Next
                                       End If
                                       If SheetObjects.StateOfFilter(CurrentFilter()) <> before Then Throw New System.InvalidOperationException("Excel did not restore the previous filter.")
                                   End Sub)
                For Each i In saved.Keys
                    If Operation = "apply" Then
                        _newFilter.Put(_area, i)
                    Else
                        _area.AutoFilter(Field:=i)
                    End If
                    Dim after = CurrentFilter()
                    If after Is Nothing OrElse after.Filters.Item(i).On <> (Operation = "apply") Then Throw New System.InvalidOperationException("Excel did not confirm the filter.")
                Next
                expected = SheetObjects.StateOfFilter(CurrentFilter())
            End Sub

            Private Sub PivotPresentation(table As Microsoft.Office.Interop.Excel.PivotTable, batch As ChatUndoStep)
                If Has("style") Then Change(batch, table, "TableStyle2", Required("style"))
                If Has("rowtotals") Then Change(batch, table, "RowGrand", Flag("rowtotals"))
                If Has("columntotals") Then Change(batch, table, "ColumnGrand", Flag("columntotals"))
                If Has("stripes") Then Change(batch, table, "ShowTableStyleRowStripes", Flag("stripes"))
                If Has("numberformat") Then
                    For Each field As Microsoft.Office.Interop.Excel.PivotField In DirectCast(table.DataFields, Microsoft.Office.Interop.Excel.PivotFields)
                        Change(batch, field, "NumberFormat", Required("numberformat"))
                    Next
                End If
            End Sub

            Private Sub MakePivot(batch As ChatUndoStep)
                RequireSpace()
                Dim book = DirectCast(batch.Sheet.Parent, Microsoft.Office.Interop.Excel.Workbook)
                Dim source = _area.Address(True, True, Microsoft.Office.Interop.Excel.XlReferenceStyle.xlR1C1, True)
                Dim cache = book.PivotCaches().Create(Microsoft.Office.Interop.Excel.XlPivotTableSourceType.xlDatabase, source)
                Dim table = cache.CreatePivotTable(_destination)
                Dim expected As System.String = Nothing
                Dim address As System.String = Nothing
                Dim name = table.Name
                batch.Actions.Push(Sub()
                                       Dim live = TryCast(batch.Sheet.PivotTables(name), Microsoft.Office.Interop.Excel.PivotTable)
                                       If Not SameExcelObject(live, table) OrElse (expected IsNot Nothing AndAlso (SheetObjects.PivotState(table) <> expected OrElse
                                           table.TableRange2.Address <> address)) Then Throw New System.InvalidOperationException("The PivotTable changed. It was preserved.")
                                       table.TableRange2.Clear()
                                       For Each remaining As Microsoft.Office.Interop.Excel.PivotTable In DirectCast(batch.Sheet.PivotTables(), Microsoft.Office.Interop.Excel.PivotTables)
                                           If SameExcelObject(remaining, table) Then Throw New System.InvalidOperationException("Excel could not remove the new PivotTable.")
                                       Next
                                   End Sub)
                For Each key In {"pages", "rows", "columns"}
                    Dim position As System.Int32 = 0
                    For Each header In NamesOf(key)
                        Dim field = DirectCast(table.PivotFields(header), Microsoft.Office.Interop.Excel.PivotField)
                        Dim role = If(key = "rows", Microsoft.Office.Interop.Excel.XlPivotFieldOrientation.xlRowField, If(key = "columns",
                            Microsoft.Office.Interop.Excel.XlPivotFieldOrientation.xlColumnField, Microsoft.Office.Interop.Excel.XlPivotFieldOrientation.xlPageField))
                        position += 1
                        field.Orientation = role
                        field.Position = position
                        If field.Orientation <> role Then Throw New System.InvalidOperationException("Excel rejected the PivotTable field.")
                    Next
                Next
                For Each header In NamesOf("values")
                    Dim field = DirectCast(table.PivotFields(header), Microsoft.Office.Interop.Excel.PivotField)
                    Dim data = table.AddDataField(field, System.Type.Missing, Aggregates(Required("aggregate")))
                    If data Is Nothing OrElse data.Function <> Aggregates(Required("aggregate")) Then Throw New System.InvalidOperationException("Excel rejected the aggregation.")
                Next
                For Each key In {"pages", "rows", "columns"}
                    For Each header In NamesOf(key)
                        Dim role = If(key = "rows", Microsoft.Office.Interop.Excel.XlPivotFieldOrientation.xlRowField, If(key = "columns",
                            Microsoft.Office.Interop.Excel.XlPivotFieldOrientation.xlColumnField, Microsoft.Office.Interop.Excel.XlPivotFieldOrientation.xlPageField))
                        If DirectCast(table.PivotFields(header), Microsoft.Office.Interop.Excel.PivotField).Orientation <> role Then
                            Throw New System.InvalidOperationException("Excel changed a PivotTable field assignment.")
                        End If
                    Next
                Next
                If Has("layout") Then table.RowAxisLayout(If(Required("layout") = "compact", Microsoft.Office.Interop.Excel.XlLayoutRowType.xlCompactRow,
                    If(Required("layout") = "outline", Microsoft.Office.Interop.Excel.XlLayoutRowType.xlOutlineRow, Microsoft.Office.Interop.Excel.XlLayoutRowType.xlTabularRow)))
                PivotPresentation(table, Nothing)
                address = table.TableRange2.Address
                expected = SheetObjects.PivotState(table)
                batch.Glow?.AddAddress(address)
            End Sub

            Friend Sub ApplyAnalysis(batch As ChatUndoStep)
                If _pivot IsNot Nothing Then
                    VerifyAnalysis()
                    PivotPresentation(_pivot, batch)
                Else
                    If Not _headers.SequenceEqual(Headers(_area)) Then Throw New System.InvalidOperationException("The source headers changed.")
                    If Tag = "filter" Then
                        ApplyFilter(batch)
                    Else
                        MakePivot(batch)
                    End If
                End If
            End Sub
        End Class
    End Class
End Class
