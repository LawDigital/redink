' Part of "Red Ink" (Red Ink for Excel)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.ChatActions.vb
' Purpose: Validate Excel plans and execute cell, layout and object edits.
' Architecture: Check the complete plan, then preserve coordinates and record actual writes.
' =============================================================================

Option Strict On
Option Explicit On
Option Infer On

Partial Public Class ThisAddIn
    ' One decoder for Chat and Freestyle. JSON strings never pass through the
    ' old bracket parser, Markdown, regional number parsing or literal unescaping.
    Partial Friend NotInheritable Class ChatActions
        Private Const Opening As System.String = "<excel_actions>"
        Private Const Closing As System.String = "</excel_actions>"
        Private Shared ReadOnly Invariant As System.Globalization.CultureInfo = System.Globalization.CultureInfo.InvariantCulture
        Private ReadOnly _moves As New System.Collections.Generic.List(Of ChatMove)()
        Private ReadOnly _writes As New System.Collections.Generic.List(Of WriteRequest)()
        Private ReadOnly _formats As New Newtonsoft.Json.Linq.JArray()
        Private _layout As ChatLayout
        Private _count As System.Int64
        Private _issues As CellWriteIssues
        Private _keepLayout As System.Boolean

        Friend ReadOnly Property SkippedCells As System.Int32
            Get
                Return _issues.Count
            End Get
        End Property
        Private Const MaxWrites As System.Int32 = 50000

        Friend ReadOnly Property HasChanges As System.Boolean
            Get
                Return _vbaBody IsNot Nothing OrElse _moves.Count + _writes.Count + _formats.Count + _objects.Count > 0 OrElse _layout IsNot Nothing
            End Get
        End Property

        Friend Shared Function ReadJson(payload As System.String) As Newtonsoft.Json.Linq.JToken
            Using source As New System.IO.StringReader(payload)
                Using reader As New Newtonsoft.Json.JsonTextReader(source)
                    reader.DateParseHandling = Newtonsoft.Json.DateParseHandling.None
                    reader.MaxDepth = 26
                    Dim root = Newtonsoft.Json.Linq.JToken.Load(reader, New Newtonsoft.Json.Linq.JsonLoadSettings With {
                        .DuplicatePropertyNameHandling = Newtonsoft.Json.Linq.DuplicatePropertyNameHandling.Error})
                    If reader.Read() Then Throw New System.FormatException("Unexpected trailing data.")
                    Return root
                End Using
            End Using
        End Function

        Friend Shared Function LooksStructured(text As System.String) As System.Boolean
            Return System.Text.RegularExpressions.Regex.IsMatch(If(text, ""),
                "(?:<|&lt;)\s*/?\s*excel_(?:actions|layout|read)\b|\{\s*[""'](?:excel_actions|moves|cells|blocks|layout|conditionalFormats|comments|charts|filters|pivots|program|vba|emit)[""']\s*:|[""']mode[""']\s*:\s*[""']program[""']",
                System.Text.RegularExpressions.RegexOptions.IgnoreCase Or System.Text.RegularExpressions.RegexOptions.CultureInvariant,
                System.TimeSpan.FromSeconds(1))
        End Function

        Friend Shared Function Decode(host As ThisAddIn, ByRef text As System.String, Optional scope As SheetObjects = Nothing) As ChatActions
            Dim plan As New ChatActions()
            Dim body As System.String = If(text, "")
            text = ""
            Try
                Dim first As System.Int32 = body.IndexOf(Opening, System.StringComparison.OrdinalIgnoreCase)
                Dim last As System.Int32 = body.IndexOf(Closing, System.StringComparison.OrdinalIgnoreCase)
                If first >= 0 OrElse last >= 0 Then
                    If first < 0 OrElse last < first OrElse first <> body.LastIndexOf(Opening, System.StringComparison.OrdinalIgnoreCase) OrElse
                        last <> body.LastIndexOf(Closing, System.StringComparison.OrdinalIgnoreCase) Then Throw New System.FormatException()
                    Dim payload = body.Substring(first + Opening.Length, last - first - Opening.Length)
                    body = body.Remove(first, last + Closing.Length - first)
                    If body.IndexOf("[Cell:", System.StringComparison.OrdinalIgnoreCase) >= 0 Then Throw New System.FormatException()
                    Dim root = TryCast(ReadJson(payload), Newtonsoft.Json.Linq.JObject)
                    If root IsNot Nothing AndAlso root.GetValue("vba", System.StringComparison.OrdinalIgnoreCase) IsNot Nothing Then
                        plan.ReadVba(root, body.Trim(), scope)
                    ElseIf root IsNot Nothing AndAlso root.GetValue("program", System.StringComparison.OrdinalIgnoreCase) IsNot Nothing Then
                        If scope Is Nothing OrElse scope.ProgramAllowed Is Nothing OrElse Not scope.ProgramAllowed() Then
                            Throw New ProgramNotice("No changes were made. Check " & RepeatActionsSetting & ", include the data and allow edits. This feature works without VBA.")
                        End If
                        Dim explanation = body.Trim()
                        If explanation.Length < 5 OrElse explanation.Length > 700 OrElse LooksStructured(explanation) OrElse
                            explanation.Contains("<excel_") OrElse explanation.StartsWith("{", System.StringComparison.Ordinal) Then
                            Throw New ProgramNotice("A short explanation of the program is required before applying changes.")
                        End If
                        plan._programGrant = scope.ProgramAllowed
                        plan._programSheet = scope.Sheet
                        root = New SheetProgram(scope).Expand(root)
                    End If
                    If plan.VbaBody Is Nothing Then plan.LoadObject(root)
                Else
                    plan._layout = ChatLayout.Extract(body, plan._formats)
                    If LooksStructured(body) Then Throw New System.FormatException()
                    If body.IndexOf("[Cell:", System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                        Dim visible As System.String = ""
                        Dim legacy = host.ParseChatInstructions(body, visible)
                        For Each instruction As System.String In legacy
                            plan.AddLegacy(host, instruction)
                        Next
                        body = visible
                    End If
                End If
                If plan.HasChanges Then
                    If LooksStructured(body) Then Throw New System.FormatException()
                    body = System.Text.RegularExpressions.Regex.Replace(body, "(?im)^[ \t]*\x60{3}(?:xml|json)?\s*\x60{3}[ \t]*\r?$", "")
                End If
                text = body.Trim()
                Return plan
            Catch ex As UnsupportedCommand
                Throw
            Catch ex As ChatLayout.RuleNotice
                Throw
            Catch ex As ProgramNotice
                Throw
            Catch ex As System.Exception
                Dim failure = TryCast(ex, Newtonsoft.Json.JsonReaderException)
                Dim position = If(failure Is Nothing, "", " at line " & failure.LineNumber.ToString(Invariant) & ", offset " & failure.LinePosition.ToString(Invariant))
                System.Diagnostics.Trace.WriteLine("Excel action decoding: " & ex.GetType().Name & " " & ex.HResult.ToString("X8") & position)
                Throw New System.FormatException("Excel could not validate the complete action plan. No changes were made. Please retry.", ex)
            End Try
        End Function

        Private Shared Function NativeGroup(group As System.String) As System.Boolean
            Select Case group
                Case "moves", "cells", "blocks", "layout", "conditionalformats", "comments", "charts", "filters", "pivots"
                    Return True
            End Select
            Return False
        End Function

        Private Sub LoadObject(root As Newtonsoft.Json.Linq.JObject)
            If root Is Nothing OrElse Not root.HasValues Then Throw New System.FormatException()
            Dim seen As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            For Each prop As Newtonsoft.Json.Linq.JProperty In root.Properties()
                Dim group = prop.Name.Trim().ToLowerInvariant()
                If Not seen.Add(group) Then Throw New System.FormatException()
                If Not NativeGroup(group) Then Throw New UnsupportedCommand()
                Dim items = TryCast(prop.Value, Newtonsoft.Json.Linq.JArray)
                If items Is Nothing AndAlso {"filters", "pivots", "charts", "conditionalformats"}.Contains(group) AndAlso TypeOf prop.Value Is Newtonsoft.Json.Linq.JObject Then
                    items = New Newtonsoft.Json.Linq.JArray(prop.Value.DeepClone())
                End If
                If items Is Nothing OrElse items.Count = 0 Then Throw New System.FormatException()
                For Each token As Newtonsoft.Json.Linq.JToken In items
                    Dim obj = TryCast(token, Newtonsoft.Json.Linq.JObject)
                    If obj Is Nothing Then Throw New System.FormatException()
                    If {"comments", "charts", "filters", "pivots"}.Contains(group) Then
                        _objects.Add(New ObjectEdit(group.Substring(0, group.Length - 1), obj))
                        Continue For
                    End If
                    If group = "conditionalformats" OrElse group = "layout" Then
                        Dim entry = DirectCast(obj.DeepClone(), Newtonsoft.Json.Linq.JObject)
                        If group = "conditionalformats" Then
                            ' Both protocols use the same validated rule and editable Format line.
                            Dim literal = entry.Property("value", System.StringComparison.OrdinalIgnoreCase)
                            If literal IsNot Nothing Then
                                If entry.GetValue("when", System.StringComparison.OrdinalIgnoreCase) IsNot Nothing Then Throw New ChatLayout.RuleNotice()
                                literal.Replace(New Newtonsoft.Json.Linq.JProperty("when", literal.Value.DeepClone()))
                            End If
                            If entry.GetValue("when", System.StringComparison.OrdinalIgnoreCase) Is Nothing Then Throw New ChatLayout.RuleNotice()
                        End If
                        _formats.Add(entry)
                        Continue For
                    End If
                    Dim fields As New System.Collections.Generic.Dictionary(Of System.String, Newtonsoft.Json.Linq.JToken)(System.StringComparer.OrdinalIgnoreCase)
                    For Each part As Newtonsoft.Json.Linq.JProperty In obj.Properties()
                        fields.Add(part.Name.Trim(), part.Value)
                    Next
                    If fields.Count <> 2 Then Throw New System.FormatException()
                    Select Case group
                        Case "moves"
                            _moves.Add(New ChatMove(AddressOfField(fields("range"), False), AddressOfField(fields("to"), True)))
                        Case "cells", "blocks"
                            Dim isCell As System.Boolean = group = "cells"
                            Dim key As System.String = If(isCell, "cell", "range")
                            Dim address = AddressOfField(fields(key), isCell)
                            fields.Remove(key)
                            Dim action = fields.First()
                            Dim op As System.String = action.Key.ToLowerInvariant()
                            If (isCell AndAlso op <> "value" AndAlso op <> "formula" AndAlso op <> "comment") OrElse (Not isCell AndAlso op = "comment") Then Throw New System.FormatException()
                            AddWrite(address, op, action.Value)
                        Case Else
                            Throw New System.FormatException()
                    End Select
                Next
            Next
            If _formats.Count > 0 Then _layout = ChatLayout.FromToken(_formats)
        End Sub

        Private Shared Function AddressOfField(token As Newtonsoft.Json.Linq.JToken, isCell As System.Boolean) As System.String
            If token Is Nothing OrElse token.Type <> Newtonsoft.Json.Linq.JTokenType.String Then Throw New System.FormatException()
            Dim address = token.ToString().Trim().ToUpperInvariant()
            If Not ChatLayout.LocalRange(address) OrElse (isCell AndAlso address.Contains(":")) Then Throw New System.FormatException()
            Return address.Replace("$", "")
        End Function

        Friend Shared Function FromLegacy(host As ThisAddIn, instructions As System.Collections.Generic.IEnumerable(Of System.String)) As ChatActions
            Dim plan As New ChatActions()
            For Each instruction As System.String In instructions
                plan.AddLegacy(host, instruction)
            Next
            Return plan
        End Function

        Private Sub AddLegacy(host As ThisAddIn, instruction As System.String)
            Dim kind As CellInstructionKind
            Dim value As System.String = host.ParseCellDirective(instruction, kind)
            Dim address = host.GetCellFromInstruction(instruction)
            If address.Length = 0 OrElse System.String.IsNullOrWhiteSpace(value) Then Throw New System.FormatException("Incomplete Excel instruction.")
            Dim quoted As System.Boolean
            If kind <> CellInstructionKind.Annotation Then value = UnwrapDirective(value, quoted)
            Select Case kind
                Case CellInstructionKind.Calculation
                    AddWrite(address, "formula", New Newtonsoft.Json.Linq.JValue(Global.SharedLibrary.SharedLibrary.SharedMethods.CleanExcelFormulaStrings(value)))
                Case CellInstructionKind.Annotation
                    AddWrite(address, "comment", New Newtonsoft.Json.Linq.JValue(Global.SharedLibrary.SharedLibrary.SharedMethods.DecodeTextLiterals(value)))
                Case CellInstructionKind.Literal
                    Dim number As System.Double
                    If Not quoted AndAlso System.Double.TryParse(value, System.Globalization.NumberStyles.Float Or System.Globalization.NumberStyles.AllowThousands,
                        System.Globalization.CultureInfo.CurrentCulture, number) Then
                        AddWrite(address, "value", New Newtonsoft.Json.Linq.JValue(number))
                    Else
                        AddWrite(address, "value", New Newtonsoft.Json.Linq.JValue(Global.SharedLibrary.SharedLibrary.SharedMethods.DecodeTextLiterals(value)))
                    End If
                Case Else
                    Throw New System.FormatException()
            End Select
        End Sub

        Private Shared Function Literal(token As Newtonsoft.Json.Linq.JToken) As System.Object
            Select Case token.Type
                Case Newtonsoft.Json.Linq.JTokenType.Null
                    Return Nothing
                Case Newtonsoft.Json.Linq.JTokenType.Boolean
                    Return CBool(token)
                Case Newtonsoft.Json.Linq.JTokenType.Integer, Newtonsoft.Json.Linq.JTokenType.Float
                    Dim n As System.Double = CDbl(token)
                    If System.Double.IsInfinity(n) OrElse System.Double.IsNaN(n) Then Throw New System.FormatException()
                    Return n
                Case Newtonsoft.Json.Linq.JTokenType.String
                    Dim value As System.String = token.ToString().Replace(Microsoft.VisualBasic.vbCrLf, Microsoft.VisualBasic.vbLf).Replace(Microsoft.VisualBasic.vbCr, Microsoft.VisualBasic.vbLf)
                    If value.Length > 32767 OrElse value.IndexOf(Microsoft.VisualBasic.ChrW(0)) >= 0 Then Throw New System.FormatException()
                    If value.Length = 0 Then Return Nothing
                    Return value
                Case Else
                    Throw New System.FormatException()
            End Select
        End Function

        Private NotInheritable Class WriteRequest
            Friend Address, Operation As System.String
            Friend ReadOnly Blocked As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            Friend HasTarget As System.Boolean
            Friend Data As System.Object
            Friend Rows As New System.Collections.Generic.List(Of System.Object())()

            Friend ReadOnly Property IsCopy As System.Boolean
                Get
                    Return Operation = "copyvaluesfrom" OrElse Operation = "transposevaluesfrom"
                End Get
            End Property

            Friend Sub Snapshot(sheet As Microsoft.Office.Interop.Excel.Worksheet)
                Dim source = sheet.Range(DirectCast(Data, System.String))
                Dim transposed As System.Boolean = Operation = "transposevaluesfrom"
                Dim height As System.Int32 = If(transposed, source.Columns.Count, source.Rows.Count)
                Dim width As System.Int32 = If(transposed, source.Rows.Count, source.Columns.Count)
                Dim raw As System.Object = source.Value2
                Dim matrix = TryCast(raw, System.Object(,))
                If matrix Is Nothing AndAlso height * width > 1 Then Throw New System.InvalidOperationException("Excel did not return the complete source.")
                Rows.Clear()
                For i As System.Int32 = 0 To height - 1
                    Dim row(width - 1) As System.Object
                    For j As System.Int32 = 0 To width - 1
                        Dim value As System.Object = If(matrix Is Nothing, raw,
                            matrix(matrix.GetLowerBound(0) + If(transposed, j, i), matrix.GetLowerBound(1) + If(transposed, i, j)))
                        If value IsNot Nothing AndAlso Not (TypeOf value Is System.Double OrElse TypeOf value Is System.String OrElse TypeOf value Is System.Boolean) Then
                            Throw New System.InvalidOperationException("Cannot copy an error or unsupported Excel value from " & source.Address & ".")
                        End If
                        row(j) = value
                    Next
                    Rows.Add(row)
                Next
            End Sub
        End Class

        Private Sub AddWrite(address As System.String, op As System.String, token As Newtonsoft.Json.Linq.JToken)
            Dim request As New WriteRequest With {.Address = address, .Operation = op}
            Select Case op
                Case "copyvaluesfrom", "transposevaluesfrom"
                    request.Data = AddressOfField(token, False)
                Case "values"
                    If token.Type <> Newtonsoft.Json.Linq.JTokenType.Array OrElse Not token.HasValues Then Throw New System.FormatException()
                    For Each row As Newtonsoft.Json.Linq.JToken In token.Children()
                        If row.Type <> Newtonsoft.Json.Linq.JTokenType.Array OrElse Not row.HasValues Then Throw New System.FormatException()
                        request.Rows.Add(row.Children().Select(Function(n) Literal(n)).ToArray())
                    Next
                Case "value"
                    request.Data = Literal(token)
                Case "formula", "comment"
                    Dim value As System.String = TryCast(Literal(token), System.String)
                    If System.String.IsNullOrWhiteSpace(value) Then Throw New System.FormatException()
                    value = value.Trim()
                    If op = "formula" Then
                        If Not value.StartsWith("=", System.StringComparison.Ordinal) OrElse value.Length < 2 OrElse value.Length > 8192 Then Throw New System.FormatException()
                    Else
                        value = MarkComment(value)
                    End If
                    request.Data = value
                Case Else
                    Throw New System.FormatException()
            End Select
            _writes.Add(request)
        End Sub

        Private Shared Sub Guard(sheet As Microsoft.Office.Interop.Excel.Worksheet, current As System.Func(Of System.Boolean))
            If current IsNot Nothing AndAlso Not current.Invoke() Then Throw New System.InvalidOperationException("The Excel window or write permission changed.")
            RequireSingleChatSheet(sheet)
            If (GetAsyncKeyState(CInt(System.Windows.Forms.Keys.Escape)) And &H8000) <> 0 Then Throw New System.OperationCanceledException("Cancelled.")
        End Sub

        Private Shared Function WriteRestriction(cell As Microsoft.Office.Interop.Excel.Range, annotation As System.Boolean) As System.String
            If CBool(cell.MergeCells) AndAlso cell.Address <> DirectCast(cell.MergeArea.Cells.Item(1, 1), Microsoft.Office.Interop.Excel.Range).Address Then
                Return "Write only to the top left of " & cell.MergeArea.Address
            End If
            If Not annotation AndAlso CBool(cell.HasArray) Then Return "Excel cannot overwrite part of an array formula"
            Return ""
        End Function

        Private Shared Sub ValidateWrite(cell As Microsoft.Office.Interop.Excel.Range, annotation As System.Boolean)
            Dim reason = WriteRestriction(cell, annotation)
            If reason.Length > 0 Then Throw New System.InvalidOperationException(cell.Address & " — " & reason & ".")
        End Sub

        Private Sub Check(sheet As Microsoft.Office.Interop.Excel.Worksheet, current As System.Func(Of System.Boolean),
                          scope As SheetObjects, useCellPermissions As System.Boolean)
            Guard(sheet, current)
            _count = 0
            _issues = New CellWriteIssues()
            Dim protectedInputs = useCellPermissions AndAlso sheet.ProtectContents
            ' On a protected form, keep its layout and report any omitted formatting separately.
            _keepLayout = protectedInputs AndAlso _layout IsNot Nothing AndAlso _writes.Any(Function(edit) edit.Operation <> "comment")
            Dim occupied As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            Dim checkedMoves As New System.Collections.Generic.List(Of ChatMove)()
            For Each item As ChatMove In _moves
                item.Check(sheet, checkedMoves)
                checkedMoves.Add(item)
            Next
            If _layout IsNot Nothing AndAlso Not _keepLayout Then _layout.Check(sheet, _moves.Count > 0)
            For Each request As WriteRequest In _writes
                Dim area = sheet.Range(request.Address)
                Dim nr As System.Int32 = area.Rows.Count
                Dim nc As System.Int32 = area.Columns.Count
                _count += CLng(nr) * nc
                If _count > MaxWrites Then Throw New System.InvalidOperationException("Split the write into smaller blocks.")
                If request.IsCopy Then
                    Dim source = sheet.Range(DirectCast(request.Data, System.String))
                    Dim transpose = request.Operation = "transposevaluesfrom"
                    If source.Rows.Count <> If(transpose, nc, nr) OrElse source.Columns.Count <> If(transpose, nr, nc) Then
                        Throw New System.FormatException("The copy dimensions do not match " & request.Address & ".")
                    End If
                End If
                If request.Operation = "values" AndAlso (request.Rows.Count <> nr OrElse request.Rows.Any(Function(row) row.Length <> nc)) Then
                    Throw New System.FormatException("The number of values does not match " & request.Address & ".")
                End If
                request.Blocked.Clear()
                request.HasTarget = False
                For Each cell As Microsoft.Office.Interop.Excel.Range In area.Cells
                    If request.Operation <> "comment" AndAlso Not occupied.Add(cell.Address) Then Throw New System.InvalidOperationException("Multiple writes to " & cell.Address & ".")
                    If protectedInputs Then
                        Dim reason = CellWriteBlock(cell)
                        If reason = "" Then reason = WriteRestriction(cell, request.Operation = "comment")
                        If reason = "" AndAlso request.Operation = "comment" AndAlso sheet.ProtectDrawingObjects Then
                            reason = "Excel protects comments and objects on this sheet"
                        End If
                        If reason.Length > 0 Then
                            request.Blocked.Add(cell.Address)
                            _issues.Add(cell.Row, cell.Column, reason)
                            Continue For
                        End If
                    End If
                    request.HasTarget = True
                    If _layout IsNot Nothing AndAlso Not _keepLayout Then _layout.CheckWrite(cell)
                    Dim projected = cell
                    For Each movement As ChatMove In _moves
                        projected = movement.Project(cell)
                        If projected IsNot cell Then Exit For
                    Next
                    If projected IsNot Nothing AndAlso Not protectedInputs Then ValidateWrite(projected, request.Operation = "comment")
                Next
            Next
            CheckObjects(sheet, scope, current, occupied)
            ' Approval belongs to the exact formula and its complete destination.
            ' A declined formula must never leave a move or a partial table behind.
            For Each request As WriteRequest In _writes
                If request.Operation <> "formula" OrElse Not request.HasTarget Then Continue For
                Guard(sheet, current)
                If Not ApproveFormula(sheet.Range(request.Address), DirectCast(request.Data, System.String), True) Then
                    Throw New System.OperationCanceledException("A formula was declined. No changes were made.")
                End If
            Next
        End Sub

        Friend Function Execute(host As ThisAddIn, sheet As Microsoft.Office.Interop.Excel.Worksheet,
                                current As System.Func(Of System.Boolean), Optional batchOwner As ChatUndoStep = Nothing,
                                Optional scope As SheetObjects = Nothing, Optional useCellPermissions As System.Boolean = False) As System.String
            If VbaBody IsNot Nothing Then Throw New System.InvalidOperationException("VBA requires interactive review in Excel Chat.")
            If Not HasChanges Then Throw New System.InvalidOperationException("No Excel actions to apply.")
            If _programGrant IsNot Nothing Then
                Dim stillCurrent = current
                current = Function() SameExcelObject(sheet, _programSheet) AndAlso _programGrant() AndAlso (stillCurrent Is Nothing OrElse stillCurrent.Invoke())
            End If
            Check(sheet, current, scope, useCellPermissions)
            Guard(sheet, current)
            ValidateObjects()
            If _count > 0 AndAlso _count = SkippedCells Then Return "Excel · No changes. " & _issues.Describe(sheet.Name)
            Dim batch As New ChatUndoStep(sheet, useCellPermissions)
            If _moves.Count > 0 OrElse _objects.Count > 0 OrElse (_layout IsNot Nothing AndAlso Not _keepLayout) Then batch.CellContentsOnly = False
            If batchOwner IsNot Nothing AndAlso batchOwner.Sheet IsNot sheet Then Throw New System.InvalidOperationException("Undo belongs to another sheet.")
            Try
                If _writes.Count = 0 Then
                    Apply(host, batch, current)
                Else
                    host.RunWorksheetInstructions(batch, current, Me)
                End If
            Catch ex As System.Exception
                ' An incomplete rollback has no reliable final footprint.
                batch.Glow = Nothing
                System.Diagnostics.Trace.WriteLine("Excel actions: " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
                If batch.Actions.Count = 0 Then Throw
                Try
                    batch.Revert()
                Catch rollback As System.Exception
                    System.Diagnostics.Trace.WriteLine("Excel rollback: " & rollback.GetType().Name & " " & rollback.HResult.ToString("X8"))
                    Throw New System.InvalidOperationException(ex.Message & " Some changes remain. Review the original sheet and use Red Ink Undo. " & rollback.Message, ex)
                End Try
                Throw New System.InvalidOperationException(ex.Message & " Recorded edits were rolled back.", ex)
            Finally
                If batch.Actions.Count > 0 Then
                    If batchOwner Is Nothing Then
                        host.SaveChatStep(batch)
                    Else
                        batchOwner.Actions.Push(AddressOf batch.Revert)
                    End If
                End If
            End Try
            Dim receipt As New System.Collections.Generic.List(Of System.String)()
            If _moves.Count > 0 Then receipt.Add("ranges moved " & _moves.Count.ToString(Invariant))
            If _count > 0 Then receipt.Add("cell actions " & (_count - SkippedCells).ToString(Invariant))
            If SkippedCells > 0 Then receipt.Add("Skipped " & SkippedCells.ToString(Invariant) & " · " & _issues.Describe(sheet.Name))
            If _keepLayout Then
                receipt.Add("Kept the protected layout at " & _layout.Targets() & ".")
            ElseIf _layout IsNot Nothing Then
                receipt.Add("layout applied")
            End If
            For Each family In _objects.GroupBy(Function(edit) edit.Tag)
                receipt.Add(family.Key & " changes " & family.Count().ToString(Invariant))
            Next
            If _objects.Any(Function(edit) edit.Has("point") AndAlso edit.Has("visible")) Then
                receipt.Add("Point visibility affects the symbol and label only. The value still counts towards totals and scales.")
            End If
            If _threads.Any(Function(group) group.Deletes) Then receipt.Add("Undo restores deleted text. Author, time, formatting and reply order may differ.")
            Return "Excel · " & System.String.Join(" · ", receipt)
        End Function

        ' Chat keeps its change observer attached through all modal preflight steps.
        Friend Property BeforeChatWrite As System.Action

        Friend Sub Apply(host As ThisAddIn, batch As ChatUndoStep, current As System.Func(Of System.Boolean))
            Dim sheet = batch.Sheet
            If BeforeChatWrite IsNot Nothing Then
                Guard(sheet, current)
                BeforeChatWrite.Invoke()
                BeforeChatWrite = Nothing
            End If
            For Each item As ChatMove In _moves
                Guard(sheet, current)
                item.Apply(batch)
            Next
            If _moves.Count > 0 AndAlso _layout IsNot Nothing Then _layout.Check(sheet)
            ' Snapshot every source before the first write, including overlaps.
            For Each request As WriteRequest In _writes
                If request.IsCopy AndAlso request.HasTarget Then
                    Guard(sheet, current)
                    request.Snapshot(sheet)
                End If
            Next
            For Each request As WriteRequest In _writes
                If Not request.HasTarget Then Continue For
                Dim area = sheet.Range(request.Address)
                Dim relative As System.String = Nothing
                Dim triedConversion As System.Boolean = False
                Dim row As System.Int32 = area.Row
                Dim col As System.Int32 = area.Column
                For Each cell As Microsoft.Office.Interop.Excel.Range In area.Cells
                    Guard(sheet, current)
                    If request.Blocked.Count > 0 AndAlso request.Blocked.Contains(cell.Address) Then Continue For
                    Try
                        Dim protectedSheet = sheet.ProtectContents
                        If protectedSheet Then
                            Dim reason = CellWriteBlock(cell)
                            If reason.Length > 0 Then
                                If Not batch.UseCellPermissions Then Throw New System.InvalidOperationException(reason & ".")
                                _issues.Add(cell.Row, cell.Column, reason)
                                Continue For
                            End If
                        End If
                        If _moves.Count > 0 Then ValidateWrite(cell, request.Operation = "comment")
                        If request.Operation = "comment" Then
                            host.AddExcelComment(cell, DirectCast(request.Data, System.String), batch)
                            batch.Glow?.AddCell(cell)
                            batch.CellContentsOnly = False
                            Continue For
                        End If
                        Dim value As System.Object = request.Data
                        If request.Operation = "values" OrElse request.IsCopy Then value = request.Rows(cell.Row - row)(cell.Column - col)
                        Dim before As New ChatCellImage(cell)
                        Dim oldText As System.String = If(batch.Glow Is Nothing, Nothing, before.DisplayValue(cell))
                        Try
                            If request.Operation = "formula" Then
                                If before.FormatCode = "@" AndAlso protectedSheet AndAlso Not sheet.Protection.AllowFormattingCells Then
                                    _issues.Add(cell.Row, cell.Column, "Change the Text format to General before inserting a formula")
                                    Continue For
                                End If
                                ' A locked first destination must not silently rebase the remaining formulas.
                                If relative Is Nothing AndAlso (cell.Row <> row OrElse cell.Column <> col) Then
                                    If Not triedConversion Then
                                        triedConversion = True
                                        relative = RelativeFormulaAt(sheet, row, col, DirectCast(value, System.String))
                                    End If
                                    If relative Is Nothing Then
                                        _issues.Add(cell.Row, cell.Column, "Excel could not translate the formula from " & ExcelReviewCell.A1(row, col) & ". Supply a formula for this cell")
                                        Continue For
                                    End If
                                End If
                                If before.FormatCode = "@" Then cell.NumberFormat = "General"
                                If relative Is Nothing Then
                                    host.AssignApprovedFormula(cell, DirectCast(value, System.String), sheet.Application, True)
                                    If request.Address.Contains(":") Then relative = CStr(cell.FormulaR1C1)
                                Else
                                    cell.FormulaR1C1 = relative
                                End If
                                If Not CBool(cell.HasFormula) Then Throw New System.InvalidOperationException("Excel did not confirm the formula.")
                            ElseIf value Is Nothing Then
                                cell.ClearContents()
                                If CBool(cell.HasFormula) OrElse cell.Value2 IsNot Nothing Then Throw New System.InvalidOperationException("Excel did not clear the contents.")
                            ElseIf TypeOf value Is System.String Then
                                before.WriteText(cell, DirectCast(value, System.String), protectedSheet)
                            Else
                                cell.Value2 = value
                                If CBool(cell.HasFormula) OrElse Not System.Object.Equals(value, cell.Value2) Then Throw New System.InvalidOperationException("Excel changed the supplied value.")
                            End If
                            If value IsNot Nothing AndAlso Not protectedSheet Then before.ApplyDefaults(cell)
                        Catch denied As System.Runtime.InteropServices.COMException When protectedSheet AndAlso batch.UseCellPermissions AndAlso denied.ErrorCode = &H800A03EC
                            ' Continue only if Excel left this destination completely untouched.
                            If Not before.Unchanged(cell) Then Throw
                            System.Diagnostics.Trace.WriteLine("Excel chat write " & cell.Address & " " & denied.ErrorCode.ToString("X8"))
                            _issues.Add(cell.Row, cell.Column, "Excel refused the " & request.Operation & " edit. Check the cell and its permissions")
                        Finally
                            before.Record(cell, batch, oldText:=oldText)
                        End Try
                    Catch ex As System.Exception
                        Throw New System.InvalidOperationException("Excel stopped at " & sheet.Name & "!" & cell.Address(False, False) & " (" & request.Operation & "). " & ex.Message, ex)
                    End Try
                Next
            Next
            If _layout IsNot Nothing AndAlso Not _keepLayout Then ApplyLayout(batch, current)
            ApplyObjects(batch, current)
        End Sub

        Private Shared Function RelativeFormulaAt(sheet As Microsoft.Office.Interop.Excel.Worksheet, row As System.Int32,
                                                  column As System.Int32, formula As System.String) As System.String
            Try
                If formula.Length > 255 Then Return Nothing
                ' Omit ToAbsolute so Excel keeps absolute and mixed references.
                Dim origin = sheet.Range(ExcelReviewCell.A1(row, column))
                Dim result = TryCast(sheet.Application.ConvertFormula(formula, Microsoft.Office.Interop.Excel.XlReferenceStyle.xlA1,
                    Microsoft.Office.Interop.Excel.XlReferenceStyle.xlR1C1, RelativeTo:=origin), System.String)
                If result IsNot Nothing AndAlso result.StartsWith("=", System.StringComparison.Ordinal) Then Return result
            Catch ex As System.Runtime.InteropServices.COMException
                System.Diagnostics.Trace.WriteLine("Excel formula translation " & ex.HResult.ToString("X8"))
            End Try
            Return Nothing
        End Function

        Private Sub ApplyLayout(batch As ChatUndoStep, current As System.Func(Of System.Boolean))
            Guard(batch.Sheet, current)
            Try
                _layout.Glow = batch.Glow
                _layout.Apply(current)
            Catch
                Try
                    _layout.Restore()
                Finally
                    If _layout.CanUndo Then batch.Actions.Push(AddressOf _layout.UndoEdit)
                End Try
                Throw
            Finally
                _layout.Glow = Nothing
            End Try
            If _layout.CanUndo Then batch.Actions.Push(AddressOf _layout.UndoEdit)
        End Sub

        ' Freestyle is an editable, plain-text view of the validated plan.
        ' Each row is self-contained. Quotes protect brackets and separators.
        Private Shared Function ShowValue(value As System.Object) As System.String
            If value Is Nothing Then Return "null"
            If TypeOf value Is System.String Then
                Return "'" & DirectCast(value, System.String).Replace("\", "\\").Replace("'", "''").
                    Replace(Microsoft.VisualBasic.vbCr, "\r").Replace(Microsoft.VisualBasic.vbLf, "\n").Replace(Microsoft.VisualBasic.vbTab, "\t") & "'"
            End If
            If TypeOf value Is System.Double Then Return CDbl(value).ToString("R", Invariant)
            Return System.Convert.ToString(value, Invariant)
        End Function

        Private Shared Function ShowLayout(item As Newtonsoft.Json.Linq.JToken) As System.String
            Dim address As System.String = ""
            Dim properties As New System.Collections.Generic.List(Of System.String)()
            For Each prop As Newtonsoft.Json.Linq.JProperty In DirectCast(item, Newtonsoft.Json.Linq.JObject).Properties()
                Dim key = prop.Name.Trim()
                If key.Equals("range", System.StringComparison.OrdinalIgnoreCase) Then
                    address = prop.Value.ToString().Trim()
                    Continue For
                End If
                Dim value = If(prop.Value.Type = Newtonsoft.Json.Linq.JTokenType.Array,
                    System.String.Join(" | ", prop.Value.Children().Select(Function(v) ShowValue(Literal(v)))), ShowValue(Literal(prop.Value)))
                properties.Add("[" & key & ": " & value & "]")
            Next
            Return "[Format: " & address & "] " & System.String.Join(" ", properties)
        End Function

        Private Function Lines() As System.String()
            Dim output As New System.Collections.Generic.List(Of System.String)()
            For Each item In _moves
                output.Add("[Move: " & item.Source & "] [To: " & item.Anchor & "]")
            Next
            For Each edit In _writes
                Dim value = ShowValue(edit.Data)
                If edit.Operation = "values" Then
                    value = System.String.Join(" / ", edit.Rows.Select(Function(row) System.String.Join(" | ", row.Select(Function(v) ShowValue(v)))))
                ElseIf edit.IsCopy OrElse (edit.Operation = "formula" AndAlso DirectCast(edit.Data, System.String).IndexOfAny(
                    {Microsoft.VisualBasic.ChrW(10), Microsoft.VisualBasic.ChrW(13)}) < 0) Then
                    value = DirectCast(edit.Data, System.String)
                End If
                Dim op = edit.Operation
                Dim kind = If(edit.Address.Contains(":") OrElse edit.IsCopy OrElse op = "values", "Range", "Cell")
                output.Add("[" & kind & ": " & edit.Address & "] [" & op.Substring(0, 1).ToUpperInvariant() & op.Substring(1) & ": " & value & "]")
            Next
            For Each item In _formats
                output.Add(ShowLayout(item))
            Next
            For Each edit In _objects
                output.Add(edit.PreviewLine())
            Next
            Return output.Select(Function(line, i) (i + 1).ToString(Invariant) & ". " & line).ToArray()
        End Function

        Friend Function Preview() As System.String
            Return System.String.Join(System.Environment.NewLine, Lines())
        End Function

        Private Shared Function ReadLiteral(text As System.String) As Newtonsoft.Json.Linq.JToken
            If text.Length = 0 Then Throw New System.FormatException()
            If text.StartsWith("'", System.StringComparison.Ordinal) Then
                If text.Length < 2 OrElse Not text.EndsWith("'", System.StringComparison.Ordinal) Then Throw New System.FormatException()
                Dim result As New System.Text.StringBuilder()
                Dim i As System.Int32 = 1
                While i < text.Length - 1
                    Dim c = text(i)
                    If c = "'"c OrElse c = "\"c Then
                        i += 1
                        If i >= text.Length - 1 Then Throw New System.FormatException()
                        If c = "'"c Then
                            If text(i) <> "'"c Then Throw New System.FormatException()
                        Else
                            Select Case text(i)
                                Case "n"c : c = Microsoft.VisualBasic.ChrW(10)
                                Case "r"c : c = Microsoft.VisualBasic.ChrW(13)
                                Case "t"c : c = Microsoft.VisualBasic.ChrW(9)
                                Case "\"c : c = "\"c
                                Case Else : Throw New System.FormatException()
                            End Select
                        End If
                    End If
                    result.Append(c)
                    i += 1
                End While
                Return New Newtonsoft.Json.Linq.JValue(result.ToString())
            End If
            Dim flag As System.Boolean
            Dim number As System.Double
            If System.Boolean.TryParse(text, flag) Then Return New Newtonsoft.Json.Linq.JValue(flag)
            If text.Equals("null", System.StringComparison.OrdinalIgnoreCase) Then Return Newtonsoft.Json.Linq.JValue.CreateNull()
            If System.Double.TryParse(text, System.Globalization.NumberStyles.Float, Invariant, number) AndAlso
                Not System.Double.IsNaN(number) AndAlso Not System.Double.IsInfinity(number) Then Return New Newtonsoft.Json.Linq.JValue(number)
            Throw New System.FormatException("Put literal text in single quotes and use a decimal point for numbers.")
        End Function

        Private Shared Function SplitOutside(text As System.String, delimiter As System.Char) As System.Collections.Generic.List(Of System.String)
            Dim parts As New System.Collections.Generic.List(Of System.String)()
            Dim quoted As System.Boolean = False
            Dim start As System.Int32 = 0
            For i As System.Int32 = 0 To text.Length - 1
                If text(i) = "'"c Then quoted = Not quoted
                If quoted OrElse text(i) <> delimiter Then Continue For
                parts.Add(text.Substring(start, i - start).Trim())
                start = i + 1
            Next
            If quoted Then Throw New System.FormatException("Close the quoted text.")
            parts.Add(text.Substring(start).Trim())
            Return parts
        End Function

        Private Shared Function ReadRow(text As System.String) As Newtonsoft.Json.Linq.JArray
            Dim result As New Newtonsoft.Json.Linq.JArray()
            For Each part In SplitOutside(text, "|"c)
                result.Add(ReadLiteral(part))
            Next
            Return result
        End Function

        Private Sub AddEditedLine(line As System.String, kind As System.String)
            Dim head = System.Text.RegularExpressions.Regex.Match(line, "^\[(Cell|Range|Move|Format|Comment|Chart|Filter|Pivot)\s*:\s*([A-Za-z0-9:$]+)\s*\]\s+(.+)$",
                System.Text.RegularExpressions.RegexOptions.IgnoreCase Or System.Text.RegularExpressions.RegexOptions.CultureInvariant, System.TimeSpan.FromSeconds(1))
            If Not head.Success Then Throw New System.FormatException()
            Dim tag = head.Groups(1).Value.ToLowerInvariant()
            If (kind = "move") <> (tag = "move") OrElse (kind = "format") <> (tag = "format") Then Throw New System.FormatException()
            Dim named = {"chart", "pivot", "filter"}.Contains(tag)
            If named OrElse tag = "comment" OrElse {"comment", "chart", "pivot", "filter"}.Contains(kind) Then
                If tag <> kind Then Throw New System.FormatException()
            End If
            Dim address = If(named, head.Groups(2).Value, AddressOfField(New Newtonsoft.Json.Linq.JValue(head.Groups(2).Value), tag = "cell" OrElse tag = "comment"))
            Dim body = head.Groups(3).Value.Trim()
            If Not body.EndsWith("]", System.StringComparison.Ordinal) Then Throw New System.FormatException()
            body = body.Substring(0, body.Length - 1)
            If tag = "format" OrElse named OrElse tag = "comment" Then
                Dim obj As New Newtonsoft.Json.Linq.JObject()
                obj.Add(If(named, "action", If(tag = "comment", "cell", "range")), New Newtonsoft.Json.Linq.JValue(address))
                For Each attribute In SplitOutside(body, "]"c)
                    Dim colon = attribute.IndexOf(":"c)
                    If colon < 2 OrElse Not attribute.StartsWith("[", System.StringComparison.Ordinal) Then Throw New System.FormatException()
                    Dim key = attribute.Substring(1, colon - 1).Trim().ToLowerInvariant()
                    Dim field = attribute.Substring(colon + 1).Trim()
                    If obj.Property(key) IsNot Nothing Then Throw New System.FormatException()
                    Dim data As Newtonsoft.Json.Linq.JToken
                    If key = "dropdown" OrElse (named AndAlso {"rows", "columns", "pages", "values"}.Contains(key)) Then
                        data = ReadRow(field)
                    Else
                        data = ReadLiteral(field)
                    End If
                    obj.Add(key, data)
                Next
                If tag = "format" Then
                    _formats.Add(obj)
                Else
                    _objects.Add(New ObjectEdit(tag, obj))
                End If
                Return
            End If
            Dim separator = body.IndexOf(":"c)
            If separator < 2 OrElse Not body.StartsWith("[", System.StringComparison.Ordinal) Then Throw New System.FormatException()
            Dim op = body.Substring(1, separator - 1).Trim().ToLowerInvariant()
            Dim value = body.Substring(separator + 1).Trim()
            If tag = "move" Then
                If op <> "to" Then Throw New System.FormatException()
                _moves.Add(New ChatMove(address, AddressOfField(New Newtonsoft.Json.Linq.JValue(value), True)))
                Return
            End If
            Dim token As Newtonsoft.Json.Linq.JToken
            Select Case op
                Case "values"
                    If tag <> "range" Then Throw New System.FormatException()
                    Dim rows As New Newtonsoft.Json.Linq.JArray()
                    For Each row In SplitOutside(value, "/"c)
                        rows.Add(ReadRow(row))
                    Next
                    token = rows
                Case "copyvaluesfrom", "transposevaluesfrom"
                    If tag <> "range" Then Throw New System.FormatException()
                    token = New Newtonsoft.Json.Linq.JValue(value)
                Case "formula"
                    token = If(value.StartsWith("=", System.StringComparison.Ordinal), New Newtonsoft.Json.Linq.JValue(value), ReadLiteral(value))
                Case "comment", "value"
                    If op = "comment" AndAlso tag <> "cell" Then Throw New System.FormatException()
                    token = ReadLiteral(value)
                Case Else
                    Throw New System.FormatException()
            End Select
            AddWrite(address, op, token)
        End Sub

        Friend Function SelectPreview(selected As System.String) As ChatActions
            Dim result As New ChatActions() With {._programGrant = _programGrant, ._programSheet = _programSheet}
            Dim total = _moves.Count + _writes.Count + _formats.Count + _objects.Count
            Dim last As System.Int32 = 0
            Dim taken As System.Int32 = 0
            For Each part As System.String In If(selected, "").Split({Microsoft.VisualBasic.ChrW(10), Microsoft.VisualBasic.ChrW(13)}, System.StringSplitOptions.RemoveEmptyEntries)
                Dim line = part.Trim()
                If line.Length = 0 Then Continue For
                Dim sep = line.IndexOf("."c)
                Dim id As System.Int32
                If sep < 1 OrElse Not System.Int32.TryParse(line.Substring(0, sep), id) OrElse id <= last OrElse id > total Then
                    Throw New System.InvalidOperationException("Keep the original line numbers in ascending order and select complete lines.")
                End If
                Dim kind = If(id <= _moves.Count, "move", If(id <= _moves.Count + _writes.Count, "write", "format"))
                Dim offset = id - (total - _objects.Count) - 1
                If offset >= 0 Then kind = _objects(offset).Tag
                Try
                    result.AddEditedLine(line.Substring(sep + 1).Trim(), kind)
                Catch ex As System.FormatException
                    Throw New System.FormatException("Check Freestyle line " & id.ToString(Invariant) & ". Keep complete brackets and use single quotes for text.", ex)
                End Try
                last = id
                taken += 1
            Next
            If _moves.Count > 0 AndAlso taken <> total Then Throw New System.InvalidOperationException("A move and its related edits must be applied together. Use Apply all.")
            If result._formats.Count > 0 Then result._layout = ChatLayout.FromToken(result._formats)
            If Not result.HasChanges Then Throw New System.InvalidOperationException("Select one or more complete action lines.")
            Return result
        End Function
    End Class
End Class
