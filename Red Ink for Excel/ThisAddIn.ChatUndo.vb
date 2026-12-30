' Part of "Red Ink" (Red Ink for Excel)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
Option Strict On
Option Explicit On
Option Infer On

Partial Public Class ThisAddIn
    ' One group per response, in reverse execution order. No Excel OnKey mapping,
    ' VBA callback, clipboard operation or change to the active workbook.
    Public NotInheritable Class ChatUndoStep
        Friend ReadOnly Sheet As Microsoft.Office.Interop.Excel.Worksheet
        Friend ReadOnly Actions As New System.Collections.Generic.Stack(Of System.Action)()

        Friend Sub New(target As Microsoft.Office.Interop.Excel.Worksheet)
            Sheet = target
        End Sub

        Friend Sub Revert()
            While Actions.Count > 0
                RequireSingleChatSheet(Sheet)
                Actions.Peek().Invoke()
                Actions.Pop()
            End While
        End Sub

        Friend Sub NoteAdded(note As System.Object)
            ' The comment object is the one returned by AddCommentThreaded/AddReply.
            ' Never address comments by text, ordinal or the current selection.
            If note Is Nothing Then Throw New System.InvalidOperationException("Excel did not identify the new comment.")
            Dim original As System.String = CommentText(note)
            Actions.Push(Sub()
                             Dim replies = Microsoft.VisualBasic.Interaction.CallByName(note, "Replies", Microsoft.VisualBasic.CallType.Get)
                             If CInt(Microsoft.VisualBasic.Interaction.CallByName(replies, "Count", Microsoft.VisualBasic.CallType.Get)) <> 0 OrElse
                                 Not System.String.Equals(original, CommentText(note), System.StringComparison.Ordinal) Then
                                 Throw New System.InvalidOperationException("A comment was edited or received replies. It was preserved.")
                             End If
                             Microsoft.VisualBasic.Interaction.CallByName(note, "Delete", Microsoft.VisualBasic.CallType.Method)
                         End Sub)
        End Sub

        Private Shared Function CommentText(note As System.Object) As System.String
            Return CStr(Microsoft.VisualBasic.Interaction.CallByName(note, "Text", Microsoft.VisualBasic.CallType.Method))
        End Function
    End Class

    Private NotInheritable Class ChatCellImage
        ' The Office 15 PIA does not declare Range.Formula2. Excel may still
        ' expose it at runtime. Restore with the same property used to read it.
        Private Const Formula2Property As System.String = "Formula2"

        Friend ReadOnly FormatCode As System.String
        Private ReadOnly _formula As System.String
        Private ReadOnly _modern As System.Boolean
        Private ReadOnly _literal As System.Object
        Private ReadOnly _horizontal, _vertical, _wrap As System.Object

        Friend Sub New(cell As Microsoft.Office.Interop.Excel.Range)
            FormatCode = CStr(cell.NumberFormat)
            _horizontal = cell.HorizontalAlignment
            _vertical = cell.VerticalAlignment
            _wrap = cell.WrapText
            If CBool(cell.HasFormula) Then
                Try
                    _formula = CStr(Microsoft.VisualBasic.Interaction.CallByName(
                        cell, Formula2Property, Microsoft.VisualBasic.CallType.Get))
                    _modern = True
                Catch ex As System.Exception When TypeOf ex Is System.MissingMemberException OrElse
                        TypeOf ex Is System.Runtime.InteropServices.COMException
                    System.Diagnostics.Trace.WriteLine("Excel chat undo reads Formula: " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
                    _formula = CStr(cell.Formula)
                End Try
            Else
                _literal = cell.Value2
            End If
        End Sub

        Private Shared Function ContentType(value As System.Object) As System.TypeCode
            If TypeOf value Is System.String Then Return System.TypeCode.String
            If TypeOf value Is System.Double OrElse TypeOf value Is System.Decimal Then Return System.TypeCode.Double
            Return System.TypeCode.Empty
        End Function

        ' Excel General follows the result of a formula, even after recalculation.
        ' For a new cell consult matching neighbours on the same axis. An
        ' ambiguous pair is not evidence for either format.
        Private Shared Function Neighbours(cell As Microsoft.Office.Interop.Excel.Range, kind As System.TypeCode,
                                          alongColumn As System.Boolean) As System.Collections.Generic.List(Of Microsoft.Office.Interop.Excel.Range)
            Dim matches As New System.Collections.Generic.List(Of Microsoft.Office.Interop.Excel.Range)()
            For Each delta As System.Int32 In {-1, 1}
                Dim row = cell.Row + If(alongColumn, delta, 0)
                Dim column = cell.Column + If(alongColumn, 0, delta)
                If row < 1 OrElse column < 1 OrElse row > cell.Worksheet.Rows.Count OrElse column > cell.Worksheet.Columns.Count Then Continue For
                Dim neighbour = DirectCast(cell.Worksheet.Cells.Item(row, column), Microsoft.Office.Interop.Excel.Range)
                If Not CBool(neighbour.MergeCells) AndAlso ContentType(neighbour.Value2) = kind Then matches.Add(neighbour)
            Next
            Return matches
        End Function

        Friend Sub ApplyDefaults(cell As Microsoft.Office.Interop.Excel.Range)
            If _formula IsNot Nothing OrElse _literal IsNot Nothing Then Return
            Dim general = CInt(Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignGeneral)
            Dim bottom = CInt(Microsoft.Office.Interop.Excel.XlVAlign.xlVAlignBottom)
            Dim kind = ContentType(cell.Value2)
            Dim top = CInt(Microsoft.Office.Interop.Excel.XlVAlign.xlVAlignTop)
            If CInt(_vertical) = bottom AndAlso FormatCode = "General" Then cell.VerticalAlignment = top
            If kind = System.TypeCode.Empty OrElse CBool(cell.MergeCells) Then Return
            Dim peers = Neighbours(cell, kind, True)
            If peers.Count = 0 Then peers = Neighbours(cell, kind, False)
            If peers.Count = 0 Then Return
            Dim first = peers(0)
            If CInt(_horizontal) = general Then
                Dim horizontal = CInt(first.HorizontalAlignment)
                If horizontal <> general AndAlso peers.All(Function(p) CInt(p.HorizontalAlignment) = horizontal) Then
                    cell.HorizontalAlignment = horizontal
                End If
            End If
            If CInt(_vertical) = bottom AndAlso FormatCode = "General" Then
                Dim vertical = CInt(first.VerticalAlignment)
                If peers.All(Function(p) CInt(p.VerticalAlignment) = vertical) Then cell.VerticalAlignment = vertical
            End If
            If FormatCode <> "General" OrElse CStr(cell.NumberFormat) <> "General" Then Return
            Dim code = CStr(first.NumberFormat)
            If code = "General" OrElse (code = "@" AndAlso kind <> System.TypeCode.String) Then Return
            If peers.All(Function(p) System.String.Equals(CStr(p.NumberFormat), code, System.StringComparison.Ordinal)) Then
                cell.NumberFormat = code
                If Not System.String.Equals(code, CStr(cell.NumberFormat), System.StringComparison.Ordinal) Then Throw New System.InvalidOperationException("Excel did not confirm the inherited format.")
            End If
        End Sub

        Private Function SameContent(other As ChatCellImage) As System.Boolean
            Return System.String.Equals(_formula, other._formula, System.StringComparison.Ordinal) AndAlso System.Object.Equals(_literal, other._literal)
        End Function

        Private Function Same(other As ChatCellImage) As System.Boolean
            Return SameContent(other) AndAlso FormatCode = other.FormatCode AndAlso
                System.Object.Equals(_horizontal, other._horizontal) AndAlso System.Object.Equals(_vertical, other._vertical) AndAlso
                System.Object.Equals(_wrap, other._wrap)
        End Function

        Friend Sub Record(cell As Microsoft.Office.Interop.Excel.Range, batch As ChatUndoStep)
            Dim written As New ChatCellImage(cell)
            If Same(written) Then Return
            batch.Actions.Push(Sub() Restore(cell, written))
        End Sub

        Private Sub Restore(cell As Microsoft.Office.Interop.Excel.Range, written As ChatCellImage)
            Dim current As New ChatCellImage(cell)
            If Same(current) Then Return
            If Not written.Same(current) Then
                Throw New System.InvalidOperationException(cell.Address & " changed after the chat edit. Your later edit was preserved.")
            End If
            If Not SameContent(current) Then
                If _formula IsNot Nothing Then
                    cell.NumberFormat = "General"
                    If _modern Then
                        Microsoft.VisualBasic.Interaction.CallByName(
                            cell, Formula2Property, Microsoft.VisualBasic.CallType.Let, _formula)
                    Else
                        cell.Formula = _formula
                    End If
                    If Not CBool(cell.HasFormula) Then Throw New System.InvalidOperationException("Excel could not restore the original formula in " & cell.Address)
                ElseIf _literal Is Nothing Then
                    cell.ClearContents()
                ElseIf TypeOf _literal Is System.String Then
                    WriteLiteralCell(cell, DirectCast(_literal, System.String))
                Else
                    cell.Value2 = _literal
                End If
            End If
            cell.NumberFormat = FormatCode
            cell.HorizontalAlignment = _horizontal
            cell.VerticalAlignment = _vertical
            cell.WrapText = _wrap
            If Not Same(New ChatCellImage(cell)) Then Throw New System.InvalidOperationException("Excel could not confirm the previous state of " & cell.Address)
        End Sub
    End Class

    Friend Shared Sub RequireSingleChatSheet(sheet As Microsoft.Office.Interop.Excel.Worksheet)
        If sheet Is Nothing OrElse sheet.Application.ActiveSheet IsNot sheet Then Throw New System.InvalidOperationException("Return to the original worksheet.")
        Dim window = sheet.Application.ActiveWindow
        If window Is Nothing OrElse window.ActiveSheet IsNot sheet OrElse window.SelectedSheets.Count <> 1 Then
            Throw New System.InvalidOperationException("Activate the original worksheet and ungroup sheets first.")
        End If
    End Sub

    Private ReadOnly _chatSteps As New System.Collections.Generic.List(Of ChatUndoStep)()
    Private _undoingChat As System.Boolean

    Friend ReadOnly Property HasChatUndo As System.Boolean
        Get
            Return _chatSteps.Count > 0
        End Get
    End Property

    Friend Function CurrentChatUndoCount() As System.Int32
        If _undoingChat OrElse undoStates.Count > 0 OrElse Not HasChatUndo Then Return 0
        Try
            Dim active = TryCast(Application.ActiveSheet, Microsoft.Office.Interop.Excel.Worksheet)
            Return _chatSteps.Where(Function(item) item.Sheet Is active).Count()
        Catch ex As System.Runtime.InteropServices.COMException
            System.Diagnostics.Debug.WriteLine("Excel chat undo availability: " & ex.Message)
            Return 0
        End Try
    End Function

    ' A free VBA operation has no comparable snapshot. Never offer a stale
    ' undo for that sheet, even if VBA subsequently reports a partial failure.
    Friend Sub StartChatVba(sheet As Microsoft.Office.Interop.Excel.Worksheet)
        If _undoingChat Then Throw New System.InvalidOperationException("Wait for Undo to finish.")
        RequireSingleChatSheet(sheet)
        Dim removed = _chatSteps.RemoveAll(Function(item) SameExcelObject(item.Sheet, sheet))
        Dim name = sheet.Name
        removed += undoStates.RemoveAll(Function(item) If(item.ChatSheet IsNot Nothing,
            SameExcelObject(item.ChatSheet, sheet), System.String.Equals(item.WorksheetName, name, System.StringComparison.OrdinalIgnoreCase)))
        If removed > 0 Then UpdateChatUndo()
    End Sub

    Friend Sub SaveChatStep(batch As ChatUndoStep)
        If batch.Actions.Count = 0 Then Return
        undoStates.Clear()
        _chatSteps.Add(batch)
        UpdateChatUndo()
    End Sub

    Private Sub UpdateChatUndo()
        Dim refresh = Globals.Ribbons.Ribbon1.UpdateUndoButton()
        If chatForm IsNot Nothing AndAlso Not chatForm.IsDisposed Then chatForm.RefreshExcelIdentity()
    End Sub

    Friend Sub UndoChatEdit()
        If _undoingChat Then Return
        _undoingChat = True
        Try
            If undoStates.Count > 0 Then Throw New System.InvalidOperationException("Undo the more recent Red Ink command first.")
            Dim active = TryCast(Application.ActiveSheet, Microsoft.Office.Interop.Excel.Worksheet)
            Dim index As System.Int32 = _chatSteps.FindLastIndex(Function(item) item.Sheet Is active)
            If index < 0 Then Throw New System.InvalidOperationException("Return to the worksheet with the chat edit.")
            RequireSingleChatSheet(active)
            Dim batch = _chatSteps(index)
            Dim protection As LiftlockInfo = Nothing
            Dim protectedSheet As System.Boolean = active.ProtectContents
            If protectedSheet Then protection = TryLiftProtection(active)
            Try
                If active.ProtectContents Then Throw New System.InvalidOperationException("The original worksheet is protected.")
                batch.Revert()
                _chatSteps.RemoveAt(index)
            Finally
                If protectedSheet Then ReprotectWorksheet(active, protection, True)
            End Try
        Catch ex As System.Exception
            System.Diagnostics.Debug.WriteLine("Excel chat undo: " & ex.ToString())
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Excel chat undo stopped. " & ex.Message & " Review the sheet before retrying. Earlier parts of this edit may already have been restored.")
        Finally
            _undoingChat = False
            UpdateChatUndo()
        End Try
    End Sub

    Private Sub ChatUndoClosing(book As Microsoft.Office.Interop.Excel.Workbook, ByRef cancel As System.Boolean) Handles Application.WorkbookBeforeClose
        If cancel OrElse Not HasChatUndo Then Return
        Try
            If _chatSteps.RemoveAll(Function(item) item.Sheet.Parent Is book) > 0 Then UpdateChatUndo()
        Catch ex As System.Exception
            System.Diagnostics.Debug.WriteLine("Excel chat undo cleanup: " & ex.Message)
        End Try
    End Sub
End Class
