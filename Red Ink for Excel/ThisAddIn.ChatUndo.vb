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
