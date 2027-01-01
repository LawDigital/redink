' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.ChatComments.vb
' Purpose: Apply and verify changes to cell comments and replies.
' Architecture: Validate the target and retain inverse actions before publishing highlights.
' =============================================================================

Option Strict On
Option Explicit On
Option Infer On

Partial Public Class ThisAddIn
    ' Office 15 has no threaded comment interfaces. Bind just these members at
    ' runtime. A legacy note also occurs in CommentsThreaded on newer Excel.
    Friend NotInheritable Class CommentView
        Friend ReadOnly Cell As Microsoft.Office.Interop.Excel.Range
        Friend ReadOnly Address As System.String
        Friend ReadOnly Row, Column As System.Int32
        Friend ReadOnly Legacy As System.Boolean
        Friend ReadOnly Parts As New System.Collections.Generic.List(Of Message)()

        Friend NotInheritable Class Message
            Friend ReadOnly Instance As System.Object
            Friend ReadOnly Body, Author As System.String

            Friend Sub New(item As System.Object)
                Instance = item
                Body = TextOf(item)
                Dim person = OptionalMember(item, "Author")
                Author = If(TypeOf person Is System.String, CStr(person), If(person Is Nothing, "", CStr(OptionalMember(person, "Name"))))
            End Sub
        End Class

        Friend Shared Function OptionalMember(instance As System.Object, key As System.String) As System.Object
            Try
                Return Microsoft.VisualBasic.Interaction.CallByName(instance, key, Microsoft.VisualBasic.CallType.Get)
            Catch ex As System.Exception When TypeOf ex Is System.MissingMemberException OrElse ex.HResult = &H80020003 OrElse ex.HResult = &H80020006
                Return Nothing
            End Try
        End Function

        Friend Shared Function Count(items As System.Object) As System.Int32
            Return CInt(Microsoft.VisualBasic.Interaction.CallByName(items, "Count", Microsoft.VisualBasic.CallType.Get))
        End Function

        Friend Shared Function ItemAt(items As System.Object, index As System.Int32) As System.Object
            Try
                Return Microsoft.VisualBasic.Interaction.CallByName(items, "Item", Microsoft.VisualBasic.CallType.Get, index)
            Catch ex As System.Exception When TypeOf ex Is System.MissingMemberException OrElse ex.HResult = &H80020003
                Return Microsoft.VisualBasic.Interaction.CallByName(items, "Item", Microsoft.VisualBasic.CallType.Method, index)
            End Try
        End Function

        Friend Shared Sub VisitCells(sheet As Microsoft.Office.Interop.Excel.Worksheet, visit As System.Action(Of Microsoft.Office.Interop.Excel.Range))
            For Each note As Microsoft.Office.Interop.Excel.Comment In sheet.Comments
                visit(DirectCast(note.Parent, Microsoft.Office.Interop.Excel.Range))
            Next
            Dim threads = OptionalMember(sheet, "CommentsThreaded")
            If threads Is Nothing Then Return
            For i As System.Int32 = 1 To Count(threads)
                Dim item = ItemAt(threads, i)
                Dim parent = Microsoft.VisualBasic.Interaction.CallByName(item, "Parent", Microsoft.VisualBasic.CallType.Get)
                visit(DirectCast(parent, Microsoft.Office.Interop.Excel.Range))
            Next
        End Sub

        ' CountA does not see a thread on an otherwise empty cell. Also check
        ' before undoing a separation, when a user may have added a comment.
        Friend Shared Sub CheckMerge(area As Microsoft.Office.Interop.Excel.Range)
            Dim top = area.Row
            Dim left = area.Column
            Dim bottom = top + area.Rows.Count
            Dim right = left + area.Columns.Count
            VisitCells(area.Worksheet,
                Sub(cell As Microsoft.Office.Interop.Excel.Range)
                    Dim row = cell.Row
                    Dim column = cell.Column
                    If row >= top AndAlso row < bottom AndAlso column >= left AndAlso column < right AndAlso
                        (row <> top OrElse column <> left) Then
                        Throw New System.InvalidOperationException("Merging would hide or discard a comment at " & cell.Address(False, False) & ". It was preserved.")
                    End If
                End Sub)
        End Sub

        Friend Shared Function TextOf(item As System.Object) As System.String
            Return CStr(Microsoft.VisualBasic.Interaction.CallByName(item, "Text", Microsoft.VisualBasic.CallType.Method))
        End Function

        Private Sub New(at As Microsoft.Office.Interop.Excel.Range, root As System.Object, isNote As System.Boolean)
            Cell = at
            Row = at.Row
            Column = at.Column
            Address = at.Address(False, False)
            Legacy = isNote
            Parts.Add(New Message(root))
            If Legacy Then Return
            Dim replies = Microsoft.VisualBasic.Interaction.CallByName(root, "Replies", Microsoft.VisualBasic.CallType.Get)
            For i As System.Int32 = 1 To Count(replies)
                Parts.Add(New Message(ItemAt(replies, i)))
            Next
        End Sub

        Friend Shared Function Read(cell As Microsoft.Office.Interop.Excel.Range) As CommentView
            Dim note As System.Object = cell.Comment
            If note IsNot Nothing Then Return New CommentView(cell, note, True)
            Dim root = OptionalMember(cell, "CommentThreaded")
            Return If(root Is Nothing, Nothing, New CommentView(cell, root, False))
        End Function

        Friend Function Describe() As System.String
            Dim result As New System.Text.StringBuilder()
            For i As System.Int32 = 0 To Parts.Count - 1
                Dim part = Parts(i)
                result.AppendLine(Global.Newtonsoft.Json.JsonConvert.SerializeObject(New With {
                    .cell = Address, .target = If(i > 0, "reply", If(Legacy, "note", "thread")), .reply = If(i = 0, Nothing, CObj(i)),
                    .author = part.Author, .text = part.Body}))
            Next
            Return result.ToString().TrimEnd()
        End Function

        Friend Function Matches(other As CommentView) As System.Boolean
            If other Is Nothing OrElse other.Legacy <> Legacy OrElse other.Address <> Address OrElse other.Parts.Count <> Parts.Count Then Return False
            For i As System.Int32 = 0 To Parts.Count - 1
                Dim a = Parts(i)
                Dim b = other.Parts(i)
                If Not SameExcelObject(a.Instance, b.Instance) OrElse a.Body <> b.Body OrElse a.Author <> b.Author Then Return False
            Next
            Return True
        End Function
    End Class

    Partial Friend NotInheritable Class ChatActions
        Private NotInheritable Class CommentChange
            Private ReadOnly _start As CommentView
            Private ReadOnly _changes As New System.Collections.Generic.List(Of ObjectEdit)()
            Private _expected As CommentView

            Friend Sub New(view As CommentView)
                _start = view
                _expected = view
            End Sub

            Friend ReadOnly Property Deletes As System.Boolean
                Get
                    Return _changes.Any(Function(e) e.Operation = "delete")
                End Get
            End Property

            Friend Sub Include(edit As ObjectEdit)
                If edit.Part >= _start.Parts.Count OrElse (edit.Required("target") = "note") <> _start.Legacy Then
                    Throw New System.InvalidOperationException("Check the comment type or reply number at " & edit.Address & ".")
                End If
                If _changes.Any(Function(e) e.Part = edit.Part OrElse (e.Part = 0 AndAlso e.Operation = "delete")) OrElse
                    (_changes.Count > 0 AndAlso edit.Part = 0 AndAlso edit.Operation = "delete") Then
                    Throw New System.InvalidOperationException("Conflicting comment changes at " & edit.Address & ".")
                End If
                _changes.Add(edit)
            End Sub

            Friend Sub Verify()
                Dim cell = _start.Cell
                Dim actual = CommentView.Read(cell)
                If cell.Address(False, False) <> _start.Address OrElse If(_expected Is Nothing, actual IsNot Nothing, Not _expected.Matches(actual)) Then
                    Throw New System.InvalidOperationException("The comment or its replies at " & _start.Address & " changed. Refresh the request.")
                End If
            End Sub

            Friend Sub Confirm()
                Verify()
                If _start.Parts.Count <= 1 OrElse Not _changes.Any(Function(e) e.Part = 0 AndAlso e.Operation = "delete") Then Return
                Dim cell = _start.Cell
                Dim book = DirectCast(cell.Worksheet.Parent, Microsoft.Office.Interop.Excel.Workbook)
                Dim question = "Delete the entire comment at " & book.Name & " / " & cell.Worksheet.Name & "!" & _start.Address &
                    " including " & If(_start.Parts.Count = 2, "its reply", "all " & (_start.Parts.Count - 1).ToString(Invariant) & " replies") & "?" & System.Environment.NewLine &
                    "Undo can recreate the text under the current account. Original authors and timestamps cannot be restored."
                If Global.SharedLibrary.SharedLibrary.SharedMethods.IsHeadlessExecution OrElse
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomYesNoBox(question, "Cancel changes", "Delete entire thread", "Red Ink — Excel") <> 2 Then
                    Throw New System.OperationCanceledException("Thread deletion was not approved. No changes were made.")
                End If
                Verify()
            End Sub

            Private Shared Sub Replace(item As System.Object, value As System.String)
                Microsoft.VisualBasic.Interaction.CallByName(item, "Text", Microsoft.VisualBasic.CallType.Method, value)
            End Sub

            Private Shared Function AddReply(root As System.Object, value As System.String) As System.Object
                Return Microsoft.VisualBasic.Interaction.CallByName(root, "AddReply", Microsoft.VisualBasic.CallType.Method, value)
            End Function

            Private Shared Function SameText(a As System.String, b As System.String) As System.Boolean
                Return a.Replace(Microsoft.VisualBasic.vbCrLf, Microsoft.VisualBasic.vbLf) = b.Replace(Microsoft.VisualBasic.vbCrLf, Microsoft.VisualBasic.vbLf)
            End Function

            Private Sub UndoText(item As CommentView.Message)
                Verify()
                Replace(item.Instance, item.Body)
                If Not SameText(CommentView.TextOf(item.Instance), item.Body) Then Throw New System.InvalidOperationException("Excel did not restore the comment text.")
                _expected = CommentView.Read(_start.Cell)
            End Sub

            Private Sub RestoreReply(item As CommentView.Message)
                Verify()
                Dim restored = AddReply(_start.Parts(0).Instance, item.Body)
                _expected = CommentView.Read(_start.Cell)
                If restored Is Nothing OrElse Not SameText(CommentView.TextOf(restored), item.Body) Then Throw New System.InvalidOperationException("Excel did not restore the reply.")
            End Sub

            Private Sub RestoreRoot()
                Verify()
                Dim root As System.Object
                If _start.Legacy Then
                    root = _start.Cell.AddComment(_start.Parts(0).Body)
                Else
                    root = Microsoft.VisualBasic.Interaction.CallByName(_start.Cell, "AddCommentThreaded", Microsoft.VisualBasic.CallType.Method, _start.Parts(0).Body)
                End If
                _expected = CommentView.Read(_start.Cell)
                If root Is Nothing OrElse _expected Is Nothing OrElse _expected.Legacy <> _start.Legacy OrElse
                    Not SameText(_expected.Parts(0).Body, _start.Parts(0).Body) Then Throw New System.InvalidOperationException("Excel did not restore the main comment.")
            End Sub

            Private Sub RestoreNext(index As System.Int32)
                Verify()
                If _expected Is Nothing OrElse _expected.Parts.Count <> index Then Throw New System.InvalidOperationException("The restored thread changed.")
                Dim reply = AddReply(_expected.Parts(0).Instance, _start.Parts(index).Body)
                _expected = CommentView.Read(_start.Cell)
                If reply Is Nothing OrElse _expected.Parts.Count <> index + 1 OrElse Not SameText(_expected.Parts(index).Body, _start.Parts(index).Body) Then
                    Throw New System.InvalidOperationException("Excel did not restore a reply.")
                End If
            End Sub

            Private Sub ApplyOne(edit As ObjectEdit, batch As ChatUndoStep)
                Verify()
                Dim item = _start.Parts(edit.Part)
                Dim prior = _expected
                If edit.Operation = "update" Then
                    Dim value = edit.Required("text")
                    If SameText(item.Body, value) Then Return
                    Try
                        Replace(item.Instance, value)
                    Finally
                        Dim text = CommentView.TextOf(item.Instance)
                        If text <> item.Body Then
                            batch.Actions.Push(Sub() UndoText(item))
                            _expected = CommentView.Read(_start.Cell)
                        End If
                    End Try
                    If _expected Is Nothing OrElse Not SameText(_expected.Parts(edit.Part).Body, value) Then Throw New System.InvalidOperationException("Excel did not confirm the new comment text.")
                Else
                    Microsoft.VisualBasic.Interaction.CallByName(item.Instance, "Delete", Microsoft.VisualBasic.CallType.Method)
                    Dim after = CommentView.Read(_start.Cell)
                    If edit.Part = 0 Then
                        If after IsNot Nothing Then Throw New System.InvalidOperationException("Excel did not confirm deletion of the comment.")
                        _expected = Nothing
                        For i As System.Int32 = _start.Parts.Count - 1 To 1 Step -1
                            Dim position = i
                            batch.Actions.Push(Sub() RestoreNext(position))
                        Next
                        batch.Actions.Push(AddressOf RestoreRoot)
                    Else
                        If after Is Nothing OrElse prior.Parts.Count <> after.Parts.Count + 1 OrElse
                            Not SameExcelObject(after.Parts(0).Instance, prior.Parts(0).Instance) OrElse
                            after.Parts.Any(Function(p) SameExcelObject(p.Instance, item.Instance)) Then
                            Throw New System.InvalidOperationException("Excel did not confirm deletion of the selected reply.")
                        End If
                        _expected = after
                        batch.Actions.Push(Sub() RestoreReply(item))
                    End If
                End If
                batch.Glow?.AddCell(_start.Cell)
            End Sub

            Friend Sub Apply(batch As ChatUndoStep)
                ' Bind by the original COM object. Deleting a reply renumbers the collection.
                Try
                    For Each edit In _changes.OrderBy(Function(e) e.Operation = "delete").ThenByDescending(Function(e) e.Part)
                        ApplyOne(edit, batch)
                    Next
                Catch ex As System.Exception
                    Throw New System.InvalidOperationException("Excel could not change the comment at " & _start.Address & ". " & ex.Message, ex)
                End Try
            End Sub
        End Class
    End Class
End Class
