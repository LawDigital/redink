' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: WordCommentSelectionTracker.vb
' Purpose:
'   Capture the target of an explicit Word comment command before its dialogs open.
' Architecture:
'   Uses the Word object model on the Office STA. Each invocation owns its selection,
'   document and window. Ordinary Word activity does not invoke this code.
' =============================================================================

Option Explicit On
Option Strict On

Partial Public Class ThisAddIn
    Private NotInheritable Class CommentCommandTarget
        Friend Document As Microsoft.Office.Interop.Word.Document
        Friend WindowHandle As System.Int32
        Friend Origin As Microsoft.Office.Interop.Word.Range
        Friend SelectedComment As Microsoft.Office.Interop.Word.Comment
        Friend SelectedCommentText As Microsoft.Office.Interop.Word.Range
        Friend InComment As System.Boolean
    End Class

    Private Function CaptureCommentCommandTarget() As CommentCommandTarget
        Dim window As Microsoft.Office.Interop.Word.Window = GetActiveWordDocumentWindow(Me.Application)
        If window Is Nothing Then Throw New WordCommandNoticeException("Open the document and select its comment first.")
        Dim selection As Microsoft.Office.Interop.Word.Selection = window.Selection
        Dim target As New CommentCommandTarget With {
            .Document = window.Document,
            .WindowHandle = window.Hwnd,
            .Origin = selection.Range.Duplicate
        }
        If Not IsSameCommentDocument(target.Document, target.Origin.Document) Then
            Throw New WordCommandNoticeException("The active document changed. Select the comment again and retry.")
        End If
        TryResolveSelectedComment(selection, target.Origin, target.SelectedComment, target.SelectedCommentText, target.InComment)
        Return target
    End Function

    Private Sub ValidateCommentCommandWindow(target As CommentCommandTarget)
        Dim window As Microsoft.Office.Interop.Word.Window = GetActiveWordDocumentWindow(Me.Application)
        If window Is Nothing OrElse window.Hwnd <> target.WindowHandle OrElse
           Not IsSameCommentDocument(target.Document, window.Document) Then
            Throw New WordCommandNoticeException("The active document window changed. Select the comment again and retry.")
        End If
    End Sub

    Private Shared Function NormalizeCommentPreview(value As System.String) As System.String
        If System.String.IsNullOrEmpty(value) Then Return System.String.Empty
        ' Layout whitespace and Word's terminal reference/cell markers are not
        ' identity. Never case-fold, substring-match, or shorten comment content.
        Dim first As System.Int32 = 0
        Dim last As System.Int32 = value.Length - 1
        While first <= last AndAlso IsBoundaryCharacter(value(first))
            first += 1
        End While
        While last >= first AndAlso IsBoundaryCharacter(value(last))
            last -= 1
        End While
        If last < first Then Return System.String.Empty
        Return System.Text.RegularExpressions.Regex.Replace(value.Substring(first, last - first + 1), "\s+", " ").Trim()
    End Function

    Private Shared Function IsBoundaryCharacter(value As System.Char) As System.Boolean
        Dim code As System.Int32 = System.Convert.ToInt32(value)
        Return System.Char.IsWhiteSpace(value) OrElse code = 0 OrElse code = 5 OrElse code = 7
    End Function

End Class
