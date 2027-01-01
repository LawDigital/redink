' Part of "Red Ink for Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' File: OutlookMailTracking.vb
' Purpose: Review the exact proposed change before writing to Outlook.
' Architecture: Reuse the existing correction dialog on the Office UI thread.
' No separate Word process or polling. Revalidate the pinned editor after review.
Option Strict On
Option Infer On

Partial Friend NotInheritable Class WordAutoPane
    Friend Shared Function MailDifferences(original As System.String, current As System.String) As System.Collections.Generic.List(Of (Offset As System.Int32, OldText As System.String, NewText As System.String))
        Dim start As System.Int32 = 0
        Dim suffix As System.Int32 = 0
        Dim max As System.Int32 = System.Math.Min(original.Length, current.Length)
        For i As System.Int32 = 0 To max - 1
            If original(i) <> current(i) Then Exit For
            If original(i) = Microsoft.VisualBasic.ChrW(13) Then start = i + 1
        Next
        For i As System.Int32 = 1 To max - start
            If original(original.Length - i) <> current(current.Length - i) Then Exit For
            If original(original.Length - i) = Microsoft.VisualBasic.ChrW(13) Then suffix = i
        Next
        Dim changes = ReviewChanges(original.Substring(start, original.Length - start - suffix),
                                    current.Substring(start, current.Length - start - suffix))
        If start > 0 Then
            For i As System.Int32 = 0 To changes.Count - 1
                Dim local = changes(i)
                changes(i) = (local.Offset + start, local.OldText, local.NewText)
            Next
        End If
        ' Refuse a partial or incorrectly indexed diff before showing the proposal.
        Dim reconstructed As New System.Text.StringBuilder(original)
        For i As System.Int32 = changes.Count - 1 To 0 Step -1
            Dim change = changes(i)
            If Not System.String.Equals(reconstructed.ToString(change.Offset, change.OldText.Length), change.OldText, System.StringComparison.Ordinal) Then Throw New System.IO.InvalidDataException()
            reconstructed.Remove(change.Offset, change.OldText.Length).Insert(change.Offset, change.NewText)
        Next
        If Not System.String.Equals(reconstructed.ToString(), current, System.StringComparison.Ordinal) Then Throw New System.IO.InvalidDataException()
        Return changes
    End Function
End Class

Partial Friend NotInheritable Class OutlookMailChat
    Private _mailReviewer As ReviewChangesDialog

    Private Function ReviewMailChange(plan As MailChatPlan, target As WordAutoPane.ReplyTarget, selected As System.String,
                                      token As System.Threading.CancellationToken) As System.Boolean
        token.ThrowIfCancellationRequested()
        Dim original As System.String = ""
        Dim suggested = plan.Text
        If plan.Layout IsNot Nothing Then
            original = plan.Layout.Original
        Else
            Select Case plan.Kind
                Case "new", "reply", "forward", "insert"
                    ' Insertions over selected text have already been bound as selection.
                Case "selection"
                    original = selected.TrimEnd(Microsoft.VisualBasic.ChrW(13))
                    If original.Length = 0 Then Throw New System.InvalidOperationException()
                Case "rewrite"
                    original = (target.Before & target.After).TrimEnd(Microsoft.VisualBasic.ChrW(13))
                Case "replace"
                    If plan.Quote <> "" Then
                        If MailChatPlan.UniqueOffset(target.Before & target.After, plan.Quote) < 0 Then Throw New System.InvalidOperationException()
                        original = plan.Quote
                    Else
                        original = selected.TrimEnd(Microsoft.VisualBasic.ChrW(13))
                    End If
                    If original.Length = 0 Then Throw New System.InvalidOperationException()
                Case "subject"
                    original = target.Subject
                    suggested = plan.Subject
                Case Else
                    Throw New System.IO.InvalidDataException()
            End Select
            If System.String.Equals(original, suggested, System.StringComparison.Ordinal) Then
                Entry("assistant", plan.AssistantText(selected))
                Return False
            End If
        End If
        Dim reviewed As System.String
        Try
            Using scope = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(Me)
                Using dialog As New ReviewChangesDialog(original, suggested, plan)
                    _mailReviewer = dialog
                    Dim owner = Global.SharedLibrary.SharedLibrary.SharedMethods.ResolveSameThreadDialogOwner()
                    token.ThrowIfCancellationRequested()
                    Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("OUTLOOK_CHAT_REVIEW", "turn=" & _turnId & " action=" & plan.Kind & " phase=open")
                    Dim result As System.Windows.Forms.DialogResult = If(owner Is Nothing, dialog.ShowDialog(), dialog.ShowDialog(owner))
                    Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("OUTLOOK_CHAT_REVIEW", "turn=" & _turnId & " result=" & result.ToString())
                    If result <> System.Windows.Forms.DialogResult.OK Then Return False
                    reviewed = If(dialog.ReviewedText, "").Replace(Microsoft.VisualBasic.vbCrLf, Microsoft.VisualBasic.vbCr).
                        Replace(Microsoft.VisualBasic.vbLf, Microsoft.VisualBasic.vbCr)
                End Using
            End Using
        Catch ex As System.OperationCanceledException
            Throw
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("OUTLOOK_CHAT_REVIEW", ex.GetType().Name & " " & ex.HResult.ToString("X8"))
            If Not _closing Then Entry("error", "Outlook could not show the review. No changes were applied.")
            Return False
        Finally
            _mailReviewer = Nothing
        End Try
        token.ThrowIfCancellationRequested()
        If plan.Layout IsNot Nothing AndAlso plan.Layout.OnlyFormatting Then
            Return System.String.Equals(reviewed, original, System.StringComparison.Ordinal)
        End If
        If System.String.Equals(reviewed, original, System.StringComparison.Ordinal) Then Return False
        If System.String.IsNullOrWhiteSpace(reviewed) Then
            Entry("error", "No reviewed text remains. The draft is unchanged.")
            Return False
        End If
        If plan.Kind = "subject" Then
            If reviewed.Length > 255 OrElse reviewed.Contains(Microsoft.VisualBasic.vbCr) Then
                Entry("error", "The reviewed subject must fit on one line of up to 255 characters.")
                Return False
            End If
            plan.Subject = reviewed
        Else
            If plan.Layout IsNot Nothing Then plan.Layout.Resolve(reviewed)
            plan.Text = reviewed
        End If
        Return True
    End Function
End Class
