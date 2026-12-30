' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.WordDocHost.vb
' Purpose: Services for agents to interact with Word documents: list, read, search, 
'       insert, format, comment.
'
'
' Architecture:
'   - Surface: ThisAddIn (host partial/UI).
'   - Entry points/helpers: HasActiveDocument, ListOpenDocuments, GetActiveDocument.
' =============================================================================

Option Strict Off
Option Explicit On

Imports System.Diagnostics
Imports System.Text
Imports System.Text.RegularExpressions
Imports Newtonsoft.Json
Imports SharedLibrary
Imports SharedLibrary.Agents
Imports Word = Microsoft.Office.Interop.Word

Partial Public Class ThisAddIn
    Implements SharedLibrary.Agents.IWordDocumentHost

    Public Function HasActiveDocument() As Boolean Implements IWordDocumentHost.HasActiveDocument
        Try
            Return Globals.ThisAddIn.Application IsNot Nothing AndAlso
                   Globals.ThisAddIn.Application.Documents IsNot Nothing AndAlso
                   Globals.ThisAddIn.Application.Documents.Count > 0
        Catch
            Return False
        End Try
    End Function

    Public Function ListOpenDocuments() As List(Of OpenDocInfo) Implements IWordDocumentHost.ListOpenDocuments
        Dim list As New List(Of OpenDocInfo)
        Try
            Dim app = Globals.ThisAddIn.Application
            Dim active = ResolveLogicalActiveDoc()
            For Each d As Word.Document In app.Documents
                list.Add(New OpenDocInfo With {
                    .Name = d.Name,
                    .Path = TryGetFullName(d),
                    .IsActive = active IsNot Nothing AndAlso d Is active,
                    .IsReadOnly = d.ReadOnly,
                    .IsSaved = d.Saved
                })
            Next
        Catch
        End Try
        Return list
    End Function

    Public Function GetActiveDocument() As OpenDocInfo Implements IWordDocumentHost.GetActiveDocument
        Dim app = Globals.ThisAddIn.Application
        Dim d = ResolveLogicalActiveDoc()
        If d Is Nothing Then Return Nothing
        Return New OpenDocInfo With {
            .Name = d.Name, .Path = TryGetFullName(d), .IsActive = True,
            .IsReadOnly = d.ReadOnly, .IsSaved = d.Saved
        }
    End Function

    Public Function ExtractText(target As String, maxChars As Integer) As String Implements IWordDocumentHost.ExtractText
        Dim d = ResolveDoc(target)
        If d Is Nothing Then Return ""
        Dim text As System.String = GetChatVisibleText(d.Content)
        If maxChars > 0 AndAlso text.Length > maxChars Then text = text.Substring(0, maxChars)
        Return text
    End Function

    Public Function SearchJson(target As String, query As String, useRegex As Boolean,
                                ignoreCase As Boolean, maxHits As Integer) As String _
                                Implements IWordDocumentHost.SearchJson
        Dim d = ResolveDoc(target)
        If d Is Nothing Then Return Err_("not_found", "Document not found.")
        If maxHits < 1 Then maxHits = 50
        If maxHits > 500 Then maxHits = 500
        Dim text As System.String = GetChatVisibleText(d.Content)
        Dim hits As New List(Of Object)
        If useRegex Then
            Dim opt As RegexOptions = RegexOptions.CultureInvariant
            If ignoreCase Then opt = opt Or RegexOptions.IgnoreCase
            Dim rx As New Regex(query, opt, TimeSpan.FromSeconds(2))
            For Each m As Match In rx.Matches(text)
                If hits.Count >= maxHits Then Exit For
                hits.Add(BuildHit(text, m.Index, m.Length, m.Value))
            Next
        Else
            Dim cmp = If(ignoreCase, StringComparison.OrdinalIgnoreCase, StringComparison.Ordinal)
            Dim idx = 0
            While idx < text.Length
                Dim f = text.IndexOf(query, idx, cmp)
                If f < 0 Then Exit While
                hits.Add(BuildHit(text, f, query.Length, text.Substring(f, query.Length)))
                If hits.Count >= maxHits Then Exit While
                idx = f + System.Math.Max(1, query.Length)
            End While
        End If
        Return JsonConvert.SerializeObject(New With {Key .target = d.Name, Key .total = hits.Count, Key .hits = hits})
    End Function

    Public Function ListComments(target As String) As List(Of WordDocComment) Implements IWordDocumentHost.ListComments
        Dim out As New List(Of WordDocComment)
        Dim d = ResolveDoc(target)
        If d Is Nothing Then Return out
        For Each c As Word.Comment In d.Comments
            Dim anchor As System.String = GetChatVisibleText(c.Scope)
            out.Add(New WordDocComment With {
                .Id = c.Index.ToString(),
                .Author = c.Author,
                .Initials = c.Initial,
                .Date_ = SafeDate(c.Date),
                .Text = GetChatVisibleText(c.Range),
                .AnchorText = anchor
            })
        Next
        Return out
    End Function

    Public Function InsertTextJson(target As String, text As String, location As String,
                                    trackChanges As Boolean) As String _
                                    Implements IWordDocumentHost.InsertTextJson
        Dim d = ResolveDoc(target)
        If d Is Nothing Then Return Err_("not_found", "Document not found.")
        If WordSearchHelper.ContainsChatObjectMark(text) Then Return Err_("protected_object", "An inline object cannot be inserted as text.")
        Dim rng As Word.Range
        Select Case If(location, "").Trim().ToLowerInvariant()
            Case "start"
                rng = d.Range(0, 0)
            Case "cursor"
                rng = ResolvePinnedCursorRange(d)
                If rng Is Nothing Then
                    Return Err_("no_cursor", "The original main-text cursor is unavailable. Ask the user to select the position again.")
                End If
            Case "", "end"
                rng = d.Content
                rng.Collapse(Microsoft.Office.Interop.Word.WdCollapseDirection.wdCollapseEnd)
            Case Else
                Return Err_("invalid_location", "Choose start, end or cursor.")
        End Select
        Dim prevTrack As Boolean = d.TrackRevisions
        Try
            d.TrackRevisions = trackChanges
            rng.InsertAfter(text)
        Finally
            d.TrackRevisions = prevTrack
        End Try
        Return JsonConvert.SerializeObject(New With {Key .target = d.Name, Key .inserted = text.Length, Key .tracked = trackChanges})
    End Function

    Public Function ReplaceJson(target As String, find As String, replacement As String,
                                  onlyFirst As Boolean, trackChanges As Boolean, matchScope As String) As String _
                                  Implements IWordDocumentHost.ReplaceJson
        If Not onlyFirst Then Return Err_("unsupported_scope", "This tool supports one match per call. No text was changed.")
        Dim d = ResolveDoc(target)
        If d Is Nothing Then Return Err_("not_found", "Document not found.")
        If String.IsNullOrEmpty(find) Then Return Err_("missing_find", "find is required.")
        Dim rng = LocateRange(d, find, matchScope)
        If rng Is Nothing Then Return Err_("no_match", "No match for 'find'.")
        Dim reason As System.String = System.String.Empty
        If Not ApplyEdit(d, rng, replacement, trackChanges, reason) Then
            Return Err_("apply_failed", If(reason.Length > 0, reason, "Could not apply the replacement."))
        End If
        Return JsonConvert.SerializeObject(New With {Key .target = d.Name, Key .replaced = True, Key .tracked = trackChanges})
    End Function

    Public Function DeleteJson(target As String, find As String,
                                 trackChanges As Boolean, matchScope As String) As String _
                                 Implements IWordDocumentHost.DeleteJson
        Dim d = ResolveDoc(target)
        If d Is Nothing Then Return Err_("not_found", "Document not found.")
        If String.IsNullOrEmpty(find) Then Return Err_("missing_find", "find is required.")
        Dim rng = LocateRange(d, find, matchScope)
        If rng Is Nothing Then Return Err_("no_match", "No match for 'find'.")
        Dim reason As System.String = System.String.Empty
        If Not ApplyEdit(d, rng, "", trackChanges, reason) Then
            Return Err_("apply_failed", If(reason.Length > 0, reason, "Could not apply the deletion."))
        End If
        Return JsonConvert.SerializeObject(New With {Key .target = d.Name, Key .deleted = True, Key .tracked = trackChanges})
    End Function

    Public Function AddCommentJson(target As String, find As String, text As String,
                                     author As String, initials As String) As String _
                                     Implements IWordDocumentHost.AddCommentJson
        Dim d = ResolveDoc(target)
        If d Is Nothing Then Return Err_("not_found", "Document not found.")
        If String.IsNullOrEmpty(find) Then Return Err_("missing_find", "find is required.")
        Dim rng = LocateRange(d, find, "")
        If rng IsNot Nothing Then
            Dim cmt = d.Comments.Add(rng, text)
            If Not String.IsNullOrEmpty(author) Then cmt.Author = author
            If Not String.IsNullOrEmpty(initials) Then cmt.Initial = initials
            Return JsonConvert.SerializeObject(New With {Key .target = d.Name, Key .comment_id = cmt.Index})
        End If
        Return Err_("no_match", "No match for 'find'.")
    End Function

    Public Function FormatJson(target As String, find As String, styleId As String,
                                 bold As Boolean?, italic As Boolean?, underline As Boolean?,
                                 sizePt As Integer, color As String, align As String) As String _
                                 Implements IWordDocumentHost.FormatJson
        Dim d = ResolveDoc(target)
        If d Is Nothing Then Return Err_("not_found", "Document not found.")
        If String.IsNullOrEmpty(find) Then Return Err_("missing_find", "find is required.")
        Dim rng = LocateRange(d, find, "")
        If rng Is Nothing Then
            Return Err_("no_match", "No match for 'find'.")
        End If
        Dim styleObj As System.Object = Nothing
        If Not System.String.IsNullOrWhiteSpace(styleId) Then
            Try
                styleObj = d.Styles(styleId)
            Catch ex As System.Exception
                Return Err_("invalid_style", "Word could not resolve the requested style. " & ex.Message)
            End Try
            If styleObj Is Nothing Then Return Err_("invalid_style", "Word did not find the requested style.")
        End If
        Dim paint As System.Nullable(Of Microsoft.Office.Interop.Word.WdColor)
        If Not System.String.IsNullOrWhiteSpace(color) Then
            Dim code As System.String = color.Trim()
            If code.StartsWith("#", System.StringComparison.Ordinal) Then code = code.Substring(1)
            If code.StartsWith("0x", System.StringComparison.OrdinalIgnoreCase) Then code = code.Substring(2)
            Dim number As System.Int32
            If code.Length <> 6 OrElse Not System.Int32.TryParse(code, System.Globalization.NumberStyles.AllowHexSpecifier,
                System.Globalization.CultureInfo.InvariantCulture, number) Then Return Err_("invalid_color", "Use a six-digit RGB color such as #336699.")
            paint = CType(((number And &HFF) << 16) Or (number And &HFF00) Or ((number >> 16) And &HFF), Microsoft.Office.Interop.Word.WdColor)
        End If
        Dim position As System.Nullable(Of Microsoft.Office.Interop.Word.WdParagraphAlignment)
        Select Case If(align, "").Trim().ToLowerInvariant()
            Case ""
            Case "left" : position = Microsoft.Office.Interop.Word.WdParagraphAlignment.wdAlignParagraphLeft
            Case "center" : position = Microsoft.Office.Interop.Word.WdParagraphAlignment.wdAlignParagraphCenter
            Case "right" : position = Microsoft.Office.Interop.Word.WdParagraphAlignment.wdAlignParagraphRight
            Case "justify" : position = Microsoft.Office.Interop.Word.WdParagraphAlignment.wdAlignParagraphJustify
            Case Else : Return Err_("invalid_alignment", "Choose left, center, right or justify.")
        End Select
        If sizePt < 0 Then Return Err_("invalid_size", "Use a positive font size.")
        Dim applied As New System.Collections.Generic.List(Of System.String)()
        Try
            If styleObj IsNot Nothing Then
                rng.Style = styleObj
                applied.Add("style")
            End If
            If bold.HasValue Then
                rng.Font.Bold = If(bold.Value, -1, 0)
                applied.Add("bold")
            End If
            If italic.HasValue Then
                rng.Font.Italic = If(italic.Value, -1, 0)
                applied.Add("italic")
            End If
            If underline.HasValue Then
                rng.Font.Underline = If(underline.Value, Microsoft.Office.Interop.Word.WdUnderline.wdUnderlineSingle, Microsoft.Office.Interop.Word.WdUnderline.wdUnderlineNone)
                applied.Add("underline")
            End If
            If sizePt > 0 Then
                rng.Font.Size = sizePt
                applied.Add("size")
            End If
            If paint.HasValue Then
                rng.Font.Color = paint.Value
                applied.Add("color")
            End If
            If position.HasValue Then
                rng.ParagraphFormat.Alignment = position.Value
                applied.Add("align")
            End If
        Catch ex As System.Exception
            Dim done As System.String = If(applied.Count = 0, "", " Completed attributes: " & System.String.Join(", ", applied) & ".")
            Return Err_("format_failed", "Check the matched range before retrying." & done & " " & ex.Message)
        End Try
        If applied.Count = 0 Then Return Err_("missing_format", "Specify at least one formatting attribute.")
        Return JsonConvert.SerializeObject(New With {Key .target = d.Name, Key .formatted = True})
    End Function

    ' --------------------------------------------------------------- helpers

    ''' <summary>
    ''' Resilient locator shared by replace/delete/comment/format. Uses FindLongTextInChunks
    ''' (WordSearchHelper.FindLongTextAnchoredFast) so matching tolerates superfluous whitespace,
    ''' paragraph marks, fields, footnote/endnote anchors and control characters, and handles anchors
    ''' longer than Word's 255-character Find limit. matchScope optionally expands the located span to
    ''' the enclosing sentence or paragraph.
    ''' </summary>
    Private Function LocateRange(d As Word.Document, find As String, matchScope As String) As Word.Range
        If d Is Nothing OrElse String.IsNullOrEmpty(find) OrElse WordSearchHelper.ContainsChatObjectMark(find) Then Return Nothing

        Dim searchRange As Word.Range = Nothing
        Dim foundRange As Word.Range = Nothing

        Try
            searchRange = d.Content.Duplicate
            Dim snapshot As WordSearchHelper.ChatTextSearch = WordSearchHelper.CreateChatSearch(searchRange)
            If snapshot IsNot Nothing Then
                foundRange = snapshot.FindRange(searchRange, find)
            ElseIf Not WordSearchHelper.FindLongTextAnchoredFastRange(searchRange, find, foundRange) Then
                Return Nothing
            End If
            If foundRange Is Nothing Then Return Nothing

            Dim rng As Word.Range = foundRange.Duplicate
            Select Case If(matchScope, "").Trim().ToLowerInvariant()
                Case "sentence" : Try : rng = rng.Sentences(1) : Catch : End Try
                Case "paragraph" : Try : rng = rng.Paragraphs(1).Range : Catch : End Try
            End Select
            Return rng
        Finally
            If foundRange IsNot Nothing Then
                Try : System.Runtime.InteropServices.Marshal.ReleaseComObject(foundRange) : Catch : End Try
            End If
            If searchRange IsNot Nothing Then
                Try : System.Runtime.InteropServices.Marshal.ReleaseComObject(searchRange) : Catch : End Try
            End If
        End Try
    End Function

    ''' <summary>
    ''' Applies a replacement/deletion (deletion = empty replacement) to a located range. When
    ''' trackChanges is True the edit is routed through the proven surgical engine
    ''' (ApplySurgicalReplacement), which produces tracked revisions while preserving footnotes,
    ''' fields, placeholders and unchanged-run formatting. When False the span is mutated directly
    ''' with tracking temporarily disabled so the edit is silent.
    ''' </summary>
    Private Function ApplyEdit(d As Word.Document, rng As Word.Range,
                               replacement As String, trackChanges As Boolean, ByRef reason As System.String) As Boolean
        If rng Is Nothing Then Return False
        Try
            If WordSearchHelper.ContainsChatObjectMark(replacement) OrElse HasChatInlineObject(rng) Then
                reason = "The edit includes a protected inline object. Use separate text anchors on either side."
            ElseIf rng.Font.Hidden <> 0 Then
                reason = "The located text spans hidden content. Use a smaller visible anchor."
            ElseIf Not trackChanges AndAlso (TouchesReferenceField(rng) OrElse frmAIChat.HasNativeNote(rng)) Then
                reason = "An untracked edit would overwrite a field or note reference. Use a smaller text anchor or tracked changes."
            ElseIf Not trackChanges AndAlso BuildSurgicalTrackedDeletionSpans(rng).Count > 0 Then
                reason = "An untracked edit would overwrite existing tracked deletions. Use a smaller anchor or enable tracked changes."
            End If
            If reason.Length > 0 Then
                Global.SharedLibrary.SharedLibrary.RiCrashLogger.Breadcrumb("WordDocHost", reason)
                Return False
            End If
            If trackChanges Then
                Return ApplySurgicalReplacement(GetVisibleText(rng), If(replacement, ""), rng, showFailureNotice:=False)
            Else
                Dim prevTrack As Boolean = d.TrackRevisions
                Try
                    d.TrackRevisions = False
                    rng.Text = If(replacement, "")
                Finally
                    d.TrackRevisions = prevTrack
                End Try
            End If
        Catch ex As System.Exception
            Debug.WriteLine("ApplyEdit failed: " & ex.Message)
            reason = "Word could not verify or apply this change. Check the original range. " & ex.Message
            Return False
        End Try
        Return True
    End Function

    Private Function ResolveDoc(target As String) As Word.Document
        Try
            Dim app = Globals.ThisAddIn.Application
            If String.IsNullOrWhiteSpace(target) Then Return ResolveLogicalActiveDoc()
            For Each d As Word.Document In app.Documents
                If String.Equals(d.Name, target, StringComparison.OrdinalIgnoreCase) Then Return d
                Dim full = TryGetFullName(d)
                If Not String.IsNullOrWhiteSpace(full) AndAlso String.Equals(full, target, StringComparison.OrdinalIgnoreCase) Then Return d
            Next
        Catch
        End Try
        Return Nothing
    End Function

    Private Function ResolveLogicalActiveDoc() As Word.Document
        Try
            Dim app As Word.Application = Globals.ThisAddIn.Application
            Dim context As ToolExecutionContext = _activeToolingContext

            While context IsNot Nothing AndAlso context.ParentToolingContext IsNot Nothing
                context = context.ParentToolingContext
            End While

            If context IsNot Nothing Then
                Dim pinnedFullName As String = If(context.PinnedWordDocumentFullName, "").Trim()
                Dim pinnedName As String = If(context.PinnedWordDocumentName, "").Trim()

                If pinnedFullName <> "" Then
                    For Each d As Word.Document In app.Documents
                        Dim fullName As String = TryGetFullName(d)
                        If fullName <> "" AndAlso String.Equals(fullName, pinnedFullName, StringComparison.OrdinalIgnoreCase) Then Return d
                    Next
                    Return Nothing
                End If

                If pinnedName <> "" Then
                    For Each d As Word.Document In app.Documents
                        If String.Equals(d.Name, pinnedName, StringComparison.OrdinalIgnoreCase) Then Return d
                    Next
                    Return Nothing
                End If
            End If

            Return TryGetActive(app)
        Catch
            Return Nothing
        End Try
    End Function

    Private Function ResolvePinnedCursorRange(d As Word.Document) As Word.Range
        If d Is Nothing Then Return Nothing
        Try
            Dim context As ToolExecutionContext = _activeToolingContext
            While context IsNot Nothing AndAlso context.ParentToolingContext IsNot Nothing
                context = context.ParentToolingContext
            End While
            If context Is Nothing OrElse context.PinnedWordSelectionStart < 0 Then Return Nothing

            Dim pinnedFullName As String = If(context.PinnedWordDocumentFullName, "").Trim()
            Dim pinnedName As String = If(context.PinnedWordDocumentName, "").Trim()
            If pinnedFullName <> "" Then
                Dim documentFullName As String = TryGetFullName(d)
                If documentFullName = "" OrElse Not String.Equals(documentFullName, pinnedFullName, StringComparison.OrdinalIgnoreCase) Then Return Nothing
            ElseIf pinnedName <> "" AndAlso Not String.Equals(d.Name, pinnedName, StringComparison.OrdinalIgnoreCase) Then
                Return Nothing
            End If

            If pinnedFullName = "" AndAlso pinnedName = "" Then Return Nothing
            Dim pos As System.Int32 = context.PinnedWordSelectionStart
            If pos < d.Content.Start OrElse pos > d.Content.End Then Return Nothing
            Return d.Range(pos, pos)
        Catch
            Return Nothing
        End Try
    End Function

    Private Shared Function TryGetActive(app As Word.Application) As Word.Document
        Try : Return app.ActiveDocument : Catch : Return Nothing : End Try
    End Function

    Private Shared Function TryGetFullName(d As Word.Document) As String
        Try : Return d.FullName : Catch : Return "" : End Try
    End Function

    Private Shared Function BuildHit(text As String, index As Integer, length As Integer, match As String) As Object
        Dim winStart = System.Math.Max(0, index - 40)
        Dim winEnd = System.Math.Min(text.Length, index + length + 40)
        Dim ctx = text.Substring(winStart, winEnd - winStart).Replace(vbCr, " ").Replace(vbLf, " ")
        Return New With {Key .index = index, Key .length = length, Key .match = match, Key .context = ctx}
    End Function

    Private Shared Function SafeDate(d As Object) As DateTime?
        Try : Return CType(d, DateTime) : Catch : Return Nothing : End Try
    End Function

    Private Shared Function Err_(code As String, message As String) As String
        Return JsonConvert.SerializeObject(New With {Key .error = code, Key .message = message})
    End Function

End Class
