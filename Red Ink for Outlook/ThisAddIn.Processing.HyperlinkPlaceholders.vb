' Part of "Red Ink for Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.Processing.HyperlinkPlaceholders.vb
' Purpose: Round-trips hyperlinks inside an Outlook (Word editor) selection
'          through an LLM / ReviewChangesDialog pipeline by encoding them as
'          standard Markdown link syntax:  [display](url)
'
'          This format is preserved naturally by the LLM, renders nicely in
'          the review dialog, and is turned back into a real hyperlink by
'          SLib.InsertTextWithMarkdown via Markdig. No post-insert restore
'          step is required for the Markdown insertion path.
'
' Architecture:
'   - Surface: ThisAddIn (host partial/UI).
'   - Entry points/helpers: EncodeHyperlinksAsMarkdown, ConvertAnchorsToMarkdown,
'     EscapeMarkdownLinkLabel.
' =============================================================================

Option Explicit On
Option Strict Off

Imports System.Text
Imports System.Text.RegularExpressions
Imports HtmlAgilityPack
Imports Microsoft.Office.Interop.Word

Partial Public Class ThisAddIn

    ' A duplicate range is still attached to the draft. Build plain text by reading
    ' document spans. Word positions can include invisible hyperlink field codes.
    Private Shared Function MailLinkText(source As Microsoft.Office.Interop.Word.Range) As System.String
        Dim original As System.String = If(source.Text, System.String.Empty)
        If source.Hyperlinks.Count = 0 Then Return original
        Dim links As New System.Collections.Generic.List(Of Microsoft.Office.Interop.Word.Hyperlink)()
        For Each link As Microsoft.Office.Interop.Word.Hyperlink In source.Hyperlinks
            links.Add(link)
        Next
        links.Sort(Function(a, b) a.Range.Start.CompareTo(b.Range.Start))
        Dim plain As New System.Text.StringBuilder()
        Dim result As New System.Text.StringBuilder()
        Dim gap As Microsoft.Office.Interop.Word.Range = source.Duplicate
        Dim position As System.Int32 = source.Start
        For Each link As Microsoft.Office.Interop.Word.Hyperlink In links
            Dim area As Microsoft.Office.Interop.Word.Range = link.Range
            If area.Document IsNot source.Document OrElse area.StoryType <> source.StoryType OrElse
               area.Start < position OrElse area.End > source.End OrElse area.End < area.Start Then
                Throw New System.InvalidOperationException("Select the entire hyperlink and try again.")
            End If
            gap.SetRange(position, area.Start)
            Dim prefix As System.String = gap.Text
            Dim display As System.String = If(area.Text, System.String.Empty)
            Dim url As System.String = If(link.Address, System.String.Empty)
            If Not System.String.IsNullOrEmpty(link.SubAddress) Then url &= "#" & link.SubAddress
            plain.Append(prefix).Append(display)
            result.Append(prefix)
            If System.String.IsNullOrEmpty(url) Then
                result.Append(display)
            Else
                If display.Length = 0 Then display = url
                result.Append("[").Append(EscapeMarkdownLinkLabel(display)).Append("](").Append(EscapeMarkdownLinkUrl(url)).Append(")")
            End If
            position = area.End
        Next
        gap.SetRange(position, source.End)
        Dim tail As System.String = gap.Text
        If Not System.String.Equals(plain.Append(tail).ToString(), original, System.StringComparison.Ordinal) Then
            Throw New System.InvalidOperationException("The hyperlink text could not be isolated.")
        End If
        Return result.Append(tail).ToString()
    End Function

    Private Shared Function MatchingMailCopy(doc As Microsoft.Office.Interop.Word.Document,
                                             expected As System.String, paragraphMark As System.String) As Microsoft.Office.Interop.Word.Range
        Dim work As Microsoft.Office.Interop.Word.Range = doc.Content
        ' Verify the copied paragraph mark separately from Word's mandatory final mark.
        Dim snapshotText As System.String = expected & paragraphMark
        If System.String.Equals(work.Text, snapshotText & vbCr, System.StringComparison.Ordinal) Then work.End -= 1
        If Not System.String.Equals(work.Text, snapshotText, System.StringComparison.Ordinal) Then
            Throw New System.InvalidOperationException("The text or hyperlinks of the formatted copy differ from the selection.")
        End If
        If paragraphMark.Length > 0 Then work.End -= 1
        Return work
    End Function

    Private Shared Function ReadMailCommandText(source As Microsoft.Office.Interop.Word.Range, markdown As System.Boolean) As System.String
        Dim worker As Microsoft.Office.Interop.Word.Application = Nothing
        Dim scratch As Microsoft.Office.Interop.Word.Document = Nothing
        Try
            Dim projected As System.String = MailLinkText(source)
            If Not markdown OrElse source.Start = source.End Then Return projected
            Dim original As System.String = source.Text
            Dim linkCount As System.Int32 = source.Hyperlinks.Count
            Dim snapshot As Microsoft.Office.Interop.Word.Range = source.Duplicate
            Dim paragraphMark As System.String = System.String.Empty
            If ShouldExpandRangeToIncludeOwnParagraphMark(snapshot) Then
                snapshot.End += 1
                paragraphMark = source.Document.Range(source.End, snapshot.End).Text
                If paragraphMark <> vbCr AndAlso paragraphMark <> vbLf Then Throw New System.InvalidOperationException("The selection boundary changed.")
            End If
            Dim xml As System.String = snapshot.WordOpenXML
            If System.String.IsNullOrWhiteSpace(xml) Then Throw New System.InvalidOperationException("Word returned an empty copy.")
            worker = New Microsoft.Office.Interop.Word.Application()
            Global.SharedLibrary.SharedLibrary.SharedMethods.SecurePrivateWord(worker)
            scratch = worker.Documents.Add(Visible:=False)
            scratch.TrackRevisions = False
            scratch.Content.InsertXML(xml)
            Dim work As Microsoft.Office.Interop.Word.Range = MatchingMailCopy(scratch, original, paragraphMark)
            If work.Hyperlinks.Count <> linkCount Then Throw New System.InvalidOperationException("The hyperlink count changed.")
            If linkCount > 0 Then
                EncodeHyperlinksAsMarkdown(work)
                work = MatchingMailCopy(scratch, projected, paragraphMark)
            End If
            Return CleanMarkdownTextForLlm(ConvertRangeToMarkdown(work))
        Catch ex As System.Exception
            Throw New System.InvalidOperationException("Outlook could not safely copy the selected text and its formatting. The draft was left unchanged. " & ex.Message, ex)
        Finally
            Try
                If scratch IsNot Nothing Then scratch.Close(SaveChanges:=Microsoft.Office.Interop.Word.WdSaveOptions.wdDoNotSaveChanges)
            Catch closeError As System.Exception
                System.Diagnostics.Trace.TraceWarning("Mail copy close failed. {0}", closeError.Message)
            End Try
            Try
                If worker IsNot Nothing Then worker.Quit(SaveChanges:=Microsoft.Office.Interop.Word.WdSaveOptions.wdDoNotSaveChanges)
            Catch quitError As System.Exception
                System.Diagnostics.Trace.TraceWarning("Private Word shutdown failed. {0}", quitError.Message)
            End Try
        End Try
    End Function

    ''' <summary>
    ''' Replaces every hyperlink inside <paramref name="range"/> with a Markdown
    ''' link of the form "[display](url)". The original Word hyperlink field is
    ''' removed; the resulting plain text round-trips losslessly through the LLM
    ''' and the review dialog, and is reconstituted as a real hyperlink by
    ''' SLib.InsertTextWithMarkdown when the reviewed text is re-inserted.
    ''' </summary>
    Public Shared Sub EncodeHyperlinksAsMarkdown(ByVal range As Range)
        If range Is Nothing Then Return

        Try
            ' Snapshot in reverse document order so position shifts don't break us.
            Dim links As New List(Of Hyperlink)()
            For Each h As Hyperlink In range.Hyperlinks
                links.Add(h)
            Next
            links.Sort(Function(a, b) b.Range.Start.CompareTo(a.Range.Start))

            For Each h As Hyperlink In links
                Dim hr As Range = h.Range
                Dim url As String = If(h.Address, String.Empty)
                If Not String.IsNullOrEmpty(h.SubAddress) Then
                    url &= "#" & h.SubAddress
                End If
                Dim disp As String = If(hr.Text, String.Empty)
                If String.IsNullOrEmpty(disp) Then disp = url
                If String.IsNullOrEmpty(url) Then Continue For

                hr.Text = "[" & EscapeMarkdownLinkLabel(disp) & "](" & EscapeMarkdownLinkUrl(url) & ")"
            Next
        Catch ex As System.Exception
            System.Diagnostics.Debug.WriteLine("EncodeHyperlinksAsMarkdown: " & ex.Message)
        End Try
    End Sub

    ''' <summary>
    ''' Rewrites every &lt;a href="…"&gt;label&lt;/a&gt; element in the supplied
    ''' HTML as plain "[label](url)" Markdown so that downstream HTML stripping
    ''' (e.g. SLib.RemoveHTML for the review dialog) does not lose the URL.
    ''' </summary>
    Public Shared Function ConvertAnchorsToMarkdown(ByVal html As String) As String
        If String.IsNullOrEmpty(html) Then Return html

        Try
            Dim doc As New HtmlDocument()
            doc.LoadHtml(html)

            Dim anchors = doc.DocumentNode.SelectNodes("//a[@href]")
            If anchors Is Nothing Then Return html

            For Each a As HtmlNode In anchors
                Dim url As String = HtmlEntity.DeEntitize(a.GetAttributeValue("href", String.Empty))
                Dim disp As String = HtmlEntity.DeEntitize(a.InnerText)
                If String.IsNullOrEmpty(disp) Then disp = url
                If String.IsNullOrEmpty(url) Then Continue For

                Dim replacement As String = "[" & EscapeMarkdownLinkLabel(disp) & "](" & EscapeMarkdownLinkUrl(url) & ")"
                Dim textNode As HtmlNode = doc.CreateTextNode(HtmlEntity.Entitize(replacement))
                a.ParentNode.ReplaceChild(textNode, a)
            Next

            Return doc.DocumentNode.OuterHtml
        Catch ex As System.Exception
            System.Diagnostics.Debug.WriteLine("ConvertAnchorsToMarkdown: " & ex.Message)
            Return html
        End Try
    End Function

    Private Shared Function EscapeMarkdownLinkLabel(value As String) As String
        Dim s As String = If(value, String.Empty)
        ' Avoid breaking the [..](..) structure
        s = s.Replace("\", "\\")
        s = s.Replace("[", "\[")
        s = s.Replace("]", "\]")
        s = s.Replace(vbCr, " ").Replace(vbLf, " ")
        Return s.Trim()
    End Function

    Private Shared Function EscapeMarkdownLinkUrl(value As String) As String
        Dim s As String = If(value, String.Empty).Trim()
        s = s.Replace(" ", "%20")
        s = s.Replace("(", "%28")
        s = s.Replace(")", "%29")
        Return s
    End Function

End Class