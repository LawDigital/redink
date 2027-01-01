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
'   - ReadMailCommandText supplies verified links and text to the read-only Markdown converter.
'   - Other helpers: EncodeHyperlinksAsMarkdown, ConvertAnchorsToMarkdown,
'     EscapeMarkdownLinkLabel.
' =============================================================================

Option Explicit On
Option Strict Off

Imports System.Text
Imports System.Text.RegularExpressions
Imports HtmlAgilityPack
Imports Microsoft.Office.Interop.Word

Partial Public Class ThisAddIn

    ' WordEditor positions and text lengths need not match. Keep each validated link
    ' atomic and use the chat's verified text slices for the intervening text.
    Private NotInheritable Class MailCommandLink
        Friend First, Finish As System.Int32
        Friend Markdown As System.String
    End Class

    ' A duplicate range is still attached to the draft. Build plain text by reading
    ' document spans. Word positions can include invisible hyperlink field codes.
    Private Shared Function MailLinkText(source As Microsoft.Office.Interop.Word.Range,
                                         spans As System.Collections.Generic.List(Of MailCommandLink)) As System.String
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
            Dim prefix As System.String = System.String.Empty
            If position < area.Start Then
                gap.SetRange(position, area.Start)
                prefix = gap.Text
            End If
            Dim display As System.String = If(area.Text, System.String.Empty)
            Dim url As System.String = If(link.Address, System.String.Empty)
            If Not System.String.IsNullOrEmpty(link.SubAddress) Then url &= "#" & link.SubAddress
            plain.Append(prefix).Append(display)
            Dim encoded As System.String = display
            If Not System.String.IsNullOrEmpty(url) Then
                If display.Length = 0 Then display = url
                encoded = "[" & EscapeMarkdownLinkLabel(display) & "](" & EscapeMarkdownLinkUrl(url) & ")"
            End If
            result.Append(prefix).Append(encoded)
            If spans IsNot Nothing Then spans.Add(New MailCommandLink With {.First = area.Start, .Finish = area.End, .Markdown = encoded})
            position = area.End
        Next
        Dim tail As System.String = System.String.Empty
        If position < source.End Then
            gap.SetRange(position, source.End)
            tail = gap.Text
        End If
        If Not System.String.Equals(plain.Append(tail).ToString(), original, System.StringComparison.Ordinal) Then
            Throw New System.InvalidOperationException("The hyperlink text could not be isolated.")
        End If
        Return result.Append(tail).ToString()
    End Function

    ' Inspect WordEditor's actual selection. Never run Word Find/Replace, edit a
    ' duplicate, or load the selection into a separate Word application.
    Private Shared Function ReadMailCommandText(source As Microsoft.Office.Interop.Word.Range, markdown As System.Boolean,
                                                elapsed As System.Diagnostics.Stopwatch) As System.String
        Dim stage As System.String = "selection"
        Dim beforeRead As System.Int64 = elapsed.ElapsedMilliseconds
        Dim beforeFormatting As System.Int64 = -1
        Dim beforeVerification As System.Int64 = -1
        Try
            Dim first As System.Int32 = source.Start
            Dim finish As System.Int32 = source.End
            Dim original As System.String = If(source.Text, System.String.Empty)
            Dim spans As New System.Collections.Generic.List(Of MailCommandLink)()
            stage = "hyperlinks"
            Dim projected As System.String = MailLinkText(source, spans)
            If Not markdown OrElse first = finish Then Return projected

            beforeFormatting = elapsed.ElapsedMilliseconds
            stage = "paragraphs and character formatting"
            Dim result As System.String = ConvertRangeToMarkdown(source, projected, spans)
            beforeVerification = elapsed.ElapsedMilliseconds
            stage = "selection verification"
            If source.Start <> first OrElse source.End <> finish OrElse
               Not System.String.Equals(source.Text, original, System.StringComparison.Ordinal) OrElse
               source.Hyperlinks.Count <> spans.Count OrElse
               (spans.Count > 0 AndAlso Not System.String.Equals(MailLinkText(source, Nothing), projected, System.StringComparison.Ordinal)) Then
                Throw New MailTargetChanged()
            End If
            Return result
        Catch ex As MailTargetChanged
            Throw
        Catch ex As System.Exception
            System.Diagnostics.Trace.TraceWarning("Outlook command could not read {0} ({1}, 0x{2:X8}).", stage, ex.GetType().Name, ex.HResult)
            Dim advice As System.String = If(stage = "hyperlinks", "Select complete links and try again.", "Reselect the text or use Inky Chat.")
            Throw New System.InvalidOperationException("Outlook could not read the " & stage & ". Red Ink left the draft unchanged. " & advice, ex)
        Finally
            ' Record cumulative times only. Keep message text, addresses and URLs out of the log.
            Try
                If _context IsNot Nothing AndAlso _context.INI_APIDebug Then
                    Global.SharedLibrary.SharedLogger.Log(_context, _context.RDV,
                        $"Outlook command input (ms) read={beforeRead} format={beforeFormatting} verify={beforeVerification} end={elapsed.ElapsedMilliseconds} stage={stage}")
                End If
            Catch logError As System.Exception
                System.Diagnostics.Trace.TraceWarning("Outlook input timing log failed (0x{0:X8}).", logError.HResult)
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