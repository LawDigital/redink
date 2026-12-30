' Part of "Red Ink for Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: ThisAddIn.Processing.vb
' Purpose:
'   Provides the Outlook add-in text-processing pipeline for comparing, transforming,
'   and inserting content in the active compose window. Supports Word-based document
'   comparison, DiffPlex-based inline diffs, Markdown conversion from Word ranges,
'   tagged markup parsing, formatted insertion, RTF/plain-text normalization, and
'   selection word counting.
'
' Key Responsibilities:
'   - Compare two texts via Word `CompareDocuments` and flatten revisions into static
'     formatting for insertion into the current Outlook editor.
'   - Build inline word-level diffs with DiffPlex and encode insertions/deletions
'     using internal pseudo tags for later rendering.
'   - Convert Word content ranges to Markdown, including headings, lists, bold,
'     italic, underline, and strikethrough handling.
'   - Insert formatted comparison output quickly into the compose window using HTML
'     fragments or incremental span-based formatting.
'   - Parse internal markup tag sequences into text/format segments for rendering.
'   - Normalize RTF input to plain text and provide small text-processing utilities.
'   - Measure the current Outlook editor selection for word-count related features.
'
' Architecture:
'   - Comparison Layer: `CompareAndInsertTextCompareDocs` uses Microsoft Word's
'     compare engine; `CompareAndInsertText` uses DiffPlex for inline diffs.
'   - ConvertRangeToMarkdown reads the selected paragraph and character spans
'     in WordEditor and emits Markdown in memory. It never writes to the draft.
'   - Rendering Layer: `InsertFormattedTextFast`, `InsertFormattedText`, and
'     `ParseText` convert tagged diff output into visible editor formatting.
'   - Utility Layer: RTF/plain-text conversion, color helpers, and selection-length
'     helpers support the higher-level processing flow.
' =============================================================================

Option Explicit On
Option Strict Off

Imports System.Diagnostics
Imports System.Runtime.InteropServices
Imports System.Text.RegularExpressions
Imports System.Windows.Forms
Imports DiffPlex
Imports DiffPlex.DiffBuilder
Imports DiffPlex.DiffBuilder.Model
Imports Microsoft.Office.Interop
Imports Microsoft.Office.Interop.Outlook
Imports Microsoft.Office.Interop.Word
Imports SharedLibrary.SharedLibrary.SharedMethods

Partial Public Class ThisAddIn

    ''' <summary>
    ''' Compares two text inputs using Word.CompareDocuments, applies static formatting for insertions (blue underline) and deletions (red strikethrough),
    ''' accepts revisions, then uses the verified command site or a separate comparison file.
    ''' </summary>
    Private Sub CompareAndInsertTextCompareDocs(input1 As System.String, input2 As System.String, Optional comparisonFile As System.String = Nothing,
                                                Optional site As MailCommandSite = Nothing)

        Dim splash As New SplashScreen("Creating markup using the Word compare functionality (ignore any flickering and press 'No' if prompted) ...")
        splash.Show()
        splash.Refresh()
        Dim wordApp As Microsoft.Office.Interop.Word.Application = Nothing
        Try
            If comparisonFile Is Nothing Then
                If site Is Nothing Then Throw New MailTargetChanged()
                site.VerifiedSelection()
            End If

            ' Create a new temporary Word application for comparison
            wordApp = New Microsoft.Office.Interop.Word.Application()
            wordApp.Visible = False

            ' Create temporary documents for input1 and input2
            Dim tempDoc1 As Document = wordApp.Documents.Add()
            Dim tempDoc2 As Document = wordApp.Documents.Add()

            ' Insert the input texts into the temporary documents
            tempDoc1.Content.Text = input1
            tempDoc2.Content.Text = input2

            ' Perform the comparison
            Dim compareResult As Document = wordApp.CompareDocuments(tempDoc1, tempDoc2,
                                                        WdCompareDestination.wdCompareDestinationNew,
                                                        WdGranularity.wdGranularityWordLevel,
                                                        False, False, False, False, False, False)

            ' Convert tracked changes to static formatting
            For Each revision As Revision In compareResult.Revisions
                Select Case revision.Type
                    Case WdRevisionType.wdRevisionInsert
                        ' Insertions: Apply blue color and underline
                        revision.Range.Font.Color = WdColor.wdColorBlue
                        revision.Range.Font.Underline = WdUnderline.wdUnderlineSingle
                    Case WdRevisionType.wdRevisionDelete
                        ' Deletions: Apply red color and strikethrough
                        revision.Range.Font.Color = WdColor.wdColorRed
                        revision.Range.Font.StrikeThrough = True
                End Select
                revision.Accept() ' Accept the revision to make the formatting static
            Next

            If comparisonFile Is Nothing Then
                site.VerifiedSelection()
                compareResult.Content.Copy()
                site.VerifiedSelection().PasteAndFormat(Microsoft.Office.Interop.Word.WdRecoveryType.wdFormatOriginalFormatting)
            Else
                compareResult.SaveAs2(comparisonFile, Microsoft.Office.Interop.Word.WdSaveFormat.wdFormatRTF, AddToRecentFiles:=False)
            End If

        Catch ex As MailTargetChanged
            Throw
        Catch ex As System.Exception
            If comparisonFile IsNot Nothing Then Throw
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error in CompareAndInsertTextCompareDocs: " & ex.Message, "Error")

        Finally
            Try
                If wordApp IsNot Nothing Then wordApp.Quit(Microsoft.Office.Interop.Word.WdSaveOptions.wdDoNotSaveChanges)
            Catch ex As System.Exception
                System.Diagnostics.Trace.TraceWarning("Could not close the Word comparison session. {0}", ex.Message)
            Finally
                splash.Close()
            End Try

        End Try
    End Sub

    ''' <summary>
    ''' Produces an inline word-level diff between two texts using DiffPlex, encodes changes with custom pseudo tags,
    ''' normalizes line break markers, and inserts or displays formatted result.
    ''' </summary>
    Private Sub CompareAndInsertText(text1 As System.String, text2 As System.String,
                                     Optional ShowInWindow As System.Boolean = False,
                                     Optional TextforWindow As System.String = "A text with these changes will be inserted ('Esc' to abort):",
                                     Optional DoNotWait As System.Boolean = False, Optional site As MailCommandSite = Nothing)
        Dim diffBuilder As New InlineDiffBuilder(New Differ())
        Dim sText As String = String.Empty

        ' Pre-process the texts to replace line breaks with a unique marker
        text1 = text1.Replace(vbCrLf, " {vbCrLf} ").Replace(vbCr, " {vbCr} ").Replace(vbLf, " {vbLf} ")
        text2 = text2.Replace(vbCrLf, " {vbCrLf} ").Replace(vbCr, " {vbCr} ").Replace(vbLf, " {vbLf} ")

        ' Normalize the texts by removing extra spaces
        text1 = text1.Replace("  ", " ").Trim()
        text2 = text2.Replace("  ", " ").Trim()

        ' Split the texts into words and convert them into a line-by-line format
        Dim words1 As String = String.Join(Environment.NewLine, text1.Split(" "c))
        Dim words2 As String = String.Join(Environment.NewLine, text2.Split(" "c))

        ' Generate word-based diff using DiffPlex
        Dim diffResult As DiffPaneModel = diffBuilder.BuildDiffModel(words1, words2)

        ' Build the formatted output based on the diff results
        For Each line In diffResult.Lines
            Select Case line.Type
                Case ChangeType.Inserted
                    sText &= "[INS_START]" & line.Text.Trim() & "[INS_END] "
                Case ChangeType.Deleted
                    sText &= "[DEL_START]" & line.Text.Trim() & "[DEL_END] "
                Case ChangeType.Unchanged
                    sText &= line.Text.Trim() & " "
            End Select
        Next

        ' Remove preceding and trailing spaces around placeholders
        sText = sText.Replace("{vbCr}", "{vbCrLf}")
        sText = sText.Replace("{vbLf}", "{vbCrLf}")
        sText = sText.Replace(" {vbCrLf} ", "{vbCrLf}")
        sText = sText.Replace(" {vbCrLf}", "{vbCrLf}")
        sText = sText.Replace("{vbCrLf} ", "{vbCrLf}")

        ' Remove instances of line breaks surrounded by [DEL_START] and [DEL_END]
        sText = sText.Replace("[DEL_START]{vbCrLf}[DEL_END] ", "")

        ' Include instances of line breaks surrounded by [INS_START] and [INS_END] without the [INS...] text
        sText = sText.Replace("[INS_START]{vbCrLf}[INS_END] ", "{vbCrLf}")

        ' Replace placeholders with actual line breaks
        sText = sText.Replace("{vbCrLf}", vbCrLf)

        ' Adjust overlapping tags
        sText = sText.Replace("[DEL_END] [INS_START]", "[DEL_END][INS_START]")
        sText = sText.Replace("[INS_START][INS_END] ", "")

        ' Insert formatted text into the Word editor
        If Not ShowInWindow Then
            InsertFormattedTextFast(sText, site)
        Else
            Dim htmlContent As String = ConvertMarkupToRTF(TextforWindow & "\r\r" & sText)
            System.Threading.Tasks.Task.Run(Sub()
                                                ShowRTFCustomMessageBox(htmlContent, RestoreWindow:=True)
                                            End Sub)
        End If

    End Sub

    ' Distinguish list numbers from bullets, including custom mixed list templates.
    Private Shared Function IsOrderedWordList(ByVal listFormat As Microsoft.Office.Interop.Word.ListFormat,
                                                   ByVal listType As Microsoft.Office.Interop.Word.WdListType,
                                                   ByVal listString As System.String) As System.Boolean
        Select Case listType
            Case Microsoft.Office.Interop.Word.WdListType.wdListBullet,
                 Microsoft.Office.Interop.Word.WdListType.wdListPictureBullet
                Return False

            Case Microsoft.Office.Interop.Word.WdListType.wdListSimpleNumbering,
                 Microsoft.Office.Interop.Word.WdListType.wdListOutlineNumbering,
                 Microsoft.Office.Interop.Word.WdListType.wdListListNumOnly
                Return True

            Case Microsoft.Office.Interop.Word.WdListType.wdListMixedNumbering
                ' Mixed numbering can also be used by custom bullet templates. Prefer the
                ' actual Word list-level number style over guessing from the displayed glyph.
                Try
                    If listFormat IsNot Nothing AndAlso listFormat.ListTemplate IsNot Nothing Then
                        Dim levelNumber As System.Int32 = System.Math.Max(1, listFormat.ListLevelNumber)
                        Dim level As Microsoft.Office.Interop.Word.ListLevel = listFormat.ListTemplate.ListLevels(levelNumber)
                        Return level.NumberStyle <> Microsoft.Office.Interop.Word.WdListNumberStyle.wdListNumberStyleBullet AndAlso
                               level.NumberStyle <> Microsoft.Office.Interop.Word.WdListNumberStyle.wdListNumberStyleNone
                    End If
                Catch ex As System.Exception
                    System.Diagnostics.Debug.WriteLine("Could not inspect mixed Word list number style: " & ex.Message)
                End Try

                ' Conservative fallback for unusual/corrupt COM list templates. A single
                ' alphabetic glyph (commonly "o") is treated as a bullet, while ordinary
                ' numeric/alphabetic numbering markers still classify as ordered.
                Dim marker As System.String = If(listString, System.String.Empty).Trim()
                If marker.Length = 0 Then Return False
                Dim hasLetter As System.Boolean = False
                For Each value As System.Char In marker
                    If System.Char.IsDigit(value) Then Return True
                    If System.Char.IsLetter(value) Then hasLetter = True
                Next
                Return marker.Length > 1 AndAlso hasLetter

            Case Else
                Return False
        End Select
    End Function

    Private Shared Function BuildMarkdownListPrefix(ByVal isOrdered As System.Boolean,
                                                    ByVal originalLevel As System.Int32,
                                                    ByVal blockBaseLevel As System.Int32,
                                                    ByVal previousNormalizedLevel As System.Int32) As System.String

        Dim desiredLevel As System.Int32 = System.Math.Max(1, originalLevel - blockBaseLevel + 1)
        Dim normalizedLevel As System.Int32 =
            If(previousNormalizedLevel <= 0,
               1,
               System.Math.Min(desiredLevel, previousNormalizedLevel + 1))

        Dim indent As System.String = New System.String(" "c, (normalizedLevel - 1) * 4)
        Dim marker As System.String = If(isOrdered, "1. ", "- ")
        Return indent & marker
    End Function

    Private Shared Sub AppendMailEmphasis(output As System.Text.StringBuilder, value As System.String,
                                           opening As System.String, closing As System.String)
        If value.Length = 0 Then Return
        If opening.Length = 0 Then
            output.Append(value)
            Return
        End If

        ' Leave spaces and structural characters outside the generated emphasis.
        For Each part As System.String In System.Text.RegularExpressions.Regex.Split(value, "([\r\n\v\x07])")
            Dim core As System.String = part.Trim()
            If core.Length = 0 OrElse part = Microsoft.VisualBasic.ChrW(7).ToString() Then
                output.Append(part)
                Continue For
            End If
            Dim offset As System.Int32 = part.Length - part.TrimStart().Length
            Dim tail As System.Int32 = offset + core.Length
            output.Append(part, 0, offset).Append(opening).Append(core).Append(closing)
            output.Append(part, tail, part.Length - tail)
        Next
    End Sub

    ' An invisible field boundary can have a different font from its visible text.
    ' Narrow the probe only while Word returns exactly the same selected text.
    Private Shared Function MailStyleRange(mapped As InkyChatFormatting.TextRange, first As System.Int32,
                                           finish As System.Int32) As Microsoft.Office.Interop.Word.Range
        Dim probe As Microsoft.Office.Interop.Word.Range = mapped.Slice(first, finish)
        Dim lower As System.Int32 = probe.Start
        Dim upper As System.Int32 = probe.End
        If upper - lower <= finish - first Then Return probe

        Dim expected As System.String = mapped.Value.Substring(first, finish - first)
        Dim limit As System.Int32 = upper - 1
        While lower < limit
            Dim pivot As System.Int32 = lower + (limit - lower + 1) \ 2
            probe.SetRange(pivot, upper)
            If System.String.Equals(probe.Text, expected, System.StringComparison.Ordinal) Then
                lower = pivot
            Else
                limit = pivot - 1
            End If
        End While
        limit = lower + 1
        While limit < upper
            Dim pivot As System.Int32 = limit + (upper - limit) \ 2
            probe.SetRange(lower, pivot)
            If System.String.Equals(probe.Text, expected, System.StringComparison.Ordinal) Then
                upper = pivot
            Else
                limit = pivot + 1
            End If
        End While
        probe.SetRange(lower, upper)
        If probe.Start <> lower OrElse probe.End <> upper OrElse
           Not System.String.Equals(probe.Text, expected, System.StringComparison.Ordinal) Then Throw New MailTargetChanged()
        Return probe
    End Function

    ' Use the same verified native positions as Inky Chat. Read only the four
    ' Markdown properties. A change in colour, script or language needs no split.
    Private Shared Sub ReadMailRuns(mapped As InkyChatFormatting.TextRange, first As System.Int32, finish As System.Int32,
                                    passage As InkyChatFormatting.Passage)
        Dim native As Microsoft.Office.Interop.Word.Font = MailStyleRange(mapped, first, finish).Font
        Dim face As New InkyChatFormatting.Face With {
            .Bold = native.Bold, .Italic = native.Italic,
            .Strike = native.StrikeThrough, .Underline = CInt(native.Underline)
        }
        Const mixed As System.Int32 = CInt(Microsoft.Office.Interop.Word.WdConstants.wdUndefined)
        Dim value As System.String = mapped.Value.Substring(first, finish - first)
        If face.Bold <> mixed AndAlso face.Italic <> mixed AndAlso face.Strike <> mixed AndAlso face.Underline <> mixed Then
            passage.Append(value, face)
            Return
        End If
        Dim starts As System.Int32() = System.Globalization.StringInfo.ParseCombiningCharacters(value)
        If starts.Length < 2 Then Throw New System.InvalidOperationException("Word returned mixed formatting for a single text element.")
        Dim middle As System.Int32 = first + starts(starts.Length \ 2)
        ReadMailRuns(mapped, first, middle, passage)
        ReadMailRuns(mapped, middle, finish, passage)
    End Sub

    Private Shared Sub AppendMailSpan(probe As Microsoft.Office.Interop.Word.Range, first As System.Int32, finish As System.Int32,
                                      plain As System.Text.StringBuilder, output As System.Text.StringBuilder)
        If finish <= first Then Return
        probe.SetRange(first, finish)
        If probe.Start <> first OrElse probe.End <> finish Then Throw New System.InvalidOperationException("Word moved a selection boundary.")
        Dim raw As System.String = If(probe.Text, System.String.Empty)
        If System.String.IsNullOrWhiteSpace(raw) Then
            plain.Append(raw)
            output.Append(raw)
            Return
        End If

        Dim mapped As New InkyChatFormatting.TextRange(probe, raw, Function(position) MailOffset(probe, raw, position))
        Dim passage As New InkyChatFormatting.Passage()
        Dim bodyLength As System.Int32 = raw.TrimEnd(Microsoft.VisualBasic.ControlChars.Cr, Microsoft.VisualBasic.ControlChars.Lf,
                                                     Microsoft.VisualBasic.ChrW(11), Microsoft.VisualBasic.ChrW(7)).Length
        If bodyLength > 0 Then ReadMailRuns(mapped, 0, bodyLength, passage)
        For Each fragment As InkyChatFormatting.Fragment In passage.Source
            Dim face As InkyChatFormatting.Face = passage.Faces(fragment.Style - 1)
            Dim underline As System.Boolean = (face.Underline = CInt(Microsoft.Office.Interop.Word.WdUnderline.wdUnderlineSingle))
            Dim strike As System.String = If(face.Strike <> 0, "~~", "")
            Dim emphasis As System.String = If(face.Bold <> 0, "**", "") & If(face.Italic <> 0, "*", "")
            plain.Append(fragment.Text)
            AppendMailEmphasis(output, fragment.Text, If(underline, "<u>", "") & strike & emphasis,
                               emphasis & strike & If(underline, "</u>", ""))
        Next
        plain.Append(raw, bodyLength, raw.Length - bodyLength)
        output.Append(raw, bodyLength, raw.Length - bodyLength)
    End Sub

    Private Shared Function MailHeadingPrefix(paragraph As Microsoft.Office.Interop.Word.Paragraph,
                                              cache As System.Collections.Generic.Dictionary(Of System.String, System.String)) As System.String
        Dim style As Microsoft.Office.Interop.Word.Style = DirectCast(paragraph.Style, Microsoft.Office.Interop.Word.Style)
        If Not style.BuiltIn Then Return System.String.Empty
        Dim name As System.String = style.NameLocal
        Dim prefix As System.String = Nothing
        If cache.TryGetValue(name, prefix) Then Return prefix
        Dim styles As Microsoft.Office.Interop.Word.Styles = paragraph.Range.Document.Styles
        Select Case name
            Case styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleNormal).NameLocal
                prefix = ""
            Case styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleTitle).NameLocal,
                 styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleHeading1).NameLocal
                prefix = "# "
            Case styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleHeading2).NameLocal
                prefix = "## "
            Case styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleHeading3).NameLocal
                prefix = "### "
            Case styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleHeading4).NameLocal
                prefix = "#### "
            Case styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleHeading5).NameLocal
                prefix = "##### "
            Case styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleHeading6).NameLocal
                prefix = "###### "
            Case Else
                prefix = ""
        End Select
        cache.Add(name, prefix)
        Return prefix
    End Function

    Private Shared Function ConvertRangeToMarkdown(source As Microsoft.Office.Interop.Word.Range, projected As System.String,
                                                   spans As System.Collections.Generic.List(Of MailCommandLink)) As System.String
        Dim output As New System.Text.StringBuilder()
        Dim plain As New System.Text.StringBuilder()
        Dim headings As New System.Collections.Generic.Dictionary(Of System.String, System.String)(System.StringComparer.Ordinal)
        Dim probe As Microsoft.Office.Interop.Word.Range = source.Duplicate
        Dim blockBase As System.Int32 = 0
        Dim previousLevel As System.Int32 = 0
        Dim linkIndex As System.Int32 = 0
        Dim cursor As System.Int32 = source.Start

        For Each paragraph As Microsoft.Office.Interop.Word.Paragraph In source.Paragraphs
            Dim part As Microsoft.Office.Interop.Word.Range = paragraph.Range
            Dim first As System.Int32 = System.Math.Max(source.Start, part.Start)
            Dim finish As System.Int32 = System.Math.Min(source.End, part.End)
            If first >= finish Then Continue For
            If first <> cursor Then Throw New System.InvalidOperationException("Word returned discontinuous paragraphs.")

            ' Word returns whole paragraphs even when the selection starts or ends inside one.
            If first = part.Start Then
                Dim list As Microsoft.Office.Interop.Word.ListFormat = part.ListFormat
                Dim kind As Microsoft.Office.Interop.Word.WdListType = list.ListType
                If kind = Microsoft.Office.Interop.Word.WdListType.wdListNoNumbering Then
                    blockBase = 0
                    previousLevel = 0
                Else
                    Dim level As System.Int32 = System.Math.Max(1, list.ListLevelNumber)
                    If blockBase = 0 OrElse level < blockBase Then blockBase = level
                    Dim marker As System.String = If(kind = Microsoft.Office.Interop.Word.WdListType.wdListMixedNumbering, list.ListString, "")
                    Dim prefix As System.String = BuildMarkdownListPrefix(IsOrderedWordList(list, kind, marker), level, blockBase, previousLevel)
                    previousLevel = 1 + (prefix.Length - prefix.TrimStart().Length) \ 4
                    output.Append(prefix)
                End If
                output.Append(MailHeadingPrefix(paragraph, headings))
            End If

            While linkIndex < spans.Count AndAlso spans(linkIndex).First < finish
                Dim link As MailCommandLink = spans(linkIndex)
                If link.First < cursor OrElse link.Finish > finish Then Throw New System.InvalidOperationException("A hyperlink crosses a paragraph boundary.")
                AppendMailSpan(probe, cursor, link.First, plain, output)
                plain.Append(link.Markdown)
                output.Append(link.Markdown)
                cursor = link.Finish
                linkIndex += 1
            End While
            AppendMailSpan(probe, cursor, finish, plain, output)
            cursor = finish
        Next

        If cursor <> source.End OrElse linkIndex <> spans.Count OrElse
           Not System.String.Equals(plain.ToString(), projected, System.StringComparison.Ordinal) Then
            Throw New System.InvalidOperationException("The formatted text does not cover the exact selection.")
        End If
        Return output.ToString()
    End Function

    ''' <summary>
    ''' Strips RTF control words, decodes hex escapes, converts \par markers to newline, returns plain UTF-16 text.
    ''' </summary>
    Private Function ConvertRtfToPlainText(rtfContent As String) As String
        If String.IsNullOrWhiteSpace(rtfContent) Then Return String.Empty

        ' Remove RTF headers and control words
        Dim plainText As String = Regex.Replace(rtfContent, "{\\.*?}|\\[a-z]+[0-9]*|[{}]", String.Empty)

        ' Decode escaped characters (e.g., \'xx)
        plainText = Regex.Replace(plainText, "\\'([0-9a-fA-F]{2})", Function(m)
                                                                        Dim hex = System.Convert.ToByte(m.Groups(1).Value, 16)
                                                                        Return Chr(hex)
                                                                    End Function)

        ' Replace RTF line breaks (\par) with actual line breaks
        plainText = Regex.Replace(plainText, "\\par", Environment.NewLine, RegexOptions.IgnoreCase)

        ' Trim the result
        plainText = plainText.Trim()

        Return plainText
    End Function

    ''' <summary>
    ''' Fast insertion of markup: converts pseudo tags to HTML spans and inserts as an HTML fragment at current selection.
    ''' </summary>
    Private Sub InsertFormattedTextFast(ByVal inputText As System.String, site As MailCommandSite)

        ' 1. Convert the pseudo-tags to plain HTML
        Dim markup As String = System.Net.WebUtility.HtmlEncode(inputText)

        ' Preserve line breaks (optional – remove if paragraphs required)
        markup = markup.Replace(vbCrLf, "<br>")

        ' Replace each tag with an inline <span>
        markup = markup.Replace("[INS_START]",
                "<span style=""color:#0000FF;text-decoration:underline;"">") _
                   .Replace("[INS_END]", "</span>") _
                   .Replace("[DEL_START]",
                "<span style=""color:#FF0000;text-decoration:line-through;"">") _
                   .Replace("[DEL_END]", "</span>")

        ' Use the original command site, even if another Inspector has opened.
        If site Is Nothing Then Throw New MailTargetChanged()
        Dim selRange As Microsoft.Office.Interop.Word.Range = site.VerifiedSelection().Range
        Dim app As Microsoft.Office.Interop.Word.Application = selRange.Document.Application

        ' 3. Insert the fragment in one shot
        Dim oldScreenUpdating As Boolean = app.ScreenUpdating
        app.ScreenUpdating = False

        Try
            ' Existing helper that pastes an HTML fragment
            InsertTextWithFormat(markup, selRange, True, True)

            ' Add a CRLF AFTER insertion (Word paragraph mark)
            selRange.Collapse(Microsoft.Office.Interop.Word.WdCollapseDirection.wdCollapseEnd)
            selRange.InsertAfter(vbCrLf & vbCrLf)
            selRange.Collapse(Microsoft.Office.Interop.Word.WdCollapseDirection.wdCollapseEnd)


        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox(ex.Message, "InsertFormattedTextFast")

        Finally
            ' Restore Word UI state
            app.ScreenUpdating = oldScreenUpdating

            If selRange IsNot Nothing Then System.Runtime.InteropServices.Marshal.ReleaseComObject(selRange)
        End Try
    End Sub

    ''' <summary>
    ''' Inserts text chunk by chunk applying formatting based on pseudo tag boundaries ([INS_START]/[DEL_START]) with user abort capability (Esc).
    ''' </summary>
    Private Sub InsertFormattedText(inputText As String)

        Dim objInspector As Microsoft.Office.Interop.Outlook.Inspector
        Dim objWordDoc As Microsoft.Office.Interop.Word.Document
        Dim objSelection As Object
        Dim objRange As Object
        Dim TextArray() As String = {}
        Dim FormatArray() As Integer = {}
        Dim i As Integer

        ' Store original font properties
        Dim originalFontColor As Integer = 0
        Dim originalUnderline As Integer = 0
        Dim originalStrikeThrough As Boolean = False
        Dim originalBold As Boolean = False
        Dim originalItalic As Boolean = False

        ' Check if there is an active inspector (open email)
        objInspector = ComRetry(Function() TryCast(Globals.ThisAddIn.Application.ActiveInspector, Microsoft.Office.Interop.Outlook.Inspector))
        If objInspector Is Nothing Then
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error in InsertFormattedText: No open mail item found.", "Error")
            Exit Sub
        End If

        ' Get the Word editor and the current selection
        objWordDoc = ComRetry(Function() TryCast(objInspector.WordEditor, Microsoft.Office.Interop.Word.Document))
        If objWordDoc Is Nothing Then
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error in InsertFormattedText: Unable to access the necessary mail editor for this mail.", "Error")
            Exit Sub
        End If
        objSelection = objWordDoc.Application.Selection

        ' Store original font properties
        If objSelection.Font IsNot Nothing Then
            With objSelection.Font
                originalFontColor = .Color
                originalUnderline = .Underline
                originalStrikeThrough = .StrikeThrough
                originalBold = .Bold
                originalItalic = .Italic
            End With
        End If

        Dim splash As New SplashScreen("Creating your markup ... press 'Esc' to abort")
        splash.Show()
        splash.Refresh()

        ' Parse the input text into chunks with formatting information
        ParseText(inputText, TextArray, FormatArray)

        ' Reset formatting before starting
        If objSelection.Font IsNot Nothing Then objSelection.Font.Reset()

        ' Insert each text chunk with the appropriate formatting
        For i = 0 To TextArray.Length - 1

            If (GetAsyncKeyState(System.Windows.Forms.Keys.Escape) And &H8000) <> 0 Then
                Exit For
            End If

            If (GetAsyncKeyState(System.Windows.Forms.Keys.Escape) And 1) <> 0 Then
                Exit For
            End If

            ' Reset formatting to original before each insertion
            If objSelection.Font IsNot Nothing Then
                With objSelection.Font
                    .Color = originalFontColor
                    .Underline = originalUnderline
                    .StrikeThrough = originalStrikeThrough
                    .Bold = originalBold
                    .Italic = originalItalic
                End With
            End If

            ' Insert the text at the current cursor position
            objSelection.Collapse(0) ' Collapse to insertion point
            objSelection.TypeText(TextArray(i))

            ' Define the range for the inserted text
            objRange = objSelection.Range
            objRange.Start = objSelection.Start - TextArray(i).Length
            objRange.End = objSelection.Start

            ' Apply formatting based on the tag
            Select Case FormatArray(i)
                Case 1 ' [INS_START]...[INS_END]: Blue underline
                    If objRange.Font IsNot Nothing Then
                        With objRange.Font
                            .Color = RGB(0, 0, 255)
                            .Underline = True
                            .StrikeThrough = False
                        End With
                    End If
                Case 2 ' [DEL_START]...[DEL_END]: Red strikethrough
                    If objRange.Font IsNot Nothing Then
                        With objRange.Font
                            .Color = RGB(255, 0, 0)
                            .StrikeThrough = True
                            .Underline = False
                        End With
                    End If
                Case Else ' Normal text
                    ' Already reset to original formatting
            End Select
        Next

        ' Ensure formatting is reset after all insertions
        If objSelection.Font IsNot Nothing Then
            With objSelection.Font
                .Color = originalFontColor
                .Underline = originalUnderline
                .StrikeThrough = originalStrikeThrough
                .Bold = originalBold
                .Italic = originalItalic
            End With
        End If

        splash.Close()

        ' Release COM objects in reverse order of creation
        If objInspector IsNot Nothing Then Marshal.ReleaseComObject(objInspector) : objInspector = Nothing
        If objWordDoc IsNot Nothing Then Marshal.ReleaseComObject(objWordDoc) : objWordDoc = Nothing

    End Sub


    ''' <summary>
    ''' Parses tagged markup text into arrays of plain text segments and associated formatting codes:
    ''' 0 = normal, 1 = insertion span, 2 = deletion span.
    ''' </summary>
    Private Sub ParseText(inputText As String, ByRef TextArray() As String, ByRef FormatArray() As Integer)
        Dim pos As Integer = 1
        Dim lenText As Integer = inputText.Length
        Dim nextTagPos As Integer
        Dim tagEndPos As Integer
        Dim tagText As String
        Dim chunkIndex As Integer = 0
        Dim tagType As Integer
        Dim nextInsPos As Integer
        Dim nextDelPos As Integer

        While pos <= lenText
            If inputText.Substring(pos - 1, System.Math.Min(11, lenText - pos + 1)) = "[INS_START]" Then
                pos += 11
                tagType = 1 ' Insert formatting
                Dim rawIndex As Integer = inputText.IndexOf("[INS_END]", pos - 1)
                If rawIndex = -1 Then
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error in ParseText: Missing [INS_END] tag.", "Error")
                    Exit Sub
                End If
                tagEndPos = rawIndex + 1
                tagText = inputText.Substring(pos - 1, tagEndPos - pos)
                pos = tagEndPos + 9
            ElseIf inputText.Substring(pos - 1, System.Math.Min(11, lenText - pos + 1)) = "[DEL_START]" Then
                pos += 11
                tagType = 2 ' Delete formatting
                Dim rawIndex As Integer = inputText.IndexOf("[DEL_END]", pos - 1)
                If rawIndex = -1 Then
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error in ParseText: Missing [DEL_END] tag.", "Error")
                    Exit Sub
                End If
                tagEndPos = rawIndex + 1
                tagText = inputText.Substring(pos - 1, tagEndPos - pos)
                pos = tagEndPos + 9
            Else
                tagType = 0
                nextInsPos = inputText.IndexOf("[INS_START]", pos - 1) + 1
                If nextInsPos = 0 Then nextInsPos = lenText + 1
                nextDelPos = inputText.IndexOf("[DEL_START]", pos - 1) + 1
                If nextDelPos = 0 Then nextDelPos = lenText + 1
                nextTagPos = System.Math.Min(nextInsPos, nextDelPos)
                tagText = inputText.Substring(pos - 1, nextTagPos - pos)
                pos = nextTagPos
            End If

            chunkIndex += 1
            ReDim Preserve TextArray(chunkIndex - 1)
            ReDim Preserve FormatArray(chunkIndex - 1)
            TextArray(chunkIndex - 1) = tagText
            FormatArray(chunkIndex - 1) = tagType
        End While
    End Sub

    ''' <summary>
    ''' Combines RGB components into a packed integer (blue shifted left 16, green left 8).
    ''' </summary>
    Private Function RGB(ByVal red As Integer, ByVal green As Integer, ByVal blue As Integer) As Integer
        Return red Or (green << 8) Or (blue << 16)
    End Function

    ''' <summary>
    ''' Returns word count of current selection in an HTML/RTF MailItem. Returns 0 if no valid selection or plain text format.
    ''' </summary>
    Private Function GetSelectedTextLength() As Integer
        Try
            Dim outlookApp As Microsoft.Office.Interop.Outlook.Application = Globals.ThisAddIn.Application
            Dim inspector As Microsoft.Office.Interop.Outlook.Inspector = ComRetry(Function() outlookApp.ActiveInspector())

            ' Guard CurrentItem via ComRetry to avoid transient COM rejections
            Dim curr As Object = Nothing
            If inspector IsNot Nothing Then
                Try
                    curr = ComRetry(Function() inspector.CurrentItem)
                Catch
                    curr = Nothing
                End Try
            End If

            If inspector Is Nothing _
               OrElse curr Is Nothing _
               OrElse Not TypeOf curr Is Microsoft.Office.Interop.Outlook.MailItem Then
                Return 0
            End If

            Dim mailItem As Microsoft.Office.Interop.Outlook.MailItem =
                CType(curr, Microsoft.Office.Interop.Outlook.MailItem)

            ' Reject plain text mails
            If mailItem.BodyFormat = Microsoft.Office.Interop.Outlook.OlBodyFormat.olFormatPlain Then
                Return 0
            End If

            ' Acquire Word editor
            Dim wordEditor As Microsoft.Office.Interop.Word.Document =
            ComRetry(Function() TryCast(inspector.WordEditor, Microsoft.Office.Interop.Word.Document))

            If wordEditor Is Nothing Then
                Return 0
            End If

            ' Selected text
            Dim selection As Microsoft.Office.Interop.Word.Selection = wordEditor.Application.Selection
            Dim selectedText As String = selection.Text

            If String.IsNullOrWhiteSpace(selectedText) Then
                Return 0
            End If

            ' Word splitting
            ' Dim words = selectedText.Split(New Char() {" "c, ControlChars.Tab, ControlChars.Cr, ControlChars.Lf},
            '                           StringSplitOptions.RemoveEmptyEntries)
            ' Return words.Length

            ' Count only real words:
            ' \b[\p{L}]+(?:['’\-‑–][\p{L}]+)*\b
            ' - one or more Unicode letters
            ' - optionally followed by groups of apostrophe/hyphen/dash + letters (e.g., don't, mother-in-law)
            ' - excludes digits and symbol-only tokens
            Dim pattern As String = "\b[\p{L}]+(?:['’\-‑–][\p{L}]+)*\b"
            Return Regex.Matches(selectedText, pattern).Count

        Catch ex As System.Exception  ' Explicitly referencing System.Exception per your guideline
            Return 0
        End Try
    End Function

    ''' <summary>
    ''' Shows an interactive "Review changes" dialog comparing the original selection and the
    ''' LLM corrected text. The user can accept/reject individual word-level changes. The
    ''' reviewed result is appended at the end of the current email body, below a
    ''' "REVIEWED:" marker, similar to how DiffW (method 3) shows its markup window after
    ''' the corrected text has already been inserted.
    ''' </summary>
    Private Sub ReviewChangesAndInsertAtEnd(originalText As String, suggestedText As String)

        If String.IsNullOrEmpty(originalText) AndAlso String.IsNullOrEmpty(suggestedText) Then Return

        Dim reviewed As String = String.Empty
        Dim originalForReview As String = If(originalText, String.Empty)
        Dim suggestedForReview As String = If(suggestedText, String.Empty)
        Dim trailingSpaces As String = ""
        Dim ignoredSuggestedSpaces As String = ""

        StripTrailingSpaces(originalForReview, originalForReview, trailingSpaces)
        StripTrailingSpaces(suggestedForReview, suggestedForReview, ignoredSuggestedSpaces)

        Using dlg As New ReviewChangesDialog(originalForReview, suggestedForReview)
            Dim __safeDialogOwner983 As System.Windows.Forms.IWin32Window = SharedLibrary.SharedLibrary.SharedMethods.ResolveSameThreadDialogOwner()
            Dim res As DialogResult = If(__safeDialogOwner983 IsNot Nothing, dlg.ShowDialog(__safeDialogOwner983), dlg.ShowDialog())
            If res <> DialogResult.OK Then Return
            reviewed = ReapplyTrailingSpaces(If(dlg.ReviewedText, String.Empty), trailingSpaces)
        End Using

        If String.IsNullOrWhiteSpace(reviewed) Then Return

        Dim inspector As Microsoft.Office.Interop.Outlook.Inspector = Nothing
        Dim wordDoc As Microsoft.Office.Interop.Word.Document = Nothing

        Try
            inspector = ComRetry(Function() TryCast(Globals.ThisAddIn.Application.ActiveInspector,
                                                    Microsoft.Office.Interop.Outlook.Inspector))
            If inspector Is Nothing Then Return

            wordDoc = ComRetry(Function() TryCast(inspector.WordEditor,
                                                  Microsoft.Office.Interop.Word.Document))
            If wordDoc Is Nothing Then Return

            Dim app As Microsoft.Office.Interop.Word.Application = wordDoc.Application
            Dim oldScreen As Boolean = app.ScreenUpdating
            app.ScreenUpdating = False

            Try
                ' Append at the end of the body (after the already-inserted corrected text)
                Dim endRange As Microsoft.Office.Interop.Word.Range = wordDoc.Content
                endRange.Collapse(Microsoft.Office.Interop.Word.WdCollapseDirection.wdCollapseEnd)

                Dim headerText As String = vbCrLf & vbCrLf & "REVIEWED:" & vbCrLf
                endRange.InsertAfter(headerText & reviewed & vbCrLf)

                ' Position selection at end so the user immediately sees the reviewed block
                Dim sel As Microsoft.Office.Interop.Word.Selection = app.Selection
                sel.SetRange(endRange.End, endRange.End)

            Finally
                app.ScreenUpdating = oldScreen
            End Try

        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error in ReviewChangesAndInsertAtEnd: " & ex.Message, "Error")
        Finally
            If wordDoc IsNot Nothing Then
                Marshal.ReleaseComObject(wordDoc)
                wordDoc = Nothing
            End If
            If inspector IsNot Nothing Then
                Marshal.ReleaseComObject(inspector)
                inspector = Nothing
            End If
        End Try
    End Sub

End Class
