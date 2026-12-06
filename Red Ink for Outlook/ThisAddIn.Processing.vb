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
'   - Transformation Layer: `ConvertRangeToMarkdown`, `ReplaceWithinRange`, and
'     related helpers rewrite formatted Word content into Markdown-compatible text.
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
    ''' accepts revisions, and pastes the result into the active Outlook compose window.
    ''' </summary>
    Private Sub CompareAndInsertTextCompareDocs(input1 As String, input2 As String, Optional comparisonFile As System.String = Nothing)

        Dim splash As New SplashScreen("Creating markup using the Word compare functionality (ignore any flickering and press 'No' if prompted) ...")
        splash.Show()
        splash.Refresh()
        Dim wordApp As Microsoft.Office.Interop.Word.Application = Nothing
        Dim inspector As Microsoft.Office.Interop.Outlook.Inspector = Nothing
        Try
            Dim wordDoc As Microsoft.Office.Interop.Word.Document = Nothing
            If comparisonFile Is Nothing Then
                inspector = ComRetry(Function() Globals.ThisAddIn.Application.ActiveInspector())
                If inspector Is Nothing Then
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error in CompareAndInsertTextCompareDocs: No active inspector.", "Error")
                    Return
                End If
                Dim current As System.Object = Nothing
                Try
                    current = ComRetry(Function() inspector.CurrentItem)
                Catch ex As System.Runtime.InteropServices.COMException
                    System.Diagnostics.Trace.TraceWarning("Could not read the comparison inspector. {0}", ex.Message)
                End Try
                If Not TypeOf current Is Microsoft.Office.Interop.Outlook.MailItem Then
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error in CompareAndInsertTextCompareDocs: No active email item.", "Error")
                    Return
                End If
                wordDoc = DirectCast(ComRetry(Function() inspector.WordEditor), Microsoft.Office.Interop.Word.Document)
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
                compareResult.Content.Copy()
                wordDoc.Application.Selection.PasteAndFormat(WdRecoveryType.wdFormatOriginalFormatting)
            Else
                compareResult.SaveAs2(comparisonFile, Microsoft.Office.Interop.Word.WdSaveFormat.wdFormatRTF, AddToRecentFiles:=False)
            End If

        Catch ex As System.Exception
            If comparisonFile IsNot Nothing Then Throw
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error in CompareAndInsertTextCompareDocs: " & ex.Message, "Error")

        Finally
            Try
                If wordApp IsNot Nothing Then wordApp.Quit(Microsoft.Office.Interop.Word.WdSaveOptions.wdDoNotSaveChanges)
            Catch ex As System.Exception
                System.Diagnostics.Trace.TraceWarning("Could not close the Word comparison session. {0}", ex.Message)
            Finally
                If inspector IsNot Nothing Then System.Runtime.InteropServices.Marshal.ReleaseComObject(inspector)
                splash.Close()
            End Try

        End Try
    End Sub

    ''' <summary>
    ''' Produces an inline word-level diff between two texts using DiffPlex, encodes changes with custom pseudo tags,
    ''' normalizes line break markers, and inserts or displays formatted result.
    ''' </summary>
    Private Sub CompareAndInsertText(text1 As String, text2 As String, Optional ShowInWindow As Boolean = False, Optional TextforWindow As String = "A text with these changes will be inserted ('Esc' to abort):", Optional DoNotWait As Boolean = False)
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
            InsertFormattedTextFast(sText)
        Else
            Dim htmlContent As String = ConvertMarkupToRTF(TextforWindow & "\r\r" & sText)
            System.Threading.Tasks.Task.Run(Sub()
                                                ShowRTFCustomMessageBox(htmlContent, RestoreWindow:=True)
                                            End Sub)
        End If

    End Sub

    Private Shared Function ShouldExpandRangeToIncludeOwnParagraphMark(rng As Word.Range) As Boolean
        If rng Is Nothing Then Return False
        If rng.End >= rng.Document.Content.End - 1 Then Return False
        If rng.End <= rng.Start Then Return False

        Try
            Dim lastIncludedChar As String = rng.Document.Range(rng.End - 1, rng.End).Text
            If lastIncludedChar = vbCr OrElse lastIncludedChar = vbLf Then
                Return False
            End If

            Dim nextChar As String = rng.Document.Range(rng.End, rng.End + 1).Text
            Return nextChar = vbCr OrElse nextChar = vbLf
        Catch
            Return False
        End Try
    End Function

    ''' <summary>
    ''' Converts Word paragraphs and character formatting in a range to Markdown equivalents (headings, lists, bold, italic, underline via HTML <u>, strikethrough).
    ''' </summary>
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

    ''' <summary>
    ''' Converts Word paragraphs and character formatting in a range to Markdown equivalents
    ''' while normalizing Word list numbering to Markdown-safe markers.
    ''' </summary>
    Private Shared Sub ConvertRangeToMarkdown(WorkingRange As Microsoft.Office.Interop.Word.Range)

        Dim rng As Microsoft.Office.Interop.Word.Range = WorkingRange.Duplicate
        Dim expandedEndForParagraphMark As System.Boolean = False

        If ShouldExpandRangeToIncludeOwnParagraphMark(rng) Then
            rng.End = rng.End + 1
            expandedEndForParagraphMark = True
        End If

        Dim doc As Microsoft.Office.Interop.Word.Document = rng.Document
        ' Keep a live end marker. Removing Word numbering and inserting Markdown prefixes
        ' changes character positions; a fixed integer boundary can therefore skip later
        ' paragraphs in the same selection. Word Range positions track those edits.
        Dim logicalEndMarker As Microsoft.Office.Interop.Word.Range = doc.Range(rng.End, rng.End)
        Dim listBlockBaseLevel As System.Int32 = 0
        Dim previousNormalizedLevel As System.Int32 = 0

        ' 0) Headings & lists
        For Each para As Microsoft.Office.Interop.Word.Paragraph In rng.Paragraphs
            If para.Range.Start >= logicalEndMarker.Start Then Continue For

            Dim styleName As System.String = CType(para.Style, Microsoft.Office.Interop.Word.Style).NameLocal

            Select Case styleName
                Case doc.Styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleTitle).NameLocal
                    para.Range.InsertBefore("# ")
                Case doc.Styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleHeading1).NameLocal
                    para.Range.InsertBefore("# ")
                Case doc.Styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleHeading2).NameLocal
                    para.Range.InsertBefore("## ")
                Case doc.Styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleHeading3).NameLocal
                    para.Range.InsertBefore("### ")
                Case doc.Styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleHeading4).NameLocal
                    para.Range.InsertBefore("#### ")
                Case doc.Styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleHeading5).NameLocal
                    para.Range.InsertBefore("##### ")
                Case doc.Styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleHeading6).NameLocal
                    para.Range.InsertBefore("###### ")
            End Select

            Try
                Dim listFormat As Microsoft.Office.Interop.Word.ListFormat = para.Range.ListFormat
                If listFormat.ListType <> Microsoft.Office.Interop.Word.WdListType.wdListNoNumbering Then
                    Dim originalLevel As System.Int32 = System.Math.Max(1, listFormat.ListLevelNumber)
                    Dim listType As Microsoft.Office.Interop.Word.WdListType = listFormat.ListType
                    Dim listString As System.String = If(listFormat.ListString, "").Trim()

                    If listBlockBaseLevel <= 0 Then
                        listBlockBaseLevel = originalLevel
                        previousNormalizedLevel = 0
                    ElseIf originalLevel < listBlockBaseLevel Then
                        ' The selection may begin inside a nested list and later reach a
                        ' shallower source level. From that point onward, use the newly visible
                        ' shallower level as the relative base; do not keep flattening its children.
                        listBlockBaseLevel = originalLevel
                    End If

                    Dim prefix As System.String =
                        BuildMarkdownListPrefix(
                            IsOrderedWordList(listFormat, listType, listString),
                            originalLevel,
                            listBlockBaseLevel,
                            previousNormalizedLevel)

                    Dim leadingSpaces As System.Int32 = 0
                    While leadingSpaces < prefix.Length AndAlso prefix(leadingSpaces) = " "c
                        leadingSpaces += 1
                    End While
                    previousNormalizedLevel = (leadingSpaces \ 4) + 1

                    listFormat.RemoveNumbers()

                    Dim insertRange As Microsoft.Office.Interop.Word.Range = para.Range.Duplicate()
                    insertRange.Collapse(Microsoft.Office.Interop.Word.WdCollapseDirection.wdCollapseStart)
                    insertRange.InsertBefore(prefix)

                    Dim prefixRange As Microsoft.Office.Interop.Word.Range = insertRange.Duplicate
                    prefixRange.End = prefixRange.Start + prefix.Length
                    prefixRange.Font.Reset()
                Else
                    listBlockBaseLevel = 0
                    previousNormalizedLevel = 0
                End If
            Catch ex As System.Exception
                listBlockBaseLevel = 0
                previousNormalizedLevel = 0
                System.Diagnostics.Debug.WriteLine("Error during list conversion: " & ex.ToString())
            End Try
        Next

        ' 1) Bold + Italic (Paragraph)
        ReplaceWithinRange(rng,
                        Sub(f)
                            f.Font.Bold = True
                            f.Font.Italic = True
                            f.Font.Underline = Microsoft.Office.Interop.Word.WdUnderline.wdUnderlineNone
                            f.Text = "(*)^13"
                            f.MatchWildcards = True
                        End Sub,
                        "***\1***^13",
                        Sub(rep)
                            rep.Bold = False
                            rep.Italic = False
                        End Sub)

        ' 2) Bold + Italic (Inline)
        ReplaceWithinRange(rng,
                        Sub(f)
                            f.Font.Bold = True
                            f.Font.Italic = True
                            f.Font.Underline = Microsoft.Office.Interop.Word.WdUnderline.wdUnderlineNone
                            f.Text = ""
                            f.MatchWildcards = False
                        End Sub,
                        "***^&***",
                        Sub(rep)
                            rep.Bold = False
                            rep.Italic = False
                        End Sub)

        ' 3) Bold only (Paragraph)
        ReplaceWithinRange(rng,
                        Sub(f)
                            f.Font.Bold = True
                            f.Text = "(*)^13"
                            f.MatchWildcards = True
                        End Sub,
                        "**\1**^13",
                        Sub(rep)
                            rep.Bold = False
                        End Sub)

        ' 4) Bold only (Inline)
        ReplaceWithinRange(rng,
                        Sub(f)
                            f.Font.Bold = True
                            f.Text = ""
                            f.MatchWildcards = False
                        End Sub,
                        "**^&**",
                        Sub(rep)
                            rep.Bold = False
                        End Sub)

        ' 5) Italic only (Paragraph)
        ReplaceWithinRange(rng,
                        Sub(f)
                            f.Font.Italic = True
                            f.Text = "(*)^13"
                            f.MatchWildcards = True
                        End Sub,
                        "*\1*^13",
                        Sub(rep)
                            rep.Italic = False
                        End Sub)

        ' 6) Italic only (Inline)
        ReplaceWithinRange(rng,
                        Sub(f)
                            f.Font.Italic = True
                            f.Text = ""
                            f.MatchWildcards = False
                        End Sub,
                        "*^&*",
                        Sub(rep)
                            rep.Italic = False
                        End Sub)

        ' 7) Underline (Paragraph)
        ReplaceWithinRange(rng,
                        Sub(f)
                            f.Font.Underline = Microsoft.Office.Interop.Word.WdUnderline.wdUnderlineSingle
                            f.Text = "(*)^13"
                            f.MatchWildcards = True
                        End Sub,
                        "<u>\1</u>^13",
                        Sub(rep)
                            rep.Underline = Microsoft.Office.Interop.Word.WdUnderline.wdUnderlineNone
                        End Sub)

        ' 8) Underline (Inline)
        ReplaceWithinRange(rng,
                        Sub(f)
                            f.Font.Underline = Microsoft.Office.Interop.Word.WdUnderline.wdUnderlineSingle
                            f.Text = ""
                            f.MatchWildcards = False
                        End Sub,
                        "<u>^&</u>",
                        Sub(rep)
                            rep.Underline = Microsoft.Office.Interop.Word.WdUnderline.wdUnderlineNone
                        End Sub)

        ' 9) Strikethrough (Paragraph)
        ReplaceWithinRange(rng,
                        Sub(f)
                            f.Font.StrikeThrough = True
                            f.Text = "(*)^13"
                            f.MatchWildcards = True
                        End Sub,
                        "~~\1~~^13",
                        Sub(rep)
                            rep.StrikeThrough = False
                        End Sub)

        '10) Strikethrough (Inline)
        ReplaceWithinRange(rng,
                        Sub(f)
                            f.Font.StrikeThrough = True
                            f.Text = ""
                            f.MatchWildcards = False
                        End Sub,
                        "~~^&~~",
                        Sub(rep)
                            rep.StrikeThrough = False
                        End Sub)

        RemoveEmptyMarkdownFormattingMarkers(rng)

        If expandedEndForParagraphMark AndAlso rng.End > rng.Start Then
            rng.End = rng.End - 1
        End If

        rng.Select()
    End Sub


    Private Shared Sub RemoveEmptyMarkdownFormattingMarkers(rng As Word.Range)
        If rng Is Nothing Then Return

        Dim originalStart As Integer = rng.Start
        Dim text As String = rng.Text

        If String.IsNullOrEmpty(text) Then Return

        Dim cleaned As String = CleanMarkdownTextForLlm(text)

        If cleaned = text Then Return

        rng.Text = cleaned
        rng.SetRange(originalStart, originalStart + cleaned.Length)
    End Sub

    Private Shared Function CleanMarkdownTextForLlm(text As String) As String
        If String.IsNullOrEmpty(text) Then Return text

        Dim newline As String = vbCrLf
        If text.Contains(vbCrLf) Then
            newline = vbCrLf
        ElseIf text.Contains(vbCr) Then
            newline = vbCr
        ElseIf text.Contains(vbLf) Then
            newline = vbLf
        End If

        Dim normalized As String = text.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf)
        Dim lines As String() = normalized.Split(ControlChars.Lf)

        For i As Integer = 0 To lines.Length - 1
            Dim line As String = lines(i)
            Dim trimmed As String = line.Trim()
            Dim compact As String = Regex.Replace(trimmed, "[ \t]", "")

            ' Remove lines that contain only generated Markdown markers.
            ' Examples:
            '   *
            '   **
            '   ***
            '   ****
            '   *** ***
            '   ~~~~
            '   <u></u>
            If Regex.IsMatch(compact, "^(?:\*{1,12}|~{2,12}|<u></u>)$", RegexOptions.IgnoreCase) Then
                lines(i) = ""
                Continue For
            End If

            ' Remove generated empty bold/bold+italic/strike marker runs at line end.
            ' Examples:
            '   Text****
            '   Text******
            '   Text~~~~
            line = Regex.Replace(line, "(\S)(?:\*{4,12}|~{4,12})([ \t]*)$", "$1$2")

            lines(i) = line
        Next

        ' Move whitespace captured inside Word formatting runs outside Markdown markers.
        ' E.g. "long-awaited** new Pro model**" -> "long-awaited **new Pro model**".
        ' The shared HTML insertion path applies the same rule to model output.
        Return Global.SharedLibrary.SharedLibrary.SharedMethods.NormalizeMarkdownEmphasisWhitespace(
            String.Join(newline, lines))
    End Function



    ''' <summary>
    ''' Performs iterative find/replace operations within a constrained range; prevents replacements from exceeding original bounds.
    ''' </summary>
    Private Shared Sub ReplaceWithinRange(
    ByVal rng As Word.Range,
    ByVal configureFind As Action(Of Word.Find),
    ByVal replacementText As String,
    ByVal tweakReplacement As Action(Of Word.Font))

        Dim doc As Word.Document = rng.Document
        Dim originalStart As Long = rng.Start
        Dim originalEnd As Long = rng.End
        Dim currentPosition As Long = originalStart

        Do
            ' Create a range from current position to the end of the original range
            Dim searchRange As Word.Range = doc.Range(currentPosition, originalEnd)
            Dim f As Word.Find = searchRange.Find

            Debug.WriteLine($"Searchrange = '{searchRange.Text}'")

            f.ClearFormatting()
            f.Replacement.ClearFormatting()

            configureFind(f)
            f.Replacement.Text = replacementText
            tweakReplacement(f.Replacement.Font)

            f.Forward = True
            f.Wrap = Word.WdFindWrap.wdFindStop
            f.Format = True

            ' If no more matches, exit
            If Not f.Execute(Replace:=Word.WdReplace.wdReplaceOne) Then Exit Do

            Debug.WriteLine($"Searchrange = '{searchRange.Text}' (after change)")

            ' Replacement grows the live selection range together with the text.
            ' Compare against that updated boundary, not the pre-replacement end.
            If searchRange.Start < currentPosition OrElse searchRange.End > rng.End Then
                Debug.WriteLine("Went too far!")
                doc.Undo()
                Exit Do
            End If

            ' Continue from end of this match
            currentPosition = searchRange.End
            originalEnd = rng.End

        Loop While currentPosition < originalEnd

        rng.SetRange(originalStart, originalEnd)
    End Sub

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
    Private Sub InsertFormattedTextFast(ByVal inputText As String)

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

        ' 2. Get the current Outlook inspector / Word selection
        Dim inspector As Microsoft.Office.Interop.Outlook.Inspector =
        ComRetry(Function() TryCast(Globals.ThisAddIn.Application.ActiveInspector,
                Microsoft.Office.Interop.Outlook.Inspector))

        If inspector Is Nothing Then
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("No open mail item found.", "InsertFormattedTextFast")
            Exit Sub
        End If

        Dim wordDoc As Microsoft.Office.Interop.Word.Document =
        ComRetry(Function() TryCast(inspector.WordEditor,
                Microsoft.Office.Interop.Word.Document))

        If wordDoc Is Nothing Then
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Unable to access the Word editor.", "InsertFormattedTextFast")
            Exit Sub
        End If

        Dim app As Microsoft.Office.Interop.Word.Application = wordDoc.Application
        Dim selRange As Microsoft.Office.Interop.Word.Range = app.Selection.Range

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

            ' 4. Clean up COM objects in reverse order of creation
            If selRange IsNot Nothing Then
                System.Runtime.InteropServices.Marshal.ReleaseComObject(selRange)
                selRange = Nothing
            End If
            If wordDoc IsNot Nothing Then
                System.Runtime.InteropServices.Marshal.ReleaseComObject(wordDoc)
                wordDoc = Nothing
            End If
            If inspector IsNot Nothing Then
                System.Runtime.InteropServices.Marshal.ReleaseComObject(inspector)
                inspector = Nothing
            End If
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
