' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: Form1.NativeFormatting.vb
' Purpose: Parse native insertion formats and place paragraphs around headings.
' Architecture: Share one insertion contract across cursor, search and pinned
'   batch edits. Map visible text back to Word positions before applying styles.
' =============================================================================

Option Strict On
Option Explicit On
Option Infer On

Partial Public Class frmAIChat
    Private Const NativeFormattingGuidance As System.String =
        " WORD NATIVE FORMATTING EXTENSION V2. This extends and supersedes earlier field lists and insertion formatting advice. " &
        "For existing text use op=format with exact search and occurrence, or target=selection for the entire nonempty editable selection, or a valid recent change. Never retype unchanged text just to restyle it. " &
        "For removing highlighting from ALL plain-text numbered cross-references, issue ONE format command per literal label in the editable text. " &
        "Use reference_label instead of search, target, part or occurrence. Supply the exact label WITHOUT the number. " &
        "Example for all yellow references labelled Section followed by a number: {""op"":""format"",""reference_label"":""Section"",""match_format"":{""highlight"":""yellow""},""format"":{""highlight"":""none""}}. " &
        "This selector covers all repetitions, including wrapped and split highlights, in body text outside headings and protected fields. Never enumerate each number for such requests. " &
        "Only use it for a requested full series with the same label. For a particular reference or other text use the exact search phrase and occurrence or max_matches. " &
        "Highlight colours are absent from plain document text. Always put the requested colour in match_format.highlight, or true only for any colour. Never replace the text to clear a highlight. " &
        "To style part of an expression set search to the full exact expression, and part to the exact unique substring to style inside that match. " &
        "Use a separate scoped command per expression. Never count isolated repeated characters across the document. For a repeated part use a shorter unambiguous enclosing search. " &
        "Use only character properties with part. Do not emit empty format or match_format objects. " &
        "For format and match_format also accept boolean strikethrough, superscript and subscript and builtin_style title, subtitle, bodytext or heading1 through heading9. Use false to remove a character attribute. Keep unrelated properties absent. Use paragraph properties only on paragraphs fully inside the editable scope. " &
        "For insert, insert_before and insert_after put the desired format directly on the command. It applies only to the new content at every matched location. Use plain text with native formatting, without Markdown markers. " &
        "For a bullet or numbered list use ONE insertion with items (one plain string per paragraph) and format.list_type bullet or number. Never send separate inserts per item, Markdown markers or a literal bullet. " &
        "Every generated item must be finished content. For arguments state concrete reasons and consequences. No fill-in instructions, placeholder labels or outline slots unless the user explicitly requests a template. " &
        "Respect exact user-supplied items. Use the conversation and document for the topic. If neither supplies a topic and the request allows an illustrative example, choose one coherent everyday topic and write substantive points. Never invent case-specific facts. If essential facts are required, ask first without commands. " &
        "For mixed emphasis use a single runs array with paragraph breaks between items and the same list format. " &
        "For mixed emphasis replace text with runs, an ordered array of objects with text and optional character-only format. Preserve spaces inside runs. Example {""op"":""insert"",""runs"":[{""text"":""Note: "",""format"":{""bold"":true}},{""text"":""Details."",""format"":{""bold"":false}}]}. " &
        "For a new paragraph use as_paragraph=true without extra outer breaks. Paragraph styles, spacing, alignment and lists need their own paragraph. " &
        "For normal prose after a title or between sections set paragraph_role=body on insert, insert_before or insert_after. This implies a separate paragraph. Word resolves the document's body style locally. " &
        "Use this even for a custom title or when inserting at the caret. Do not guess a style, hard-code Normal, copy heading formatting or replace the title to add prose. Specify a named or built-in paragraph style only if explicitly requested. Omit paragraph_role for inline additions or new headings. " &
        "For standalone content before or immediately below a native title or heading use insert_before or insert_after with anchor_scope=heading and one exact distinctive search in its text, excluding automatic numbering and the final paragraph mark. " &
        "Count occurrence among matching headings only, excluding generated tables of contents. For custom titles or if the heading level is unknown, use anchor_scope=paragraph and an exact unique anchor. Both scopes imply as_paragraph=true. " &
        "Example {""op"":""insert_after"",""search"":""Scope"",""anchor_scope"":""heading"",""paragraph_role"":""body"",""occurrence"":1,""text"":""New paragraph."",""format"":{""italic"":true}}. " &
        "For inline edits keep ordinary text anchors. Preserve existing command, scope and note safeguards."

    ' A visible reference is a phrase, not necessarily one Word highlight run.
    ' A screen wrap adds no character. Keep manual line breaks inside a phrase
    ' but never cross a paragraph, cell, field, note, or inline object.
    Private Const InlineSpace As System.String = "[\p{Zs}\t\x0B]+"

    Private Shared Function HighlightOnly(spec As ParsedCommandFormat) As System.Boolean
        If spec Is Nothing OrElse System.String.IsNullOrEmpty(spec.Highlight) Then Return False
        Dim singleSetting As New ParsedCommandFormat With {.Highlight = spec.Highlight}
        Return System.String.Equals(spec.GetDuplicateKey(), singleSetting.GetDuplicateKey(), System.StringComparison.Ordinal)
    End Function

    Private Shared Function ClearsTextHighlight(pc As ParsedCommand) As System.Boolean
        Return pc.Command = "format" AndAlso Not pc.IsLegacyCommand AndAlso
            System.String.IsNullOrEmpty(pc.Target) AndAlso System.String.IsNullOrEmpty(pc.FormatPart) AndAlso
            Not System.String.IsNullOrWhiteSpace(pc.Argument1) AndAlso Not HasNoteSyntax(pc.Argument1) AndAlso
            Not HasChatCellToken(pc.Argument1) AndAlso Not ThisAddIn.ContainsChatWordStructure(pc.Argument1) AndAlso
            Not pc.Argument1.Contains(Microsoft.VisualBasic.vbCr) AndAlso Not pc.Argument1.Contains(Microsoft.VisualBasic.vbLf) AndAlso
            HighlightOnly(pc.FormatSpec) AndAlso pc.FormatSpec.Highlight = "none" AndAlso
            (pc.MatchFormatSpec Is Nothing OrElse (HighlightOnly(pc.MatchFormatSpec) AndAlso pc.MatchFormatSpec.Highlight <> "none"))
    End Function

    Private Function ParseReferenceHighlight(item As Newtonsoft.Json.Linq.JObject, ordinal As System.Int32) As ParsedCommand
        ValidateJsonProperties(item, $"Word command #{ordinal}", "op", "reference_label", "referenceLabel", "format", "match_format")
        Dim snake = item.GetValue("reference_label", System.StringComparison.OrdinalIgnoreCase)
        Dim camel = item.GetValue("referenceLabel", System.StringComparison.OrdinalIgnoreCase)
        If snake IsNot Nothing AndAlso camel IsNot Nothing Then Throw New System.InvalidOperationException("Conflicting reference labels.")
        Dim name As System.String = GetRequiredJsonString(item, If(snake Is Nothing, "referenceLabel", "reference_label"), ordinal).Trim()
        Dim pc As New ParsedCommand With {.Command = "format", .NumberedReferences = True, .Argument1 = name,
            .FormatSpec = ParseJsonFormatSpec(item, ordinal), .MatchFormatSpec = ParseJsonMatchFormatSpec(item, ordinal)}
        If name.Length > 100 OrElse Not System.Text.RegularExpressions.Regex.IsMatch(name, "\A[\p{L}§¶][\p{L}\p{M}\p{Zs}.’'§¶\-]*\z") OrElse
           pc.MatchFormatSpec Is Nothing OrElse Not ClearsTextHighlight(pc) Then
            Throw New System.InvalidOperationException("Numbered references require a literal label, a highlight filter and highlight removal only.")
        End If
        Return pc
    End Function

    Private Shared Function HighlightExpression(pc As ParsedCommand) As System.Text.RegularExpressions.Regex
        Dim words As System.String() = System.Text.RegularExpressions.Regex.Split(pc.Argument1, InlineSpace)
        For i As System.Int32 = 0 To words.Length - 1
            words(i) = System.Text.RegularExpressions.Regex.Escape(words(i))
        Next
        Dim expression As System.String = System.String.Join(InlineSpace, words)
        ' Use complete identifiers. A short decimal must not select the
        ' start of a longer number or of a dotted subsection.
        Const boundary As System.String = "(?![\p{L}\p{M}\p{Nd}_]|[.,/]\p{Nd})"
        If pc.NumberedReferences Then
            expression = "(?<![\p{L}\p{M}\p{Nd}_])" & expression & InlineSpace &
                "(?>\p{Nd}+(?:\.\p{Nd}+)*\p{L}?)" & boundary
        Else
            If System.Char.IsDigit(pc.Argument1, 0) Then expression = "(?<!\p{Nd})(?<!\p{Nd}[.,/])" & expression
            If System.Char.IsDigit(pc.Argument1, pc.Argument1.Length - 1) Then
                If System.Char.IsLetter(pc.Argument1, 0) Then expression = "(?<![\p{L}\p{M}\p{Nd}_])" & expression
                expression &= boundary
            End If
        End If
        Return New System.Text.RegularExpressions.Regex(expression, System.Text.RegularExpressions.RegexOptions.IgnoreCase Or
            System.Text.RegularExpressions.RegexOptions.CultureInvariant, System.TimeSpan.FromSeconds(2))
    End Function

    Private NotInheritable Class HighlightHit
        Friend First As System.Int32
        Friend Finish As System.Int32
        Friend Original As System.String
        Friend ReadOnly Runs As New System.Collections.Generic.List(Of (First As System.Int32, Finish As System.Int32, Color As System.Int32))()
    End Class

    Private NotInheritable Class HighlightPlan
        Friend ReadOnly Hits As New System.Collections.Generic.List(Of HighlightHit)()
        Friend Eligible As System.Int32
        Friend Excluded As System.Int32
        Friend Issue As System.String
    End Class

    ' Split mixed ranges only. Coalesce adjacent fragments so a single
    ' uncoloured space requires two writes, independent of the word lengths.
    Private Shared Sub ReadHighlightRuns(probe As Microsoft.Office.Interop.Word.Range, hit As HighlightHit,
        first As System.Int32, finish As System.Int32, wanted As System.Int32)
        probe.SetRange((first), (finish))
        If probe.Start <> first OrElse probe.End <> finish Then Throw New System.IO.InvalidDataException()
        Dim actual As System.Int32 = CInt(probe.HighlightColorIndex)
        If actual = CInt(Microsoft.Office.Interop.Word.WdConstants.wdUndefined) Then
            Dim cut As System.Int32 = first + (finish - first) \ 2
            If System.Char.IsLowSurrogate(hit.Original(cut - hit.First)) Then cut = If(cut + 1 < finish, cut + 1, cut - 1)
            If cut <= first Then Throw New System.IO.InvalidDataException()
            ReadHighlightRuns(probe, hit, first, cut, wanted)
            ReadHighlightRuns(probe, hit, cut, finish, wanted)
        ElseIf actual <> CInt(Microsoft.Office.Interop.Word.WdColorIndex.wdNoHighlight) AndAlso (wanted = -1 OrElse wanted = actual) Then
            Dim i As System.Int32 = hit.Runs.Count - 1
            If i >= 0 AndAlso hit.Runs(i).Finish = first AndAlso hit.Runs(i).Color = actual Then
                ' Do not merge back into a range which Word itself reports as mixed.
                Dim mergedStart As System.Int32 = hit.Runs(i).First
                probe.SetRange((mergedStart), (finish))
                If probe.Start = mergedStart AndAlso probe.End = finish AndAlso CInt(probe.HighlightColorIndex) = actual Then
                    hit.Runs(i) = (mergedStart, finish, actual)
                    Return
                End If
            End If
            hit.Runs.Add((first, finish, actual))
        End If
    End Sub

    Private Function PlainHighlightHit(r As Microsoft.Office.Interop.Word.Range, doc As Microsoft.Office.Interop.Word.Document,
            hit As HighlightHit, numbered As System.Boolean) As System.Boolean
        If r.Start <> hit.First OrElse r.End <> hit.Finish OrElse r.End - r.Start <> hit.Original.Length OrElse
           r.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory OrElse
           Not System.String.Equals(r.Text, hit.Original, System.StringComparison.Ordinal) OrElse
           IsInsideToc(r, doc) OrElse ThisAddIn.TouchesReferenceField(r) OrElse
           ThisAddIn.HasChatInlineObject(r) OrElse HasNativeNote(r) Then Return False
        If numbered AndAlso IsHeadingParagraph(r.Paragraphs(1)) Then Return False
        Dim control As Microsoft.Office.Interop.Word.ContentControl = r.ParentContentControl
        Return control Is Nothing OrElse Not control.LockContents
    End Function

    Private Function PlanHighlightRemoval(pc As ParsedCommand, area As Microsoft.Office.Interop.Word.Range,
        map As ThisAddIn.ChatNoteProjection) As HighlightPlan
        Dim plan As New HighlightPlan()
        Dim wanted As System.Int32 = -1
        If pc.MatchFormatSpec IsNot Nothing AndAlso pc.MatchFormatSpec.Highlight <> "any" Then
            Dim color As Microsoft.Office.Interop.Word.WdColorIndex
            If Not TryGetHighlightColorIndex(pc.MatchFormatSpec.Highlight, color) Then Throw New System.IO.InvalidDataException()
            wanted = CInt(color)
        End If
        Dim doc As Microsoft.Office.Interop.Word.Document = area.Document
        Dim limit As System.Int32 = If(pc.NumberedReferences, System.Int32.MaxValue, 1)
        Dim probe As Microsoft.Office.Interop.Word.Range = area.Duplicate
        Try
            For Each occurrence As System.Text.RegularExpressions.Match In HighlightExpression(pc).Matches(map.Text)
                If (GetAsyncKeyState(System.Windows.Forms.Keys.Escape) And &H8000) <> 0 Then
                    _chatBatchCancelled = True
                    Throw New System.OperationCanceledException()
                End If
                Dim hit As New HighlightHit With {.First = map.Starts(occurrence.Index),
                    .Finish = map.Finishes(occurrence.Index + occurrence.Length - 1), .Original = occurrence.Value}
                If hit.First < area.Start OrElse hit.Finish > area.End OrElse hit.Finish - hit.First <> hit.Original.Length Then
                    plan.Excluded += 1
                    Continue For
                End If
                probe.SetRange((hit.First), (hit.Finish))
                If Not PlainHighlightHit(probe, doc, hit, pc.NumberedReferences) Then
                    plan.Excluded += 1
                    Continue For
                End If
                ReadHighlightRuns(probe, hit, hit.First, hit.Finish, wanted)
                If hit.Runs.Count = 0 AndAlso pc.MatchFormatSpec IsNot Nothing Then Continue For
                plan.Eligible += 1
                If Not IsMatchOrdinalSelected(plan.Eligible, pc.MatchSpec, limit) Then Continue For
                plan.Hits.Add(hit)
                If HasReachedSelectedMatchLimit(plan.Hits.Count, pc.MatchSpec, limit) Then Exit For
            Next
        Finally
            ReleaseWordRange(probe)
        End Try
        Return plan
    End Function

    ' Count each occurrence against the same pre-edit colours. Recounting
    ' after the first removal would skip the next highlighted occurrence.
    Private Sub PrepareHighlightPlans(plans As System.Collections.Generic.Dictionary(Of ParsedCommand, HighlightPlan),
            commands As System.Collections.Generic.List(Of ParsedCommand), index As System.Int32,
            doc As Microsoft.Office.Interop.Word.Document, lower As System.Int32, upper As System.Int32)
        Dim area As Microsoft.Office.Interop.Word.Range = Nothing
        Try
            area = doc.Range((lower), (upper))
            If area.Start <> lower OrElse area.End <> upper OrElse lower >= upper Then Throw New System.IO.InvalidDataException()
            Dim map As ThisAddIn.ChatNoteProjection = ThisAddIn.ReadChatNoteProjection(area)
            For i As System.Int32 = index To commands.Count - 1
                Dim pc As ParsedCommand = commands(i)
                If Not ClearsTextHighlight(pc) OrElse _chatBatchCancelled Then Exit For
                Try
                    plans(pc) = PlanHighlightRemoval(pc, area, map)
                Catch ex As System.Exception
                    TraceWordPlan($"Could not bind highlight removal #{pc.PlanNumber} - " & ex.GetType().Name)
                    plans(pc) = New HighlightPlan With {.Issue = "Word could not identify the original highlighted text safely."}
                End Try
            Next
        Finally
            ReleaseWordRange(area)
        End Try
    End Sub

    Private Function RemovePlannedHighlights(plans As System.Collections.Generic.Dictionary(Of ParsedCommand, HighlightPlan),
            commands As System.Collections.Generic.List(Of ParsedCommand), index As System.Int32,
            doc As Microsoft.Office.Interop.Word.Document, lower As System.Int32, upper As System.Int32) As System.Boolean
        _formatTargetIssue = ""
        Dim pc As ParsedCommand = commands(index)
        Dim changed As System.Int32 = 0
        Dim cleared As System.Int32 = 0
        Dim plan As HighlightPlan = Nothing
        Dim probe As Microsoft.Office.Interop.Word.Range = Nothing
        Try
            If Not plans.TryGetValue(pc, plan) Then
                PrepareHighlightPlans(plans, commands, index, doc, lower, upper)
                plan = plans(pc)
            End If
            If _chatBatchCancelled Then Return False
            If plan.Hits.Count = 0 Then
                _formatTargetIssue = If(plan.Issue, If(plan.Excluded > 0,
                    "The matching text is protected or outside the editable text. No highlighting was changed.",
                    "No matching highlighted text was found in the permitted range."))
                Return False
            End If
            probe = doc.Range((lower), (upper))
            For Each hit As HighlightHit In plan.Hits
                If (GetAsyncKeyState(System.Windows.Forms.Keys.Escape) And &H8000) <> 0 Then
                    _chatBatchCancelled = True
                    _formatTargetIssue = "Highlight removal stopped. Check the remaining matches."
                    Return False
                End If
                If Not IsSameChatWordDocument(doc.Application.ActiveDocument, doc) OrElse hit.First < lower OrElse hit.Finish > upper Then
                    Throw New System.IO.InvalidDataException()
                End If
                probe.SetRange((hit.First), (hit.Finish))
                If Not PlainHighlightHit(probe, doc, hit, pc.NumberedReferences) Then Throw New System.IO.InvalidDataException()
                Dim prior As System.Int32 = cleared
                For Each run As (First As System.Int32, Finish As System.Int32, Color As System.Int32) In hit.Runs
                    probe.SetRange((run.First), (run.Finish))
                    Dim text As System.String = hit.Original.Substring(run.First - hit.First, run.Finish - run.First)
                    If probe.Start <> run.First OrElse probe.End <> run.Finish OrElse
                       Not System.String.Equals(probe.Text, text, System.StringComparison.Ordinal) Then Throw New System.IO.InvalidDataException()
                    Dim current As System.Int32 = CInt(probe.HighlightColorIndex)
                    If current = CInt(Microsoft.Office.Interop.Word.WdColorIndex.wdNoHighlight) Then Continue For
                    If current <> run.Color Then Throw New System.IO.InvalidDataException()
                    _chatFormatWriteAttempted = True
                    probe.HighlightColorIndex = Microsoft.Office.Interop.Word.WdColorIndex.wdNoHighlight
                    If probe.Start <> run.First OrElse probe.End <> run.Finish OrElse
                       probe.HighlightColorIndex <> Microsoft.Office.Interop.Word.WdColorIndex.wdNoHighlight OrElse
                       Not System.String.Equals(probe.Text, text, System.StringComparison.Ordinal) Then Throw New System.IO.InvalidDataException()
                    cleared += 1
                Next
                If cleared > prior Then
                    changed += 1
                    RememberLastActionRange(hit.First, hit.Finish)
                End If
            Next
            Return True
        Catch ex As System.Exception
            TraceWordPlan($"Highlight removal #{pc.PlanNumber} stopped - " & ex.GetType().Name)
            _formatTargetIssue = "Word could not verify the original text and highlight colour. Check the affected passage."
            Return False
        Finally
            ReleaseWordRange(probe)
            TraceWordPlan($"Highlight removal #{pc.PlanNumber} numbered={pc.NumberedReferences} eligible={If(plan Is Nothing, 0, plan.Eligible)} excluded={If(plan Is Nothing, 0, plan.Excluded)} changed={changed} runs={cleared}")
        End Try
    End Function

    Public NotInheritable Class WordTextRun
        Public Property Text As System.String
        Public Property Format As ParsedCommandFormat
    End Class

    Private Shared Sub NormalizeFormatNames(value As Newtonsoft.Json.Linq.JObject)
        If value Is Nothing Then Return
        For Each key As System.String In {"builtin_style", "font_name", "font_size_pt", "font_color", "space_before_pt",
                                         "space_after_pt", "keep_with_next", "keep_together", "page_break_before", "list_type"}
            MoveWordProperty(value, key.Replace("_", ""), key)
        Next
    End Sub

    Private Shared Function SameWordRuns(left As System.Collections.Generic.List(Of WordTextRun),
                                         right As System.Collections.Generic.List(Of WordTextRun)) As System.Boolean
        If left Is Nothing OrElse right Is Nothing Then Return left Is right
        If left.Count <> right.Count Then Return False
        For i As System.Int32 = 0 To left.Count - 1
            If left(i).Text <> right(i).Text OrElse left(i).Format?.GetDuplicateKey() <> right(i).Format?.GetDuplicateKey() Then Return False
        Next
        Return True
    End Function

    Private Shared Function UniqueFormatPart(text As System.String, part As System.String) As System.Int32
        If System.String.IsNullOrWhiteSpace(text) OrElse System.String.IsNullOrWhiteSpace(part) OrElse
            part.Contains(Microsoft.VisualBasic.vbCr) OrElse part.Contains(Microsoft.VisualBasic.vbLf) Then Return -1
        Dim start As System.Int32 = text.IndexOf(part, System.StringComparison.Ordinal)
        If start < 0 OrElse start <> text.LastIndexOf(part, System.StringComparison.Ordinal) Then Return -1
        If System.Char.IsLowSurrogate(text(start)) OrElse System.Char.IsHighSurrogate(text(start + part.Length - 1)) Then Return -1
        Return start
    End Function

    Private Shared Function NarrowFormatRange(area As Microsoft.Office.Interop.Word.Range, enclosing As System.String, part As System.String) As System.Boolean
        Dim offset = UniqueFormatPart(enclosing, part)
        If offset < 0 OrElse area.End - area.Start <> enclosing.Length OrElse
            Not System.String.Equals(ThisAddIn.GetChatVisibleText(area), enclosing, System.StringComparison.Ordinal) Then Return False
        Dim first = area.Start + offset
        area.SetRange(first, first + part.Length)
        Return System.String.Equals(ThisAddIn.GetChatVisibleText(area), part, System.StringComparison.Ordinal) AndAlso
            Not ThisAddIn.TouchesReferenceField(area)
    End Function

    Private Shared Function ParagraphSettings(spec As ParsedCommandFormat, Optional includeNamedStyle As System.Boolean = True) As System.Boolean
        Return spec IsNot Nothing AndAlso (Not System.String.IsNullOrEmpty(spec.BuiltinStyle) OrElse
            (includeNamedStyle AndAlso Not System.String.IsNullOrEmpty(spec.StyleName)) OrElse Not System.String.IsNullOrEmpty(spec.Alignment) OrElse
            Not System.String.IsNullOrEmpty(spec.ListType) OrElse spec.SpaceBeforePt.HasValue OrElse spec.SpaceAfterPt.HasValue OrElse
            spec.KeepTogether.HasValue OrElse spec.KeepWithNext.HasValue OrElse spec.PageBreakBefore.HasValue)
    End Function

    ' Word extends paragraph attributes beyond a partial selection. Only a
    ' character style or direct character settings can stay inside that span.
    Private Shared Function FormatFitsSelection(target As Microsoft.Office.Interop.Word.Range, spec As ParsedCommandFormat,
            first As System.Int32, finish As System.Int32) As System.Boolean
        If target.Start < first OrElse target.End > finish OrElse target.Start >= target.End Then Return False
        If Not ParagraphSettings(spec, includeNamedStyle:=False) Then
            If System.String.IsNullOrEmpty(spec.StyleName) Then Return True
            Dim key As System.Object = spec.StyleName
            If target.Document.Styles(key).Type = Microsoft.Office.Interop.Word.WdStyleType.wdStyleTypeCharacter Then Return True
        End If
        Dim paragraphs As Microsoft.Office.Interop.Word.Paragraphs = target.Paragraphs
        Return paragraphs(1).Range.Start >= first AndAlso paragraphs(paragraphs.Count).Range.End - 1 <= finish
    End Function

    Private Shared Function CreatesList(pc As ParsedCommand) As System.Boolean
        Return pc IsNot Nothing AndAlso (pc.Command = "insert" OrElse pc.Command = "insertbefore" OrElse pc.Command = "insertafter") AndAlso
            (pc.FormatSpec?.ListType = "bullet" OrElse pc.FormatSpec?.ListType = "number")
    End Function

    ' Match a whole missing item or a label followed only by a slot. Ordinary
    ' citations, bracketed terms in prose and user-supplied literals stay intact.
    Private Shared Function ListSlot(line As System.String, request As System.String) As System.Boolean
        Dim item As System.String = line.Trim()
        If item.Length = 0 OrElse request.IndexOf(item, System.StringComparison.Ordinal) >= 0 Then Return False
        Dim start = item.IndexOfAny({"["c, "{"c})
        If start < 0 Then Return item = "..." OrElse item = "…"
        Dim prefix As System.String = item.Substring(0, start).TrimEnd()
        If prefix.Length > 0 AndAlso Not ":–—-：".Contains(prefix.Substring(prefix.Length - 1)) Then Return False
        Dim slot As System.String = item.Substring(start).TrimEnd("."c, ";"c, ","c, "!"c, "?"c).TrimEnd()
        If request.IndexOf(slot, System.StringComparison.Ordinal) >= 0 Then Return False
        Dim closing As System.Char = If(slot.StartsWith("[", System.StringComparison.Ordinal), "]"c, "}"c)
        If slot.Length < 2 OrElse slot(slot.Length - 1) <> closing Then Return False
        Dim content = slot.Substring(1, slot.Length - 2).Trim("["c, "]"c, "{"c, "}"c).Trim()
        If content.IndexOfAny({"["c, "]"c, "{"c, "}"c}) >= 0 Then Return False
        If content.Length = 0 OrElse content = "..." OrElse content = "…" Then Return True
        If Not content.Any(Function(ch) System.Char.IsLetter(ch)) Then Return False
        Return prefix.Length > 0 OrElse content.Any(Function(ch) System.Char.IsWhiteSpace(ch)) OrElse
            slot.StartsWith("{", System.StringComparison.Ordinal) OrElse slot.StartsWith("[[", System.StringComparison.Ordinal) OrElse
            content.All(Function(ch) System.Char.IsLetter(ch))
    End Function

    Private Shared Function CollectListSlots(commands As System.Collections.Generic.List(Of ParsedCommand), request As System.String,
        affected As System.Collections.Generic.List(Of ParsedCommand)) As Newtonsoft.Json.Linq.JObject
        Dim missing As New Newtonsoft.Json.Linq.JObject()
        For Each pc In commands
            If Not CreatesList(pc) Then Continue For
            Dim lines = PayloadText(pc).Split(Microsoft.VisualBasic.ChrW(13))
            Dim rows As New Newtonsoft.Json.Linq.JArray()
            For Each line As System.String In lines
                If ListSlot(line, request) Then
                    rows.Add(New Newtonsoft.Json.Linq.JValue(line))
                Else
                    rows.Add(Newtonsoft.Json.Linq.JValue.CreateNull())
                End If
            Next
            If rows.Any(Function(row) row.Type = Newtonsoft.Json.Linq.JTokenType.String) Then
                missing.Add("L" & affected.Count.ToString(System.Globalization.CultureInfo.InvariantCulture), rows)
                affected.Add(pc)
            End If
        Next
        Return missing
    End Function

    ' The separate drafting request can fill only the missing paragraphs.
    ' Validate every row before touching a command. No anchors, operations,
    ' formatting or other list items can come back through this channel.
    Private Function FillListSlots(missing As Newtonsoft.Json.Linq.JObject, affected As System.Collections.Generic.List(Of ParsedCommand),
                                   result As Newtonsoft.Json.Linq.JObject) As System.Boolean
        If result Is Nothing OrElse result.Count <> missing.Count Then Return False
        Dim ready As New System.Collections.Generic.List(Of System.String)()
        For i As System.Int32 = 0 To affected.Count - 1
            Dim pc = affected(i)
            Dim key = "L" & i.ToString(System.Globalization.CultureInfo.InvariantCulture)
            Dim slots = DirectCast(missing(key), Newtonsoft.Json.Linq.JArray)
            Dim rows = TryCast(result(key), Newtonsoft.Json.Linq.JArray)
            If rows Is Nothing OrElse rows.Count <> slots.Count OrElse pc.Runs IsNot Nothing Then Return False
            Dim lines = PayloadText(pc).Split(Microsoft.VisualBasic.ChrW(13))
            If lines.Length <> rows.Count Then Return False
            For j As System.Int32 = 0 To lines.Length - 1
                If slots(j).Type = Newtonsoft.Json.Linq.JTokenType.Null Then
                    If rows(j).Type <> Newtonsoft.Json.Linq.JTokenType.Null Then Return False
                    Continue For
                End If
                If rows(j).Type <> Newtonsoft.Json.Linq.JTokenType.String Then Return False
                Dim raw = CStr(rows(j)).Trim()
                If raw.Length = 0 OrElse raw.Any(Function(ch) System.Char.IsControl(ch)) Then Return False
                Dim value As System.String = CleanJsonGeneratedWordText(raw)
                If System.String.IsNullOrWhiteSpace(value) OrElse value.Any(Function(ch) System.Char.IsControl(ch)) OrElse ListSlot(value, "") OrElse
                   value.Contains("[[RI-") OrElse value.Contains("[#") OrElse value.Contains("redInkWordCommands") OrElse
                   value.Contains("<TASK_STATUS") OrElse value.StartsWith("•", System.StringComparison.Ordinal) OrElse
                   value.StartsWith("- ", System.StringComparison.Ordinal) OrElse value.StartsWith("* ", System.StringComparison.Ordinal) Then Return False
                lines(j) = value
            Next
            ready.Add(System.String.Join(Microsoft.VisualBasic.vbCr, lines))
        Next
        For i As System.Int32 = 0 To ready.Count - 1
            If affected(i).Command = "insert" Then
                affected(i).Argument1 = ready(i)
            Else
                affected(i).Argument2 = ready(i)
            End If
        Next
        Return True
    End Function

    Private Sub ExpandListItems(item As Newtonsoft.Json.Linq.JObject)
        Dim values = item.GetValue("items", System.StringComparison.OrdinalIgnoreCase)
        Dim text = item.GetValue("text", System.StringComparison.OrdinalIgnoreCase)
        If values Is Nothing AndAlso TypeOf text Is Newtonsoft.Json.Linq.JArray Then
            values = text
        ElseIf values IsNot Nothing AndAlso text IsNot Nothing Then
            Throw New System.InvalidOperationException("Supply either items or text, never both.")
        End If
        If values Is Nothing Then Return
        Dim parts = TryCast(values, Newtonsoft.Json.Linq.JArray)
        Dim fmt = TryCast(item.GetValue("format", System.StringComparison.OrdinalIgnoreCase), Newtonsoft.Json.Linq.JObject)
        Dim kind As System.String = If(fmt?.GetValue("list_type", System.StringComparison.OrdinalIgnoreCase)?.ToString(), "").Trim().ToLowerInvariant()
        If (kind <> "bullet" AndAlso kind <> "bullets" AndAlso kind <> "bulleted" AndAlso kind <> "number" AndAlso kind <> "numbered") OrElse
           parts Is Nothing OrElse parts.Count = 0 OrElse
           item.GetValue("runs", System.StringComparison.OrdinalIgnoreCase) IsNot Nothing Then
            Throw New System.InvalidOperationException("List items require a nonempty array and a single native list type.")
        End If
        Dim lines As New System.Collections.Generic.List(Of System.String)()
        For Each part As Newtonsoft.Json.Linq.JToken In parts
            If part.Type <> Newtonsoft.Json.Linq.JTokenType.String Then Throw New System.InvalidOperationException("Supply text for each list item.")
            Dim line As System.String = CStr(part)
            If System.String.IsNullOrWhiteSpace(line) OrElse line.IndexOf(Microsoft.VisualBasic.ChrW(7)) >= 0 OrElse
               CleanJsonArgument(line, True).Contains(Microsoft.VisualBasic.vbCr) Then
                Throw New System.InvalidOperationException("Use one nonempty paragraph per list item.")
            End If
            lines.Add(line)
        Next
        values.Parent.Replace(New Newtonsoft.Json.Linq.JProperty("text", System.String.Join(Microsoft.VisualBasic.vbCr, lines)))
    End Sub

    ' A sequence of compatible list inserts is one range write. A format or
    ' navigation dependency on the last item keeps that item independent.
    Private Shared Function GroupListInsertions(commands As System.Collections.Generic.List(Of ParsedCommand)) As System.Collections.Generic.List(Of ParsedCommand)
        Dim output As New System.Collections.Generic.List(Of ParsedCommand)()
        Dim previous As System.Int32 = -1
        For i As System.Int32 = 0 To commands.Count - 1
            Dim item As ParsedCommand = commands(i)
            Dim ordinal As System.Int32
            Dim numbered As System.Boolean = System.Int32.TryParse(item.PlanNumber, ordinal)
            Dim head As ParsedCommand = If(output.Count = 0, Nothing, output(output.Count - 1))
            Dim merge As System.Boolean = numbered AndAlso ordinal = previous + 1 AndAlso CreatesList(head) AndAlso CreatesList(item) AndAlso
                head.Command = item.Command AndAlso head.AnchorScope = item.AnchorScope AndAlso
                head.BodyParagraph = item.BodyParagraph AndAlso head.StartsNewParagraph = item.StartsNewParagraph AndAlso
                (item.Command = "insert" OrElse head.Argument1 = item.Argument1) AndAlso
                head.MatchSpec?.GetDuplicateKey() = item.MatchSpec?.GetDuplicateKey() AndAlso
                head.MatchFormatSpec?.GetDuplicateKey() = item.MatchFormatSpec?.GetDuplicateKey() AndAlso
                head.FormatSpec.GetDuplicateKey() = item.FormatSpec.GetDuplicateKey() AndAlso
                (i + 1 = commands.Count OrElse System.String.IsNullOrEmpty(commands(i + 1).Target))
            If merge Then
                Dim first As System.String = PayloadText(head)
                Dim following As System.String = PayloadText(item)
                If head.Runs IsNot Nothing OrElse item.Runs IsNot Nothing Then
                    If head.Runs Is Nothing Then head.Runs = New System.Collections.Generic.List(Of WordTextRun) From {New WordTextRun With {.Text = first}}
                    head.Runs.Add(New WordTextRun With {.Text = Microsoft.VisualBasic.vbCr})
                    If item.Runs Is Nothing Then
                        head.Runs.Add(New WordTextRun With {.Text = following})
                    Else
                        head.Runs.AddRange(item.Runs)
                    End If
                End If
                Dim combined As System.String = first & Microsoft.VisualBasic.vbCr & following
                If item.Command = "insert" Then
                    head.Argument1 = combined
                Else
                    head.Argument2 = combined
                End If
                head.PlanNumber &= ", #" & item.PlanNumber
            Else
                output.Add(item)
            End If
            previous = If(numbered, ordinal, -1)
        Next
        Return output
    End Function

    Private Shared Function HasNativeList(target As Microsoft.Office.Interop.Word.Range, kind As System.String) As System.Boolean
        Dim paragraphs As Microsoft.Office.Interop.Word.Paragraphs = target.Paragraphs
        Dim count As System.Int32 = paragraphs.Count
        If count = 0 Then Return False
        For i As System.Int32 = 1 To count
            Dim actual As Microsoft.Office.Interop.Word.WdListType = paragraphs(i).Range.ListFormat.ListType
            Dim bullet As System.Boolean = actual = Microsoft.Office.Interop.Word.WdListType.wdListBullet OrElse
                actual = Microsoft.Office.Interop.Word.WdListType.wdListPictureBullet
            Select Case kind
                Case "bullet"
                    If Not bullet Then Return False
                Case "number"
                    If actual <> Microsoft.Office.Interop.Word.WdListType.wdListSimpleNumbering AndAlso
                       actual <> Microsoft.Office.Interop.Word.WdListType.wdListOutlineNumbering Then Return False
                Case "none"
                    If actual <> Microsoft.Office.Interop.Word.WdListType.wdListNoNumbering Then Return False
                Case Else
                    Return False
            End Select
        Next
        Return True
    End Function

    ' Word's default bullet and number commands toggle existing formatting.
    ' Retain an inherited list or explicitly apply a gallery template once.
    Private Shared Sub SetNativeList(target As Microsoft.Office.Interop.Word.Range, kind As System.String)
        If System.String.IsNullOrEmpty(kind) OrElse HasNativeList(target, kind) Then Return
        If kind = "none" Then
            target.ListFormat.RemoveNumbers()
            Return
        End If
        Dim gallery As Microsoft.Office.Interop.Word.WdListGalleryType = If(kind = "bullet",
            Microsoft.Office.Interop.Word.WdListGalleryType.wdBulletGallery,
            Microsoft.Office.Interop.Word.WdListGalleryType.wdNumberGallery)
        Dim template As Microsoft.Office.Interop.Word.ListTemplate = target.Application.ListGalleries(gallery).ListTemplates(1)
        target.ListFormat.ApplyListTemplateWithLevel(ListTemplate:=template, ContinuePreviousList:=False,
            ApplyTo:=Microsoft.Office.Interop.Word.WdListApplyTo.wdListApplyToSelection,
            DefaultListBehavior:=Microsoft.Office.Interop.Word.WdDefaultListBehavior.wdWord10ListBehavior,
            ApplyLevel:=1)
    End Sub

    Private Sub ParseNativeInsertion(item As Newtonsoft.Json.Linq.JObject, number As System.Int32, operation As System.String, pc As ParsedCommand)
        ExpandListItems(item)
        Dim cursor As System.Boolean = operation = "insert"
        pc.Command = operation.Replace("_", "")
        Dim role = GetOptionalJsonString(item, "paragraph_role", number)
        If role IsNot Nothing Then
            Select Case role.Trim().ToLowerInvariant()
                Case "body", "bodytext", "body_text"
                    pc.BodyParagraph = True
                Case Else
                    Throw New System.InvalidOperationException("Use paragraph_role=body for ordinary text or omit paragraph_role.")
            End Select
        End If
        If cursor Then
            ValidateJsonProperties(item, $"Word command #{number}", "op", "text", "runs", "format", "join_before", "join_after", "as_paragraph", "paragraph_role")
        Else
            ValidateJsonProperties(item, $"Word command #{number}", "op", "search", "text", "runs", "format", "occurrence", "max_matches",
                                   "match_format", "join_before", "join_after", "as_paragraph", "anchor_scope", "paragraph_role")
            pc.Argument1 = CleanJsonArgument(GetRequiredJsonString(item, "search", number))
            pc.MatchFormatSpec = ParseJsonMatchFormatSpec(item, number)
            pc.MatchSpec = ParseJsonMatchSpec(item, number, allowMaxMatches:=True)
            pc.AnchorScope = If(GetOptionalJsonString(item, "anchor_scope", number), If(pc.BodyParagraph, "paragraph", "text")).Trim().ToLowerInvariant()
            Select Case pc.AnchorScope
                Case "text"
                Case "heading", "paragraph"
                    If pc.Argument1.EndsWith(Microsoft.VisualBasic.vbCr, System.StringComparison.Ordinal) Then
                        pc.Argument1 = pc.Argument1.Substring(0, pc.Argument1.Length - 1)
                    End If
                    If System.String.IsNullOrWhiteSpace(pc.Argument1) OrElse pc.Argument1.Contains(Microsoft.VisualBasic.vbCr) Then
                        Throw New System.InvalidOperationException("Choose a nonempty anchor within one paragraph.")
                    End If
                Case Else
                    Throw New System.InvalidOperationException("Choose text, heading or paragraph as anchor_scope.")
            End Select
        End If

        Dim content As System.String
        Dim value = item.GetValue("runs", System.StringComparison.OrdinalIgnoreCase)
        If value Is Nothing Then
            content = CleanJsonGeneratedWordText(GetRequiredJsonString(item, "text", number, allowEmpty:=True))
        Else
            Dim parts = TryCast(value, Newtonsoft.Json.Linq.JArray)
            If parts Is Nothing OrElse parts.Count = 0 OrElse parts.Count > 512 Then
                Throw New System.InvalidOperationException("Supply 1 to 512 text runs.")
            End If
            Dim builder As New System.Text.StringBuilder()
            pc.Runs = New System.Collections.Generic.List(Of WordTextRun)()
            For Each token As Newtonsoft.Json.Linq.JToken In parts
                Dim part = TryCast(token, Newtonsoft.Json.Linq.JObject)
                ValidateJsonProperties(part, $"Word command #{number} run", "text", "format")
                Dim runText As System.String = CleanJsonArgument(GetRequiredJsonString(part, "text", number, allowEmpty:=True), preserveOuterWhitespace:=True)
                Dim run As New WordTextRun With {.Text = Global.SharedLibrary.SharedLibrary.SharedMethods.NormalizeGeneratedAbbreviations(runText)}
                If run.Text.Length = 0 OrElse System.Char.IsLowSurrogate(run.Text(0)) OrElse System.Char.IsHighSurrogate(run.Text(run.Text.Length - 1)) Then
                    Throw New System.InvalidOperationException("Supply complete nonempty run text.")
                End If
                If part.GetValue("format", System.StringComparison.OrdinalIgnoreCase) IsNot Nothing Then
                    run.Format = ParseJsonFormatSpec(part, number)
                    If ParagraphSettings(run.Format) Then Throw New System.InvalidOperationException("Use only character formatting inside runs.")
                End If
                builder.Append(run.Text)
                pc.Runs.Add(run)
            Next
            ' Determine opening and closing marks across run boundaries. Plain quote
            ' substitution is one UTF-16 unit per mark, so formatting spans stay exact.
            content = _chatTypingQuotes.FormatProse(builder.ToString())
            ' Map the original run boundaries through any change in dash spacing.
            Dim ends(pc.Runs.Count - 1) As System.Int32
            Dim runOffset As System.Int32 = 0
            For i As System.Int32 = 0 To pc.Runs.Count - 1
                runOffset += pc.Runs(i).Text.Length
                ends(i) = runOffset
            Next
            content = Global.SharedLibrary.SharedLibrary.SharedMethods.TypingQuotes.FormatDashes(content, _chatNoEmDash, ends)
            runOffset = 0
            For i As System.Int32 = 0 To pc.Runs.Count - 1
                pc.Runs(i).Text = content.Substring(runOffset, ends(i) - runOffset)
                runOffset = ends(i)
            Next
            pc.Runs.RemoveAll(Function(run) run.Text.Length = 0)
            If item.GetValue("text", System.StringComparison.OrdinalIgnoreCase) IsNot Nothing AndAlso
               Not System.String.Equals(content, CleanJsonGeneratedWordText(GetRequiredJsonString(item, "text", number)), System.StringComparison.Ordinal) Then
                Throw New System.InvalidOperationException("The text differs from its runs.")
            End If
        End If
        If cursor Then
            pc.Argument1 = content
        Else
            pc.Argument2 = content
        End If
        If item.GetValue("format", System.StringComparison.OrdinalIgnoreCase) IsNot Nothing Then pc.FormatSpec = ParseJsonFormatSpec(item, number)
        If _chatSwiss AndAlso Not CreatesList(pc) Then
            Dim comma = Global.SharedLibrary.SharedLibrary.SharedMethods.SwissSalutationComma(content)
            If comma >= 0 Then
                content = content.Remove(comma, 1)
                If pc.Runs IsNot Nothing Then
                    For Each run As WordTextRun In pc.Runs
                        If comma < run.Text.Length Then
                            run.Text = run.Text.Remove(comma, 1)
                            Exit For
                        End If
                        comma -= run.Text.Length
                    Next
                    pc.Runs.RemoveAll(Function(run) run.Text.Length = 0)
                End If
                If cursor Then
                    pc.Argument1 = content
                Else
                    pc.Argument2 = content
                End If
            End If
        End If
        If CreatesList(pc) Then
            If pc.Runs Is Nothing Then
                content = content.Trim(Microsoft.VisualBasic.ChrW(13))
                If cursor Then
                    pc.Argument1 = content
                Else
                    pc.Argument2 = content
                End If
            End If
            If content.Split(Microsoft.VisualBasic.ChrW(13)).Any(Function(line) System.String.IsNullOrWhiteSpace(line)) Then
                Throw New System.InvalidOperationException("Use one nonempty paragraph for each list item.")
            End If
        End If
        pc.JoinBefore = ParseJsonInsertJoinMode(item, "join_before", number)
        pc.JoinAfter = ParseJsonInsertJoinMode(item, "join_after", number)
        ApplyJsonParagraphInsertionIntent(item, pc, number)
        If pc.BodyParagraph OrElse pc.AnchorScope = "heading" OrElse pc.AnchorScope = "paragraph" OrElse ParagraphSettings(pc.FormatSpec) Then
            If (item.GetValue("as_paragraph", System.StringComparison.OrdinalIgnoreCase) IsNot Nothing AndAlso
                Not item.GetValue("as_paragraph", System.StringComparison.OrdinalIgnoreCase).ToObject(Of System.Boolean)()) OrElse
               (pc.JoinBefore IsNot Nothing AndAlso pc.JoinBefore <> "paragraph_if_needed") OrElse
               (pc.JoinAfter IsNot Nothing AndAlso pc.JoinAfter <> "paragraph_if_needed") Then
                Throw New System.InvalidOperationException("Use standalone paragraphs for paragraph anchors and paragraph formatting.")
            End If
            pc.JoinBefore = "paragraph_if_needed"
            pc.JoinAfter = "paragraph_if_needed"
        End If
        ' Some commands supply just a leading paragraph mark or just the left join.
        ' Keep their text verbatim. They only form a standalone block at a real
        ' paragraph end. A literal join or as_paragraph=false opts out.
        pc.StartsNewParagraph = (cursor OrElse pc.Command = "insertafter") AndAlso
            item.GetValue("as_paragraph", System.StringComparison.OrdinalIgnoreCase) Is Nothing AndAlso
            pc.JoinAfter Is Nothing AndAlso (pc.JoinBefore = "paragraph_if_needed" OrElse
            (pc.JoinBefore Is Nothing AndAlso content.StartsWith(Microsoft.VisualBasic.vbCr, System.StringComparison.Ordinal))) AndAlso
            Not System.String.IsNullOrWhiteSpace(content) AndAlso Not HasChatLayoutBreak(content) AndAlso
            Not content.Contains(Microsoft.VisualBasic.ChrW(7).ToString())
        If (pc.BodyParagraph OrElse pc.FormatSpec IsNot Nothing OrElse pc.Runs IsNot Nothing OrElse pc.AnchorScope = "heading" OrElse pc.AnchorScope = "paragraph") AndAlso
            (System.String.IsNullOrWhiteSpace(content) OrElse content.Contains(Microsoft.VisualBasic.ChrW(7).ToString()) OrElse HasChatLayoutBreak(content)) Then
            Throw New System.InvalidOperationException("Supply visible text without structural breaks.")
        End If
    End Sub

    Private NotInheritable Class InsertionParagraph
        Friend Before As System.Boolean
        Friend OriginalText As System.String
        Friend StyleName As System.String
        Friend BodyStyle As System.String
        Friend ResetInherited As System.Boolean
    End Class

    Private Shared Function IsHeadingStyle(doc As Microsoft.Office.Interop.Word.Document, style As Microsoft.Office.Interop.Word.Style) As System.Boolean
        If style Is Nothing Then Return False
        If CInt(style.ParagraphFormat.OutlineLevel) >= 1 AndAlso CInt(style.ParagraphFormat.OutlineLevel) <= 9 Then Return True
        If Not style.BuiltIn Then Return False
        Return style.NameLocal = doc.Styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleTitle).NameLocal OrElse
               style.NameLocal = doc.Styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleSubtitle).NameLocal
    End Function

    Private Shared Function IsHeadingParagraph(para As Microsoft.Office.Interop.Word.Paragraph) As System.Boolean
        Return (CInt(para.OutlineLevel) >= 1 AndAlso CInt(para.OutlineLevel) <= 9) OrElse
            IsHeadingStyle(para.Range.Document, TryCast(para.Style, Microsoft.Office.Interop.Word.Style))
    End Function

    Private Shared Function MatchesInsertionScope(hit As Microsoft.Office.Interop.Word.Range, pc As ParsedCommand) As System.Boolean
        If pc Is Nothing OrElse pc.AnchorScope <> "heading" Then Return True
        Return hit.Paragraphs.Count = 1 AndAlso IsHeadingParagraph(hit.Paragraphs(1))
    End Function

    ' Resolve styles from Word objects, never from the wording, language,
    ' font size or appearance of the anchor. A following style is a Variant.
    Private Function FollowingParagraphStyle(doc As Microsoft.Office.Interop.Word.Document,
            source As Microsoft.Office.Interop.Word.Style) As Microsoft.Office.Interop.Word.Style
        Try
            Dim key As System.Object = source.NextParagraphStyle
            Dim following = TryCast(key, Microsoft.Office.Interop.Word.Style)
            If following IsNot Nothing Then Return following
            If key Is Nothing OrElse (TypeOf key Is System.String AndAlso System.String.IsNullOrWhiteSpace(CStr(key))) Then Return Nothing
            Return doc.Styles(key)
        Catch ex As System.Runtime.InteropServices.COMException
            TraceWordPlan("Cannot resolve Word's following style. HRESULT=" & ex.HResult.ToString("X8"))
            Return Nothing
        End Try
    End Function

    Private Shared Function CanUseBodyStyle(doc As Microsoft.Office.Interop.Word.Document, style As Microsoft.Office.Interop.Word.Style,
            excluded As System.String) As System.Boolean
        If style Is Nothing OrElse System.String.IsNullOrWhiteSpace(style.NameLocal) OrElse
            System.String.Equals(style.NameLocal, excluded, System.StringComparison.OrdinalIgnoreCase) Then Return False
        Select Case style.Type
            Case Microsoft.Office.Interop.Word.WdStyleType.wdStyleTypeCharacter,
                 Microsoft.Office.Interop.Word.WdStyleType.wdStyleTypeTable,
                 Microsoft.Office.Interop.Word.WdStyleType.wdStyleTypeList
                Return False
        End Select
        Return Not IsHeadingStyle(doc, style)
    End Function

    ' Only a real body paragraph is a local example. Ignore empty separators.
    ' Do not search past a different structure or outside the authorised scope.
    Private Function AdjacentBodyStyle(doc As Microsoft.Office.Interop.Word.Document,
            origin As Microsoft.Office.Interop.Word.Paragraph, forward As System.Boolean, excluded As System.String,
            lower As System.Int32, upper As System.Int32) As Microsoft.Office.Interop.Word.Style
        Try
            Dim current = origin
            Dim previousStart As System.Int32 = -1
            Do
                Dim neighbor = If(forward, current.Next(), current.Previous())
                If neighbor Is Nothing Then Return Nothing
                Dim area = neighbor.Range
                Try
                    If area.Start = previousStart OrElse area.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory OrElse
                       area.Start < lower OrElse area.End - 1 > upper OrElse area.End <= area.Start OrElse
                       CBool(area.Information(Microsoft.Office.Interop.Word.WdInformation.wdWithInTable)) OrElse
                       IsInsideToc(area, doc) OrElse IsHeadingParagraph(neighbor) OrElse
                       area.ListFormat.ListType <> Microsoft.Office.Interop.Word.WdListType.wdListNoNumbering Then Return Nothing
                    Dim text = ThisAddIn.GetChatVisibleText(area)
                    If HasChatLayoutBreak(text) OrElse text.Contains(Microsoft.VisualBasic.ChrW(7).ToString()) Then Return Nothing
                    If Not System.String.IsNullOrWhiteSpace(text) Then
                        Dim candidate = TryCast(neighbor.Style, Microsoft.Office.Interop.Word.Style)
                        If Not CanUseBodyStyle(doc, candidate, excluded) Then Return Nothing
                        If Not candidate.BuiltIn Then Return candidate
                        ' A built-in caption, header or other special style is not a body sample.
                        For Each key In {Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleNormal,
                                         Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleBodyText,
                                         Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleBodyText2,
                                         Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleBodyText3,
                                         Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleBodyTextFirstIndent,
                                         Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleBodyTextFirstIndent2,
                                         Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleBodyTextIndent,
                                         Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleBodyTextIndent2,
                                         Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleBodyTextIndent3}
                            If candidate.NameLocal = doc.Styles((key)).NameLocal Then Return candidate
                        Next
                        Return Nothing
                    End If
                    previousStart = area.Start
                    If forward Then
                        If area.End >= upper Then Return Nothing
                        lower = area.End
                    Else
                        If area.Start <= lower Then Return Nothing
                        upper = area.Start
                    End If
                Finally
                    ReleaseWordRange(area)
                End Try
                current = neighbor
            Loop
        Catch ex As System.Runtime.InteropServices.COMException
            TraceWordPlan("Cannot read adjacent paragraph style. HRESULT=" & ex.HResult.ToString("X8"))
            Return Nothing
        End Try
    End Function

    Private Function ResolveBodyStyle(doc As Microsoft.Office.Interop.Word.Document,
            para As Microsoft.Office.Interop.Word.Paragraph, source As Microsoft.Office.Interop.Word.Style,
            pc As ParsedCommand, lower As System.Int32, upper As System.Int32) As System.String
        ' Explicit paragraph styles take precedence. A character style is applied later.
        If Not System.String.IsNullOrEmpty(pc.FormatSpec?.BuiltinStyle) Then Return Nothing
        If Not System.String.IsNullOrEmpty(pc.FormatSpec?.StyleName) Then
            Dim key As System.Object = pc.FormatSpec.StyleName
            If doc.Styles(key).Type <> Microsoft.Office.Interop.Word.WdStyleType.wdStyleTypeCharacter Then Return Nothing
        End If
        Dim following = FollowingParagraphStyle(doc, source)
        Dim validNext = CanUseBodyStyle(doc, following, source.NameLocal)
        ' With no stated role and no recognised heading, only Word's own
        ' explicit transition justifies a change of style after a paragraph.
        If Not validNext AndAlso Not pc.BodyParagraph AndAlso Not IsHeadingParagraph(para) Then Return Nothing
        Dim normal = doc.Styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleNormal)
        If validNext AndAlso following.NameLocal <> normal.NameLocal Then
            TraceWordPlan("New paragraph uses the configured following style.")
            Return following.NameLocal
        End If
        Dim forward As System.Boolean = pc.Command <> "insertbefore"
        Dim example = AdjacentBodyStyle(doc, para, forward, source.NameLocal, lower, upper)
        If example Is Nothing Then example = AdjacentBodyStyle(doc, para, Not forward, source.NameLocal, lower, upper)
        If example IsNot Nothing Then
            TraceWordPlan("New paragraph uses the local body paragraph style.")
            Return example.NameLocal
        End If
        If IsHeadingStyle(doc, normal) Then Throw New System.InvalidOperationException("No safe body paragraph style was found.")
        TraceWordPlan("No distinct following or nearby body style. Using the document's Normal style.")
        Return normal.NameLocal
    End Function

    ' The cursor path must never move a user's caret to the end of an anchor.
    ' At an exact edge we can additionally verify the unchanged title after writing.
    Private Function CursorParagraph(doc As Microsoft.Office.Interop.Word.Document, point As Microsoft.Office.Interop.Word.Range,
            pc As ParsedCommand, lower As System.Int32, upper As System.Int32) As InsertionParagraph
        If pc Is Nothing OrElse (Not pc.StartsNewParagraph AndAlso
            (pc.JoinBefore <> "paragraph_if_needed" OrElse pc.JoinAfter <> "paragraph_if_needed")) Then Return Nothing
        Dim para = point.Paragraphs(1)
        Dim heading = IsHeadingParagraph(para)
        If Not heading AndAlso Not pc.BodyParagraph AndAlso pc.Command = "insertbefore" Then Return Nothing
        Dim area = para.Range
        Try
            Dim atStart As System.Boolean = point.Start = area.Start
            Dim atEnd As System.Boolean = point.End = area.End - 1
            If pc.StartsNewParagraph AndAlso (Not heading OrElse Not atEnd OrElse atStart OrElse point.Start <> point.End) Then Return Nothing
            If Not pc.BodyParagraph AndAlso Not atEnd AndAlso Not (atStart AndAlso heading) Then Return Nothing
            If Not pc.BodyParagraph AndAlso Not heading AndAlso atStart Then Return Nothing
            If point.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory OrElse
               CBool(point.Information(Microsoft.Office.Interop.Word.WdInformation.wdWithInTable)) OrElse IsInsideToc(area, doc) Then
                If Not pc.BodyParagraph Then Return Nothing
                Throw New System.InvalidOperationException("Choose a body paragraph outside a table or table of contents.")
            End If
            Dim source = DirectCast(para.Style, Microsoft.Office.Interop.Word.Style)
            Dim result As New InsertionParagraph With {.Before = atStart, .StyleName = source.NameLocal, .ResetInherited = True}
            If Not heading AndAlso atStart AndAlso Not atEnd AndAlso CanUseBodyStyle(doc, source, "") AndAlso
                area.ListFormat.ListType = Microsoft.Office.Interop.Word.WdListType.wdListNoNumbering Then
                ' The caret is already at the start of the existing text after a title.
                result.BodyStyle = source.NameLocal
            ElseIf atStart AndAlso atEnd AndAlso Not heading Then
                Dim prior As Microsoft.Office.Interop.Word.Paragraph = Nothing
                If area.Start > lower Then prior = para.Previous()
                If prior IsNot Nothing AndAlso IsHeadingParagraph(prior) Then
                    result.BodyStyle = ResolveBodyStyle(doc, prior, DirectCast(prior.Style, Microsoft.Office.Interop.Word.Style), pc, lower, upper)
                ElseIf prior IsNot Nothing AndAlso DirectCast(prior.Style, Microsoft.Office.Interop.Word.Style).NameLocal = source.NameLocal Then
                    result.BodyStyle = ResolveBodyStyle(doc, para, source, pc, lower, upper)
                Else
                    result.BodyStyle = source.NameLocal
                End If
            Else
                result.BodyStyle = ResolveBodyStyle(doc, para, source, pc, lower, upper)
            End If
            If Not heading AndAlso Not pc.BodyParagraph AndAlso result.BodyStyle Is Nothing Then Return Nothing
            If point.Start = point.End AndAlso atStart <> atEnd AndAlso area.Start >= lower AndAlso area.End - 1 <= upper Then
                result.OriginalText = ThisAddIn.GetChatVisibleText(area)
            End If
            Return result
        Finally
            ReleaseWordRange(area)
        End Try
    End Function

    Private Function ResolveInsertionParagraph(doc As Microsoft.Office.Interop.Word.Document, anchor As Microsoft.Office.Interop.Word.Range,
            pc As ParsedCommand, ByRef position As System.Int32, lower As System.Int32, upper As System.Int32) As InsertionParagraph
        If pc Is Nothing OrElse (Not pc.StartsNewParagraph AndAlso
            (pc.JoinBefore <> "paragraph_if_needed" OrElse pc.JoinAfter <> "paragraph_if_needed")) Then Return Nothing
        Dim explicitScope As System.Boolean = pc.AnchorScope = "heading" OrElse pc.AnchorScope = "paragraph"
        If anchor.Paragraphs.Count <> 1 Then
            If explicitScope OrElse pc.BodyParagraph Then Throw New System.InvalidOperationException("Choose an anchor within one paragraph.")
            Return Nothing
        End If
        Dim para As Microsoft.Office.Interop.Word.Paragraph = anchor.Paragraphs(1)
        Dim heading As System.Boolean = IsHeadingParagraph(para)
        If pc.StartsNewParagraph OrElse (Not heading AndAlso Not explicitScope) Then
            If Not pc.BodyParagraph AndAlso pc.Command <> "insertafter" Then Return Nothing
            Dim point As Microsoft.Office.Interop.Word.Range = doc.Range((position), (position))
            Try
                Return CursorParagraph(doc, point, pc, lower, upper)
            Finally
                ReleaseWordRange(point)
            End Try
        End If
        If Not heading AndAlso pc.AnchorScope = "heading" Then Throw New System.InvalidOperationException(WordFormatHit)
        Dim area As Microsoft.Office.Interop.Word.Range = para.Range
        Try
            Dim text As System.String = ThisAddIn.GetChatVisibleText(area)
            If (pc.BodyParagraph AndAlso CBool(area.Information(Microsoft.Office.Interop.Word.WdInformation.wdWithInTable))) OrElse
               Not text.EndsWith(Microsoft.VisualBasic.vbCr, System.StringComparison.Ordinal) OrElse
               text.Contains(Microsoft.VisualBasic.ChrW(7).ToString()) OrElse HasChatLayoutBreak(text) OrElse
               IsInsideToc(area, doc) OrElse area.Start >= area.End - 1 Then
                _insertionIssue = "Word could not confirm a safe paragraph boundary for this anchor."
                Throw New System.InvalidOperationException(_insertionIssue)
            End If
            Dim before As System.Boolean = pc.Command = "insertbefore"
            position = If(before, area.Start, area.End - 1)
            If position < lower OrElse position > upper Then
                _insertionIssue = WordOutsideHit
                Throw New System.InvalidOperationException(_insertionIssue)
            End If
            Dim style As Microsoft.Office.Interop.Word.Style = DirectCast(para.Style, Microsoft.Office.Interop.Word.Style)
            Dim result As New InsertionParagraph With {.Before = before, .OriginalText = text, .StyleName = style.NameLocal}
            If heading OrElse pc.BodyParagraph OrElse Not before Then
                result.BodyStyle = ResolveBodyStyle(doc, para, style, pc, lower, upper)
                result.ResetInherited = heading OrElse pc.BodyParagraph OrElse result.BodyStyle IsNot Nothing
            End If
            TraceWordPlan($"Paragraph anchor [{area.Start}..{area.End}) heading={heading} before={before} boundary={position}.")
            Return result
        Finally
            ReleaseWordRange(area)
        End Try
    End Function

    Private Shared Function PayloadText(pc As ParsedCommand) As System.String
        Return If(pc.Command = "insert", pc.Argument1, pc.Argument2)
    End Function

    ' Map the payload through the existing join rules. Formatting never includes
    ' the separator that Word shares with the original paragraph.
    Private Shared Function ContentForFormatting(pc As ParsedCommand, ByRef skipped As System.Int32) As System.String
        Dim value As System.String = PayloadText(pc)
        Dim originalLength As System.Int32 = value.Length
        If Not System.String.IsNullOrEmpty(pc.JoinBefore) AndAlso pc.JoinBefore <> "verbatim" Then value = value.TrimStart(" "c, Microsoft.VisualBasic.ChrW(9))
        If pc.JoinBefore = "paragraph_if_needed" Then value = value.TrimStart(Microsoft.VisualBasic.ChrW(13))
        skipped = originalLength - value.Length
        If Not System.String.IsNullOrEmpty(pc.JoinAfter) AndAlso pc.JoinAfter <> "verbatim" Then value = value.TrimEnd(" "c, Microsoft.VisualBasic.ChrW(9))
        If pc.JoinAfter = "paragraph_if_needed" Then value = value.TrimEnd(Microsoft.VisualBasic.ChrW(13))
        Return value
    End Function

    Private Sub ValidateNativeInsertion(doc As Microsoft.Office.Interop.Word.Document, pc As ParsedCommand, actual As System.String)
        If pc Is Nothing OrElse (Not pc.BodyParagraph AndAlso pc.FormatSpec Is Nothing AndAlso pc.Runs Is Nothing) Then Return
        Dim skipped As System.Int32
        Dim payload As System.String = ContentForFormatting(pc, skipped)
        If payload.Length = 0 OrElse actual.IndexOf(payload, System.StringComparison.Ordinal) < 0 Then
            _insertionIssue = "Remove outer spaces or paragraph breaks from the formatted text and specify its joins."
            Throw New System.InvalidOperationException(_insertionIssue)
        End If
        If Not System.String.IsNullOrEmpty(pc.FormatSpec?.StyleName) Then
            Try
                Dim key As System.Object = pc.FormatSpec.StyleName
                Dim style As Microsoft.Office.Interop.Word.Style = doc.Styles(key)
                If style Is Nothing Then Throw New System.InvalidOperationException()
            Catch ex As System.Exception
                _insertionIssue = "Choose a style available in this Word document."
                Throw New System.InvalidOperationException(_insertionIssue, ex)
            End Try
        End If
    End Sub

    Private Function ProjectInsertedRange(doc As Microsoft.Office.Interop.Word.Document, map As ThisAddIn.ChatNoteProjection,
            offset As System.Int32, text As System.String) As Microsoft.Office.Interop.Word.Range
        If offset < 0 OrElse text.Length = 0 OrElse offset + text.Length > map.Starts.Count OrElse map.Starts.Count <> map.Finishes.Count Then
            Throw New System.IO.InvalidDataException(WordUnconfirmedEdit)
        End If
        Dim first As System.Int32 = map.Starts(offset)
        Dim finish As System.Int32 = map.Finishes(offset + text.Length - 1)
        Dim part As Microsoft.Office.Interop.Word.Range = doc.Range((first), (finish))
        Try
            If part.Start <> first OrElse part.End <> finish OrElse Not System.String.Equals(ThisAddIn.GetChatVisibleText(part), text, System.StringComparison.Ordinal) Then
                Throw New System.IO.InvalidDataException(WordUnconfirmedEdit)
            End If
            Return part
        Catch
            ReleaseWordRange(part)
            Throw
        End Try
    End Function

    Private Sub FinishChatInsertion(doc As Microsoft.Office.Interop.Word.Document, first As System.Int32, finish As System.Int32,
            actual As System.String, pc As ParsedCommand, paragraph As InsertionParagraph)
        Dim native As System.Boolean = pc IsNot Nothing AndAlso (pc.BodyParagraph OrElse pc.FormatSpec IsNot Nothing OrElse pc.Runs IsNot Nothing)
        If Not native AndAlso paragraph Is Nothing Then
            RememberLastActionRange(first, finish)
            If chkConvertMarkdown.Checked AndAlso actual.Length > 0 Then ConvertChatMarkdown(doc, first, finish, actual)
            Return
        End If
        Dim whole As Microsoft.Office.Interop.Word.Range = Nothing
        Dim body As Microsoft.Office.Interop.Word.Range = Nothing
        Try
            whole = doc.Range((first), (finish))
            Dim map As ThisAddIn.ChatNoteProjection = ThisAddIn.ReadChatNoteProjection(whole)
            If whole.Start <> first OrElse whole.End <> finish OrElse map.References.Count > 0 OrElse
               Not System.String.Equals(map.Text, actual, System.StringComparison.Ordinal) Then Throw New System.IO.InvalidDataException(WordUnconfirmedEdit)
            Dim skipped As System.Int32
            Dim payload As System.String = ContentForFormatting(pc, skipped)
            If paragraph IsNot Nothing AndAlso pc.StartsNewParagraph Then
                Dim trimmed = payload.TrimStart(Microsoft.VisualBasic.ChrW(13))
                skipped += payload.Length - trimmed.Length
                payload = trimmed.TrimEnd(Microsoft.VisualBasic.ChrW(13))
            End If
            Dim offset As System.Int32 = actual.IndexOf(payload, System.StringComparison.Ordinal)
            body = ProjectInsertedRange(doc, map, offset, payload)
            If (paragraph IsNot Nothing OrElse ParagraphSettings(pc.FormatSpec)) AndAlso
               (body.Paragraphs(1).Range.Start < first OrElse body.Paragraphs(body.Paragraphs.Count).Range.End - 1 > finish) Then
                Throw New System.IO.InvalidDataException("Word could not isolate the new paragraphs.")
            End If
            If CreatesList(pc) Then
                Dim expected As System.Int32 = payload.Split(Microsoft.VisualBasic.ChrW(13)).Length
                TraceWordPlan("List before format items=" & expected.ToString() & " paragraphs=" & body.Paragraphs.Count.ToString())
                If body.Paragraphs.Count <> expected Then Throw New System.IO.InvalidDataException("Word could not isolate every list paragraph.")
            End If
            If paragraph IsNot Nothing AndAlso paragraph.ResetInherited Then
                If Not System.String.IsNullOrEmpty(paragraph.BodyStyle) Then
                    Dim styleName As System.Object = paragraph.BodyStyle
                    body.Paragraphs.Style = styleName
                End If
                body.ParagraphFormat.Reset()
                body.Font.Reset()
                If Not System.String.IsNullOrEmpty(paragraph.BodyStyle) Then
                    For i As System.Int32 = 1 To body.Paragraphs.Count
                        Dim styled = TryCast(body.Paragraphs(i).Style, Microsoft.Office.Interop.Word.Style)
                        If styled Is Nothing OrElse Not System.String.Equals(styled.NameLocal, paragraph.BodyStyle, System.StringComparison.OrdinalIgnoreCase) Then
                            Throw New System.IO.InvalidDataException("Word did not confirm the body style on every new paragraph.")
                        End If
                    Next
                End If
            End If
            If pc.FormatSpec IsNot Nothing AndAlso Not ApplyFormatSpecToRange(body, pc.FormatSpec, remember:=False) Then
                Throw New System.IO.InvalidDataException("Word did not confirm the insertion format.")
            End If
            If pc.Runs IsNot Nothing Then
                Dim position As System.Int32 = -skipped
                For Each run As WordTextRun In pc.Runs
                    Dim start As System.Int32 = System.Math.Max(0, position)
                    position += run.Text.Length
                    Dim stopAt As System.Int32 = System.Math.Min(position, payload.Length)
                    If run.Format IsNot Nothing AndAlso start < stopAt Then
                        Dim part As Microsoft.Office.Interop.Word.Range = ProjectInsertedRange(doc, map, offset + start, payload.Substring(start, stopAt - start))
                        Try
                            If Not ApplyFormatSpecToRange(part, run.Format, remember:=False) Then Throw New System.IO.InvalidDataException("Word did not confirm a run format.")
                        Finally
                            ReleaseWordRange(part)
                        End Try
                    End If
                Next
            End If
            If Not System.String.Equals(ThisAddIn.GetChatVisibleText(body), payload, System.StringComparison.Ordinal) Then Throw New System.IO.InvalidDataException(WordUnconfirmedEdit)
            If CreatesList(pc) Then
                Dim expected As System.Int32 = payload.Split(Microsoft.VisualBasic.ChrW(13)).Length
                If body.Paragraphs.Count <> expected OrElse Not HasNativeList(body, pc.FormatSpec.ListType) Then
                    Throw New System.IO.InvalidDataException("Word could not verify each list item.")
                End If
                TraceWordPlan("List verified items=" & expected.ToString() & " type=" & pc.FormatSpec.ListType)
            End If
            RememberLastActionRange(body.Start, body.End)
            ' A paragraph role selects the base style only. Explicit formats and
            ' runs still carry literal text and must never be parsed a second time.
            If pc.FormatSpec Is Nothing AndAlso pc.Runs Is Nothing AndAlso chkConvertMarkdown.Checked AndAlso
               Not IsPlainChatReplacement(payload) Then ConvertChatMarkdown(doc, body.Start, body.End, payload)
            If paragraph IsNot Nothing AndAlso paragraph.OriginalText IsNot Nothing Then
                Dim boundary As System.Int32 = If(paragraph.Before, whole.End, first - 1)
                Dim adjacent As Microsoft.Office.Interop.Word.Range = doc.Range((boundary), (boundary + 1))
                Try
                    Dim original As Microsoft.Office.Interop.Word.Paragraph = adjacent.Paragraphs(1)
                    If Not System.String.Equals(ThisAddIn.GetChatVisibleText(original.Range), paragraph.OriginalText, System.StringComparison.Ordinal) OrElse
                       DirectCast(original.Style, Microsoft.Office.Interop.Word.Style).NameLocal <> paragraph.StyleName Then
                        Throw New System.IO.InvalidDataException("Word could not verify the original paragraph text and style.")
                    End If
                Finally
                    ReleaseWordRange(adjacent)
                End Try
            End If
        Finally
            ReleaseWordRange(body)
            ReleaseWordRange(whole)
        End Try
    End Sub
End Class
