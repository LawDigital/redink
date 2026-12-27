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
        " WORD NATIVE FORMATTING EXTENSION V1. This extends and supersedes earlier field lists and insertion formatting advice. " &
        "For existing text use op=format with exact search and occurrence, or target=selection for the entire nonempty editable selection, or a valid recent change. Never retype unchanged text just to restyle it. " &
        "For format and match_format also accept boolean strikethrough, superscript and subscript and builtin_style title, subtitle, bodytext or heading1 through heading9. Use false to remove a character attribute. Keep unrelated properties absent. Use paragraph properties only on paragraphs fully inside the editable scope. " &
        "For insert, insert_before and insert_after put the desired format directly on the command. It applies only to the new content at every matched location. Use plain text with native formatting, without Markdown markers. " &
        "For a bullet or numbered list use ONE insertion with items (one plain string per paragraph) and format.list_type bullet or number. Never send separate inserts per item, Markdown markers or a literal bullet. " &
        "Every generated item must be finished content. For arguments state concrete reasons and consequences. No fill-in instructions, placeholder labels or outline slots unless the user explicitly requests a template. " &
        "Respect exact user-supplied items. Use the conversation and document for the topic. If neither supplies a topic and the request allows an illustrative example, choose one coherent everyday topic and write substantive points. Never invent case-specific facts. If essential facts are required, ask first without commands. " &
        "For mixed emphasis use a single runs array with paragraph breaks between items and the same list format. " &
        "For mixed emphasis replace text with runs, an ordered array of objects with text and optional character-only format. Preserve spaces inside runs. Example {""op"":""insert"",""runs"":[{""text"":""Note: "",""format"":{""bold"":true}},{""text"":""Details."",""format"":{""bold"":false}}]}. " &
        "For a new paragraph use as_paragraph=true without extra outer breaks. Paragraph styles, spacing, alignment and lists need their own paragraph. " &
        "For standalone content before or immediately below a native title or heading use insert_before or insert_after with anchor_scope=heading and one exact distinctive search in its text, excluding automatic numbering and the final paragraph mark. " &
        "Count occurrence among matching headings only, excluding generated tables of contents. For a visually styled title without a native heading level use anchor_scope=paragraph and an exact unique anchor. Both scopes imply as_paragraph=true. " &
        "Example {""op"":""insert_after"",""search"":""Scope"",""anchor_scope"":""heading"",""occurrence"":1,""text"":""New paragraph."",""format"":{""italic"":true}}. " &
        "For inline edits keep ordinary text anchors. Preserve existing command, scope and note safeguards."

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

    Private Shared Function VerifiedListItems(commands As System.Collections.Generic.List(Of ParsedCommand), completed As System.Int32,
                                              total As System.Int32, clean As System.Boolean) As System.String()
        If Not clean OrElse completed <> total OrElse total <> commands.Count OrElse total = 0 OrElse
           Not commands.TrueForAll(Function(pc) CreatesList(pc) AndAlso pc.FormatSpec.ListType = commands(0).FormatSpec.ListType) Then Return Nothing
        Dim lines As New System.Collections.Generic.List(Of System.String)()
        For Each pc In commands
            lines.AddRange(PayloadText(pc).Trim(Microsoft.VisualBasic.ChrW(13)).Split(Microsoft.VisualBasic.ChrW(13)))
        Next
        Return lines.ToArray()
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
        If cursor Then
            ValidateJsonProperties(item, $"Word command #{number}", "op", "text", "runs", "format", "join_before", "join_after", "as_paragraph")
        Else
            ValidateJsonProperties(item, $"Word command #{number}", "op", "search", "text", "runs", "format", "occurrence", "max_matches",
                                   "match_format", "join_before", "join_after", "as_paragraph", "anchor_scope")
            pc.Argument1 = CleanJsonArgument(GetRequiredJsonString(item, "search", number))
            pc.MatchFormatSpec = ParseJsonMatchFormatSpec(item, number)
            pc.MatchSpec = ParseJsonMatchSpec(item, number, allowMaxMatches:=True)
            pc.AnchorScope = If(GetOptionalJsonString(item, "anchor_scope", number), "text").Trim().ToLowerInvariant()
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
            Dim runOffset As System.Int32 = 0
            For Each run As WordTextRun In pc.Runs
                run.Text = content.Substring(runOffset, run.Text.Length)
                runOffset += run.Text.Length
            Next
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
        If pc.AnchorScope = "heading" OrElse pc.AnchorScope = "paragraph" OrElse ParagraphSettings(pc.FormatSpec) Then
            If (item.GetValue("as_paragraph", System.StringComparison.OrdinalIgnoreCase) IsNot Nothing AndAlso
                Not item.GetValue("as_paragraph", System.StringComparison.OrdinalIgnoreCase).ToObject(Of System.Boolean)()) OrElse
               (pc.JoinBefore IsNot Nothing AndAlso pc.JoinBefore <> "paragraph_if_needed") OrElse
               (pc.JoinAfter IsNot Nothing AndAlso pc.JoinAfter <> "paragraph_if_needed") Then
                Throw New System.InvalidOperationException("Use standalone paragraphs for paragraph anchors and paragraph formatting.")
            End If
            pc.JoinBefore = "paragraph_if_needed"
            pc.JoinAfter = "paragraph_if_needed"
        End If
        If (pc.FormatSpec IsNot Nothing OrElse pc.Runs IsNot Nothing OrElse pc.AnchorScope = "heading" OrElse pc.AnchorScope = "paragraph") AndAlso
            (System.String.IsNullOrWhiteSpace(content) OrElse content.Contains(Microsoft.VisualBasic.ChrW(7).ToString()) OrElse HasChatLayoutBreak(content)) Then
            Throw New System.InvalidOperationException("Supply visible text without structural breaks.")
        End If
    End Sub

    Private NotInheritable Class InsertionParagraph
        Friend Before As System.Boolean
        Friend OriginalText As System.String
        Friend StyleName As System.String
        Friend BodyStyle As System.String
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

    Private Function ResolveInsertionParagraph(doc As Microsoft.Office.Interop.Word.Document, anchor As Microsoft.Office.Interop.Word.Range,
            pc As ParsedCommand, ByRef position As System.Int32, lower As System.Int32, upper As System.Int32) As InsertionParagraph
        If pc Is Nothing OrElse pc.JoinBefore <> "paragraph_if_needed" OrElse pc.JoinAfter <> "paragraph_if_needed" Then Return Nothing
        Dim explicitScope As System.Boolean = pc.AnchorScope = "heading" OrElse pc.AnchorScope = "paragraph"
        If anchor.Paragraphs.Count <> 1 Then
            If explicitScope Then Throw New System.InvalidOperationException("Choose an anchor within one paragraph.")
            Return Nothing
        End If
        Dim para As Microsoft.Office.Interop.Word.Paragraph = anchor.Paragraphs(1)
        Dim heading As System.Boolean = IsHeadingParagraph(para)
        If Not heading AndAlso Not explicitScope Then Return Nothing
        If Not heading AndAlso pc.AnchorScope = "heading" Then Throw New System.InvalidOperationException(WordFormatHit)
        Dim area As Microsoft.Office.Interop.Word.Range = para.Range
        Try
            Dim text As System.String = ThisAddIn.GetChatVisibleText(area)
            If Not text.EndsWith(Microsoft.VisualBasic.vbCr, System.StringComparison.Ordinal) OrElse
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
            If heading AndAlso System.String.IsNullOrEmpty(pc.FormatSpec?.BuiltinStyle) AndAlso System.String.IsNullOrEmpty(pc.FormatSpec?.StyleName) Then
                Dim nextValue As System.Object = style.NextParagraphStyle
                Dim following As Microsoft.Office.Interop.Word.Style = TryCast(nextValue, Microsoft.Office.Interop.Word.Style)
                If following Is Nothing AndAlso Not System.String.IsNullOrWhiteSpace(TryCast(nextValue, System.String)) Then
                    following = doc.Styles(nextValue)
                End If
                If following IsNot Nothing AndAlso Not IsHeadingStyle(doc, following) Then
                    result.BodyStyle = following.NameLocal
                Else
                    result.BodyStyle = doc.Styles(Microsoft.Office.Interop.Word.WdBuiltinStyle.wdStyleNormal).NameLocal
                    TraceWordPlan("Heading has no usable following body style. Using the document's Normal style for the new paragraph.")
                End If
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
        If pc Is Nothing OrElse (pc.FormatSpec Is Nothing AndAlso pc.Runs Is Nothing) Then Return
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
        Dim native As System.Boolean = pc IsNot Nothing AndAlso (pc.FormatSpec IsNot Nothing OrElse pc.Runs IsNot Nothing)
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
            If paragraph IsNot Nothing AndAlso Not System.String.IsNullOrEmpty(paragraph.BodyStyle) Then
                Dim styleName As System.Object = paragraph.BodyStyle
                body.Paragraphs.Style = styleName
                body.ParagraphFormat.Reset()
                body.Font.Reset()
                If Not RangeMatchesFormatSpec(body, New ParsedCommandFormat With {.StyleName = paragraph.BodyStyle}) Then
                    Throw New System.IO.InvalidDataException("Word did not confirm the following body style.")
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
            If Not native AndAlso chkConvertMarkdown.Checked AndAlso Not IsPlainChatReplacement(payload) Then ConvertChatMarkdown(doc, body.Start, body.End, payload)
            If paragraph IsNot Nothing Then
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
