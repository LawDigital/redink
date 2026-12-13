' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: Form1.CommandRecovery.vb
' Purpose:
'   Recover Word chat commands and report choices, alternatives and omissions.
' Architecture:
'   The host validates the reserved envelope, normalizes unambiguous variations,
'   and validates each command through the normal v1 parser. The report keeps
'   literal document data separate from translatable host messages.
' =============================================================================

Option Strict On
Option Explicit On
Option Infer On

Partial Public Class frmAIChat
    Private Const WordSkipDependency As System.String = "This action needs the previous change. Word cannot identify that change separately."
    Private Const WordSkipConflict As System.String = "The proposals change the same text in incompatible ways. Specify one final wording for this passage."
    Private Const WordSkipMissing As System.String = "The model did not supply a combined wording for this passage."
    Private Const WordSkipInvalid As System.String = "The model returned an invalid combined wording for this passage."
    Private Const WordSkipUnavailable As System.String = "The model could not return the requested conflict resolution."
    Private Const WordSkippedCaption As System.String = "Review these items before retrying. Some changes may already appear in Word."
    Private Const WordCompletedCaption As System.String = "Word actions completed"
    Private Const WordEmptyCaption As System.String = "Word did not start any document actions from this plan."

    Private Const WordChosenCaption As System.String = "Word applied this wording"
    Private Const WordPendingCaption As System.String = "Word could not confirm this wording. Check this passage."
    Private Const WordAlternativeCaption As System.String = "Alternative"
    Private Const WordRemovalCaption As System.String = "Delete this text"
    Private Const WordLaterCaption As System.String = "The edits conflict. The later instruction in the plan takes precedence."
    Private Const WordDateCaption As System.String = "The edits conflict. The most recent comment takes precedence."

    Private NotInheritable Class WordChoice
        Friend Selected As ParsedCommand
        Friend AlternateSource As System.String
        Friend Alternative As System.String
        Friend Reason As System.String
        Friend Detail As System.String
        Friend Completed As System.Boolean
    End Class

    ' Never feed an alternative back into the parser or the Word execution queue.
    Private Sub ReadWordAlternatives(value As Newtonsoft.Json.Linq.JToken, commands As System.Collections.Generic.List(Of ParsedCommand), report As WordPlanReport)
        If value Is Nothing Then Return
        Dim entries As Newtonsoft.Json.Linq.JArray = TryCast(value, Newtonsoft.Json.Linq.JArray)
        If entries Is Nothing Then entries = New Newtonsoft.Json.Linq.JArray(value)
        For Each entry As Newtonsoft.Json.Linq.JToken In entries
            Dim item As Newtonsoft.Json.Linq.JObject = TryCast(entry, Newtonsoft.Json.Linq.JObject)
            Try
                ValidateJsonProperties(item, "alternatives", "command", "text", "reason")
                Dim id As Newtonsoft.Json.Linq.JToken = item.GetValue("command", System.StringComparison.OrdinalIgnoreCase)
                If id Is Nothing OrElse (id.Type <> Newtonsoft.Json.Linq.JTokenType.Integer AndAlso id.Type <> Newtonsoft.Json.Linq.JTokenType.String) Then Throw New System.InvalidOperationException()
                Dim ordinal As System.String = id.ToString().Trim()
                Dim target As ParsedCommand = commands.Find(Function(pc) pc.PlanNumber = ordinal AndAlso pc.Command = "replace")
                If target Is Nothing Then Throw New System.InvalidOperationException()
                Dim alternative As System.String = GetRequiredJsonString(item, "text", 0, allowEmpty:=True)
                Dim reason As System.String = GetRequiredJsonString(item, "reason", 0)
                If alternative = target.Argument2 Then Throw New System.InvalidOperationException()
                TraceWordPlan("Received a report-only alternative for #" & ordinal & ".")
                report.Choices.Add(New WordChoice With {.Selected = target, .Alternative = alternative, .Detail = reason})
            Catch ex As System.InvalidOperationException
                report.Add(entry.ToString(Newtonsoft.Json.Formatting.None), "Word could not link this alternative to a unique replacement. Check the original proposal.")
            End Try
        Next
    End Sub

    Private Sub ShowWordChoices(report As WordPlanReport)
        If report.Choices.Count = 0 Then Return
        Dim text As System.String = report.ChoiceText()
        AppendToChatHistory(System.Environment.NewLine & text & System.Environment.NewLine)
        AppendHtml("<div class='msg assistant'><span class='who'>System:</span><div class='content' style='white-space:pre-wrap;word-wrap:break-word;'>" & HtmlEncode(text) & "</div></div>")
        _chatHistory.Add(("assistant", text))
        PersistChatHtml()
    End Sub

    Private NotInheritable Class WordPlanReport
        Friend ReadOnly Choices As New System.Collections.Generic.List(Of WordChoice)()

        Friend Sub Confirm(pc As ParsedCommand)
            For Each decision As WordChoice In Choices
                If decision.Selected Is pc Then decision.Completed = True
            Next
        End Sub

        Friend Function ChoiceText() As System.String
            Dim result As New System.Text.StringBuilder()
            For Each decision As WordChoice In Choices
                Dim pc As ParsedCommand = decision.Selected
                If result.Length > 0 Then result.AppendLine()
                result.AppendLine("#" & pc.PlanNumber & " · " & pc.Argument1)
                result.AppendLine(Caption(If(decision.Completed, WordChosenCaption, WordPendingCaption)))
                result.AppendLine("→ " & If(pc.Argument2.Length = 0, Caption(WordRemovalCaption), pc.Argument2))
                result.AppendLine(Caption(WordAlternativeCaption))
                If decision.AlternateSource IsNot Nothing Then result.AppendLine(decision.AlternateSource)
                result.AppendLine("→ " & If(decision.Alternative.Length = 0, Caption(WordRemovalCaption), decision.Alternative))
                If decision.Reason IsNot Nothing Then result.AppendLine(Caption(decision.Reason))
                If decision.Detail IsNot Nothing Then result.AppendLine(decision.Detail)
            Next
            If fallback AndAlso Items.Count = 0 Then result.AppendLine("Word could not verify the translation and shows its report in English.")
            Return result.ToString().TrimEnd()
        End Function

        Friend Deferred As System.Boolean
        Friend Completed As System.Int32
        Friend Total As System.Int32
        Friend ExpectedSource As System.String
        Friend ReadOnly Items As New System.Collections.Generic.List(Of (Detail As System.String, Reason As System.String))()
        Private ReadOnly labels As New System.Collections.Generic.Dictionary(Of System.String, System.String)(System.StringComparer.Ordinal)
        Private fallback As System.Boolean

        Friend Sub Add(detail As System.String, reason As System.String)
            Items.Add((detail, reason))
            TraceWordPlan("Skipped instruction " & Items.Count.ToString(System.Globalization.CultureInfo.InvariantCulture) & " - " & reason)
        End Sub

        Friend Sub SkipRemaining(commands As System.Collections.Generic.List(Of ParsedCommand), first As System.Int32, reason As System.String)
            For i As System.Int32 = first To commands.Count - 1
                Skip(commands(i), reason)
            Next
        End Sub

        Friend Sub Skip(pc As ParsedCommand, reason As System.String, Optional first As System.Int32 = -1, Optional finish As System.Int32 = -1, Optional occurrence As System.Int32 = 0)
            Dim op As System.String = If(pc.Argument2 = System.String.Empty AndAlso pc.Command = "replace", "delete", pc.Command)
            Dim detail As System.String = "#" & pc.PlanNumber & " · " & op
            If first >= 0 Then
                If occurrence > 0 Then detail &= " · occurrence " & occurrence.ToString(System.Globalization.CultureInfo.InvariantCulture)
                detail &= $" [{first}..{finish})"
            ElseIf pc.MatchSpec IsNot Nothing Then
                detail &= " · occurrence " & pc.MatchSpec.GetStartOccurrence().ToString(System.Globalization.CultureInfo.InvariantCulture)
                If pc.MatchSpec.MaxMatches.HasValue Then detail &= " · max_matches " & pc.MatchSpec.MaxMatches.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)
            End If
            detail &= System.Environment.NewLine & If(System.String.IsNullOrEmpty(pc.Target), pc.Argument1, pc.Target)
            If Not System.String.IsNullOrEmpty(pc.Argument2) Then detail &= System.Environment.NewLine & "→ " & pc.Argument2
            If pc.FormatSpec IsNot Nothing Then detail &= System.Environment.NewLine & Newtonsoft.Json.JsonConvert.SerializeObject(pc.FormatSpec,
                New Newtonsoft.Json.JsonSerializerSettings With {.NullValueHandling = Newtonsoft.Json.NullValueHandling.Ignore})
            TraceWordPlan($"Omitting command #{pc.PlanNumber} [{first}..{finish}).")
            Add(detail, reason)
        End Sub

        Private Function Caption(text As System.String) As System.String
            Dim value As System.String = Nothing
            Return If(labels.TryGetValue(text, value), value, text)
        End Function

        Friend Function Summary(completed As System.Int32, total As System.Int32) As System.String
            Dim result As System.String = If(total = 0, Caption(WordEmptyCaption), Caption(WordCompletedCaption) & $" {completed}/{total}.")
            If Items.Count > 0 Then result &= " " & Caption(WordSkippedCaption) & $" ({Items.Count})"
            If fallback Then result &= " Word could not verify the translation and shows its report in English."
            Return result
        End Function

        Friend Sub AppendTo(failures As System.Collections.Generic.List(Of System.String))
            For Each entry In Items
                failures.Add(entry.Detail & System.Environment.NewLine & Caption(entry.Reason))
            Next
        End Sub

        ' Translate each distinct host phrase once. The model never receives the
        ' document fields, ordinals or execution counts from the report.
        Friend Async Function LocalizeAsync(userPrompt As System.String, useSecondApi As System.Boolean, token As System.Threading.CancellationToken) As System.Threading.Tasks.Task
            If Items.Count = 0 AndAlso Choices.Count = 0 Then Return
            Dim phrases As New System.Collections.Generic.List(Of System.String) From {WordSkippedCaption, WordCompletedCaption, WordEmptyCaption}
            For Each entry In Items
                If Not phrases.Contains(entry.Reason) Then phrases.Add(entry.Reason)
            Next
            If Choices.Count > 0 Then
                phrases.AddRange({WordChosenCaption, WordPendingCaption, WordAlternativeCaption, WordRemovalCaption, WordLaterCaption, WordDateCaption})
            End If
            Dim lines As New System.Text.StringBuilder()
            For i As System.Int32 = 0 To phrases.Count - 1
                lines.AppendLine($"[[P{i}]] " & phrases(i))
            Next
            Try
                Dim translated As System.String = Await Globals.ThisAddIn.TranslateWordPlanReportAsync(userPrompt, lines.ToString().Trim(), useSecondApi, token)
                token.ThrowIfCancellationRequested()
                Dim rows As System.String() = NormalizeWordReplacementPlanText(translated).Trim().Split(Microsoft.VisualBasic.ControlChars.Cr)
                If rows.Length <> phrases.Count Then Throw New System.IO.InvalidDataException()
                For i As System.Int32 = 0 To phrases.Count - 1
                    Dim key As System.String = $"[[P{i}]]"
                    Dim row As System.String = rows(i).Trim()
                    If Not row.StartsWith(key, System.StringComparison.Ordinal) Then Throw New System.IO.InvalidDataException()
                    Dim value As System.String = row.Substring(key.Length).Trim()
                    If value.Length = 0 OrElse value.Contains("[[") Then Throw New System.IO.InvalidDataException()
                    labels.Add(phrases(i), value)
                Next
            Catch ex As System.Exception
                token.ThrowIfCancellationRequested()
                labels.Clear()
                fallback = True
                TraceWordPlan("Report language fallback - " & ex.GetType().Name)
            End Try
        End Function
    End Class

    Private Shared Function ReadWordCommandObject(value As System.String) As Newtonsoft.Json.Linq.JObject
        Using reader As New Newtonsoft.Json.JsonTextReader(New System.IO.StringReader(value))
            reader.DateParseHandling = Newtonsoft.Json.DateParseHandling.None
            Dim result As Newtonsoft.Json.Linq.JObject = Newtonsoft.Json.Linq.JObject.Load(reader,
                New Newtonsoft.Json.Linq.JsonLoadSettings With {.DuplicatePropertyNameHandling = Newtonsoft.Json.Linq.DuplicatePropertyNameHandling.Error})
            If reader.Read() Then Throw New Newtonsoft.Json.JsonReaderException("Unexpected command data.")
            Return result
        End Using
    End Function

    Private Shared Sub MoveWordProperty(item As Newtonsoft.Json.Linq.JObject, previous As System.String, current As System.String)
        Dim prop As Newtonsoft.Json.Linq.JProperty = item.Property(previous, System.StringComparison.OrdinalIgnoreCase)
        If prop Is Nothing OrElse item.Property(current, System.StringComparison.OrdinalIgnoreCase) IsNot Nothing Then Return
        prop.Replace(New Newtonsoft.Json.Linq.JProperty(current, prop.Value))
    End Sub

    Private Shared Sub NormalizeWordItem(item As Newtonsoft.Json.Linq.JObject)
        MoveWordProperty(item, "operation", "op")
        Dim operation As Newtonsoft.Json.Linq.JToken = item.GetValue("op", System.StringComparison.OrdinalIgnoreCase)
        If operation Is Nothing OrElse operation.Type <> Newtonsoft.Json.Linq.JTokenType.String Then Return
        Dim name As System.String = CStr(operation).Trim().ToLowerInvariant()
        Select Case name.Replace("_", "").Replace("-", "")
            Case "insertbefore", "insertafter", "inserttable", "addcomment", "replycomment"
                name = name.Replace("_", "").Replace("-", "").Replace("insert", "insert_").Replace("comment", "_comment")
                operation.Replace(New Newtonsoft.Json.Linq.JValue(name))
        End Select
        If name = "replace" OrElse name = "delete" Then
            MoveWordProperty(item, "oldText", "search")
            MoveWordProperty(item, "old_text", "search")
            If name = "replace" Then
                MoveWordProperty(item, "newText", "text")
                MoveWordProperty(item, "new_text", "text")
                MoveWordProperty(item, "replacement", "text")
            End If
        End If
        MoveWordProperty(item, "maxMatches", "max_matches")
        MoveWordProperty(item, "matchFormat", "match_format")
        For Each key As System.String In {"occurrence", "max_matches"}
            Dim field As Newtonsoft.Json.Linq.JToken = item.GetValue(key, System.StringComparison.OrdinalIgnoreCase)
            Dim number As System.Int32
            If field IsNot Nothing AndAlso field.Type = Newtonsoft.Json.Linq.JTokenType.String AndAlso
               System.Int32.TryParse(CStr(field).Trim(), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, number) AndAlso number > 0 Then
                field.Replace(New Newtonsoft.Json.Linq.JValue(number))
            End If
        Next
    End Sub

    Private Shared Function IsWordMutation(pc As ParsedCommand) As System.Boolean
        Select Case pc.Command
            Case "replace", "insert", "insertbefore", "insertafter", "inserttable", "format"
                Return True
        End Select
        Return False
    End Function

    Private Shared Function RemoveUnsafeWordItems(commands As System.Collections.Generic.List(Of ParsedCommand),
        invalid As System.Collections.Generic.Dictionary(Of ParsedCommand, System.String), report As WordPlanReport) As System.Boolean
        If invalid.Count = 0 Then Return False
        Dim lostTarget As System.Boolean = False
        For Each pc As ParsedCommand In commands
            If lostTarget AndAlso pc.Target = "last_change" AndAlso Not invalid.ContainsKey(pc) Then invalid.Add(pc, WordSkipDependency)
            If invalid.ContainsKey(pc) Then report.Skip(pc, invalid(pc))
            If IsWordMutation(pc) Then lostTarget = invalid.ContainsKey(pc)
        Next
        commands.RemoveAll(Function(pc) invalid.ContainsKey(pc))
        Return True
    End Function

    ' Only the command list grants write authority. Keep model-reported conflicts
    ' as literal data so host failures cannot hide or rewrite a pending question.
    Private Sub ReadUnresolvedWordItems(value As Newtonsoft.Json.Linq.JToken, report As WordPlanReport)
        If value Is Nothing Then Return
        Dim issues As Newtonsoft.Json.Linq.JArray = TryCast(value, Newtonsoft.Json.Linq.JArray)
        If issues Is Nothing Then issues = New Newtonsoft.Json.Linq.JArray(value)
        For i As System.Int32 = 0 To issues.Count - 1
            Dim item As Newtonsoft.Json.Linq.JObject = TryCast(issues(i), Newtonsoft.Json.Linq.JObject)
            Try
                ValidateJsonProperties(item, "unresolved", "search", "proposals", "reason")
                Dim source As System.String = GetRequiredJsonString(item, "search", i + 1)
                Dim proposals As System.String = GetRequiredJsonString(item, "proposals", i + 1)
                Dim reason As System.String = GetRequiredJsonString(item, "reason", i + 1)
                report.Add(source & System.Environment.NewLine & "→ " & proposals & System.Environment.NewLine & reason,
                           "The model needs clarification for this passage.")
            Catch ex As System.InvalidOperationException
                report.Add(issues(i).ToString(Newtonsoft.Json.Formatting.None),
                           "The model supplied an incomplete description of an open issue. Check the original instructions for this passage.")
            End Try
        Next
    End Sub

    Private Function ParseWordItems(items As Newtonsoft.Json.Linq.JArray, report As WordPlanReport) As System.Collections.Generic.List(Of ParsedCommand)
        Dim results As New System.Collections.Generic.List(Of ParsedCommand)()
        Dim lostTarget As System.Boolean = False
        For i As System.Int32 = 0 To items.Count - 1
            Dim item As Newtonsoft.Json.Linq.JObject = TryCast(items(i), Newtonsoft.Json.Linq.JObject)
            Dim ordinal As System.String = (i + 1).ToString(System.Globalization.CultureInfo.InvariantCulture)
            Try
                If item Is Nothing Then Throw New System.InvalidOperationException("Invalid command object.")
                If report IsNot Nothing Then NormalizeWordItem(item)
                Dim pc As ParsedCommand = ParseWordItem(item, i + 1)
                pc.PlanNumber = ordinal
                If report IsNot Nothing AndAlso lostTarget AndAlso pc.Target = "last_change" Then
                    report.Skip(pc, WordSkipDependency)
                    Continue For
                End If
                If IsWordMutation(pc) Then lostTarget = False
                AddParsedCommandIfNotDuplicate(results, pc)
            Catch ex As System.Exception When report IsNot Nothing AndAlso
                (TypeOf ex Is System.InvalidOperationException OrElse TypeOf ex Is System.OverflowException OrElse
                 TypeOf ex Is Newtonsoft.Json.JsonException OrElse TypeOf ex Is System.FormatException OrElse
                 TypeOf ex Is System.ArgumentException OrElse TypeOf ex Is System.InvalidCastException)
                lostTarget = True
                Dim reason As System.String = "The model supplied an invalid command. Check its operation, required fields and match selection."
                If item Is Nothing Then
                    reason = "Word cannot read this instruction as one complete JSON object with unambiguous fields."
                ElseIf ex.Message.Contains("positive JSON integer") OrElse ex.Message.Contains("greater than zero") Then
                    reason = "The match selector needs a positive whole number."
                ElseIf ex.Message.Contains("unsupported property") Then
                    reason = "The command contains an unsupported or ambiguous field."
                ElseIf ex.Message.Contains("missing required") OrElse ex.Message.Contains("must be a JSON string") Then
                    reason = "The command lacks a required text field."
                ElseIf ex.Message.Contains("Unsupported Word command operation") Then
                    reason = "Word does not support this operation."
                End If
                Dim description As System.String = If(items(i).Type = Newtonsoft.Json.Linq.JTokenType.String,
                    CStr(items(i)), items(i).ToString(Newtonsoft.Json.Formatting.None))
                If item IsNot Nothing Then
                    Dim opToken As Newtonsoft.Json.Linq.JToken = item.GetValue("op", System.StringComparison.OrdinalIgnoreCase)
                    Dim sourceToken As Newtonsoft.Json.Linq.JToken = item.GetValue("search", System.StringComparison.OrdinalIgnoreCase)
                    Dim targetToken As Newtonsoft.Json.Linq.JToken = item.GetValue("text", System.StringComparison.OrdinalIgnoreCase)
                    If opToken IsNot Nothing AndAlso sourceToken IsNot Nothing AndAlso
                       opToken.Type = Newtonsoft.Json.Linq.JTokenType.String AndAlso sourceToken.Type = Newtonsoft.Json.Linq.JTokenType.String AndAlso
                       (targetToken Is Nothing OrElse targetToken.Type = Newtonsoft.Json.Linq.JTokenType.String) AndAlso
                       item.Properties().All(Function(prop) {"op", "search", "text"}.Contains(prop.Name.ToLowerInvariant())) Then
                        description = CStr(opToken) & System.Environment.NewLine & CStr(sourceToken)
                        If targetToken IsNot Nothing Then description &= System.Environment.NewLine & "→ " & CStr(targetToken)
                    End If
                    Dim field As System.Text.RegularExpressions.Match = System.Text.RegularExpressions.Regex.Match(
                        ex.Message, "(?:property|field) '([A-Za-z_][A-Za-z_0-9.]*)'", System.Text.RegularExpressions.RegexOptions.IgnoreCase)
                    If field.Success Then description &= " · " & field.Groups(1).Value
                End If
                report.Add("#" & ordinal & " · " & description, reason)
            End Try
        Next
        Return results
    End Function

    ' Only repair punctuation in a single reserved envelope. Preserve every literal
    ' and its ordering. Never turn an ordinary JSON example into an edit.
    Private Shared Function WordTransportTokens(value As System.String) As System.String
        Dim result As New System.Text.StringBuilder()
        For Each part As System.Text.RegularExpressions.Match In System.Text.RegularExpressions.Regex.Matches(value,
            """(?:[^""\\]|\\.)*""|[^\s{}\[\],:""]+|[{}\[\]""]")
            result.Append(part.Value.Length).Append("#"c).Append(part.Value)
        Next
        Return result.ToString()
    End Function

    ' Require an intact v1 outer shell. Use the same quote-aware scanner as the
    ' envelope reader and keep one slot per original command, including bad items.
    Private Function RecoverBoundedWordArray(damaged As System.String) As System.String
        Dim prefix As System.Text.RegularExpressions.Match = System.Text.RegularExpressions.Regex.Match(damaged,
            "\A\{\s*""redInkWordCommands""\s*:\s*\{\s*""version""\s*:\s*1\s*,\s*""commands""\s*:\s*\[\s*",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase Or System.Text.RegularExpressions.RegexOptions.CultureInvariant)
        If Not prefix.Success Then Return Nothing
        Dim items As New Newtonsoft.Json.Linq.JArray()
        Dim pos As System.Int32 = prefix.Length
        Dim valid As System.Int32 = 0
        While pos < damaged.Length AndAlso damaged(pos) = "{"c
            Dim finish As System.Int32 = FindJsonObjectEnd(damaged, pos)
            If finish <= pos Then Return Nothing
            Dim raw As System.String = damaged.Substring(pos, finish - pos + 1)
            Try
                items.Add(ReadWordCommandObject(raw))
                valid += 1
            Catch ex As Newtonsoft.Json.JsonException
                ' A string cannot execute. ParseWordItems reports its original slot.
                items.Add(New Newtonsoft.Json.Linq.JValue(raw))
            End Try
            pos = finish + 1
            While pos < damaged.Length AndAlso System.Char.IsWhiteSpace(damaged(pos))
                pos += 1
            End While
            If pos < damaged.Length AndAlso damaged(pos) = ","c Then
                pos += 1
                While pos < damaged.Length AndAlso System.Char.IsWhiteSpace(damaged(pos))
                    pos += 1
                End While
            End If
        End While
        If valid = 0 OrElse pos >= damaged.Length OrElse damaged(pos) <> "]"c Then Return Nothing
        Dim tail As System.String = damaged.Substring(pos + 1)
        If Not System.Text.RegularExpressions.Regex.IsMatch(tail, "\A\s*(?:\}\s*\}\s*\z|,\s*""(?:unresolved|alternatives)""\s*:)", System.Text.RegularExpressions.RegexOptions.IgnoreCase) Then Return Nothing
        Dim recovered As System.String = prefix.Value.Substring(0, prefix.Value.LastIndexOf("["c)) & items.ToString(Newtonsoft.Json.Formatting.None) & tail
        Try
            ReadWordCommandObject(recovered)
            Return recovered
        Catch ex As Newtonsoft.Json.JsonException
            Return Nothing
        End Try
    End Function

    Private Async Function RepairWordEnvelopeAsync(reply As System.String) As System.Threading.Tasks.Task(Of System.String)
        Dim roots As System.Text.RegularExpressions.MatchCollection = WordEnvelopeStarts(reply)
        If roots.Count <> 1 Then Return Nothing
        Dim first As System.Int32 = roots(0).Index
        Dim finish As System.Int32 = FindJsonObjectEnd(reply, first)
        If finish < 0 Then finish = reply.Length - 1
        If IsJsonCommandEnvelopeStructurallyNested(reply, first, finish) Then Return Nothing
        Dim damaged As System.String = reply.Substring(first, finish - first + 1)
        Try
            ReadWordCommandObject(damaged)
            Return Nothing
        Catch ex As Newtonsoft.Json.JsonException
            Dim local As System.String = RecoverBoundedWordArray(damaged)
            If local IsNot Nothing Then
                TraceWordPlan("Recovered individual Word commands within an intact v1 array.")
                Return reply.Substring(0, first) & local & reply.Substring(finish + 1)
            End If
            TraceWordPlan("Attempting a single syntax repair before any Word action.")
        End Try
        Dim fixedText As System.String = Await CallLlmWithSelectedModelAsync(
            "Repair JSON punctuation only. Return one complete redInkWordCommands object without fences. " &
            "Keep all keys, literals, order, command boundaries and values exactly as given. Never infer omitted values or issue tools.",
            damaged, _chatLifetimeCts.Token)
        If ChatLifetimeEnded OrElse System.String.IsNullOrWhiteSpace(fixedText) Then Return Nothing
        fixedText = fixedText.Trim()
        If Not System.String.Equals(WordTransportTokens(damaged), WordTransportTokens(fixedText), System.StringComparison.Ordinal) Then Return Nothing
        Dim repaired As Newtonsoft.Json.Linq.JObject = ReadWordCommandObject(fixedText)
        If repaired.GetValue(WordCommandJsonRoot, System.StringComparison.OrdinalIgnoreCase) Is Nothing Then Return Nothing
        Return reply.Substring(0, first) & fixedText & reply.Substring(finish + 1)
    End Function
End Class

Partial Public Class ThisAddIn
    Friend Async Function TranslateWordPlanReportAsync(userPrompt As System.String, lines As System.String, useSecondApi As System.Boolean,
        token As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of System.String)
        token.ThrowIfCancellationRequested()
        Dim language As System.String = Await ResolveToolingUserLanguageAsync(userPrompt, System.String.Empty, System.String.Empty, useSecondApi, True)
        token.ThrowIfCancellationRequested()
        If System.String.IsNullOrWhiteSpace(language) Then Return Nothing
        Dim result As System.String = Await LocalizeHostMessageIfNeededAsync(lines, language, useSecondApi, True, token)
        If result = lines AndAlso Not System.String.Equals(language, "en", System.StringComparison.OrdinalIgnoreCase) AndAlso
           Not language.StartsWith("en-", System.StringComparison.OrdinalIgnoreCase) Then Return Nothing
        Return result
    End Function
End Class
