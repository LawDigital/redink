' Part of "Red Ink" (Word and Excel)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.WordHelpers.IndexedPdf.vb
' Purpose: Build and review an exhibit plan from recurring printed identifiers,
'          separator sheets and changes in the kind of document.
' Architecture:
'  - Build rules from a description, an existing profile or detailed settings.
'    Offer the accepted profile as optional context for incremental AI edits.
'    Validate model proposals locally and preview before saving or scanning.
'  - Collect independent page evidence in bounded slices. Atomically checkpoint
'    completed batches beside the source, keyed by source bytes and OCR settings.
'  - Replay the evidence with configurable expressions and physical-page order.
'    A section sheet belongs to its first child. The serial component labels
'    a physical page, while the index identifies a contiguous document group.
'  - Optional semantic refinement runs on small groups within hard boundaries.
'    All output uses the existing physical-page review and verified PDF writer.
' =============================================================================
Option Strict On
Option Explicit On
Option Infer On

Imports System.Linq
Imports SLib = SharedLibrary.SharedLibrary.SharedMethods
Imports RX = System.Text.RegularExpressions.Regex
Imports RXOptions = System.Text.RegularExpressions.RegexOptions
Imports PathBudget = SharedLibrary.Agents.FilePathBudget
Imports Json = Newtonsoft.Json
Imports JArray = Newtonsoft.Json.Linq.JArray
Imports JObject = Newtonsoft.Json.Linq.JObject

Partial Public Class ThisAddIn
    Private Const IndexedMethod As System.String = "Inventory printed indexes, then plan exhibits"
    Private Const EvidenceBatch As System.Int32 = 120
    Private Const DefaultStamp As System.String = "^\s*(?<index>\d+(?:\s*[-–—]\s*\d+)+)\s*[-–—]\s*(?<page>\d+)\s*$"
    Private Const DefaultKind As System.String = ""

    Private Class IndexRules
        Public Stamp, Divider, Kind As RX
        Public Box As System.Double()
        Public Sample As System.Int32
        Public Width As System.Int32
        Public Fresh As System.Boolean
        Public Guidance As System.String
    End Class

    Private Class PageEvidence
        Public Number As System.Int32
        Public Body, NativeRegion, OcrRegion As System.String
        Public RotatedRegion As System.String = ""
        Public Weak As System.Boolean
    End Class

    Private Shared Function RuleExpression(value As System.String, requiredGroup As System.String) As RX
        If System.String.IsNullOrWhiteSpace(value) Then Return Nothing
        Dim rule As New RX(value, RXOptions.IgnoreCase Or RXOptions.CultureInvariant Or RXOptions.Multiline, System.TimeSpan.FromMilliseconds(150))
        If Not rule.GetGroupNames().Contains(requiredGroup) Then Throw New System.ArgumentException("Expression requires the named group " & requiredGroup & ".")
        Return rule
    End Function

    Private Async Function ConfigureIndexedRulesAsync(source As System.String, count As System.Int32, engine As LargePdfPages,
            work As System.String, plan As LargeSplitPlan, log As System.Action(Of System.String),
            token As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of IndexRules)
        Dim prefix = plan.NumberedDividerPrefix
        Dim divider = If(prefix.Length = 0, "", "^\s*(?<section>" & RX.Escape(prefix) & "[ \t]*\d+(?:[ \t]*[/.-][ \t]*\d+)*)[ \t]*$")
        Dim fields As SLib.InputParameter() = {
            New SLib.InputParameter("Stamp expression (index and page, empty if unused)", DefaultStamp) With {
                .ToolTipText = "Capture the document identifier in the group named index and the running page number in page. For 20-6-960, these might be 20-6 and 960."},
            New SLib.InputParameter("Separator heading expression (section)", divider) With {
                .ToolTipText = "Capture the heading of a separate divider sheet, for example HD 2/1, in the group named section."},
            New SLib.InputParameter("Document heading expression (kind, optional)", DefaultKind) With {
                .ToolTipText = "Capture a document type in the group named kind when changes of heading should split documents within the same index. Leave blank to skip heading-based splits."},
            New SLib.InputParameter("Stamp region: left, top, width, height (%)", "50,0,50,30") With {
                .ToolTipText = "Enter left, top, width and height as four percentages. For example, 50,0,50,30 selects the upper-right half of the page across its top 30 percent."},
            New SLib.InputParameter("Minimum digits per numeric component (0 = preserve)", "3") With {
                .ToolTipText = "Use 3 to format 20-6-9 as 020-006-009 in names. Use 0 to keep the original digits."},
            New SLib.InputParameter("Read pages again, including completed batches", False) With {
                .ToolTipText = "Leave off to reuse verified inventory batches with matching reading settings. Turn on to read all pages again, for example after poor readings."},
            New SLib.InputParameter("Preview physical page before scanning (0 = skip)", System.Math.Min(2, count).ToString()) With {
                .ToolTipText = "Enter the physical PDF page position of a representative stamp or divider to check the match before a long run. Enter 0 to skip the preview."},
            New SLib.InputParameter("Optional model instructions for grouping and titles", "") With {
                .ToolTipText = "Describe what should stay together or how to title exhibits. Enable the boundary model in the preceding dialog to apply this guidance."}}
        Dim profileDir = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(source), "RedInk-Split-Inventory")
        Dim profile = System.IO.Path.Combine(profileDir, "rules-" & HashBytes(System.Text.Encoding.UTF8.GetBytes(System.IO.Path.GetFileName(source))).Substring(0, 24) & ".json")
        Dim hasSaved As System.Boolean = False
        If System.IO.File.Exists(profile) Then
            Dim values As System.String() = Nothing
            Try
                values = Json.JsonConvert.DeserializeObject(Of System.String())(System.IO.File.ReadAllText(profile))
            Catch ex As Json.JsonException
                SLib.ShowCustomMessageBox("The saved rules could not be read. The form will start with the defaults.", IndexedMethod)
            End Try
            If values IsNot Nothing AndAlso (values.Length = 5 OrElse values.Length = 6) AndAlso values.All(Function(v) v IsNot Nothing) Then
                hasSaved = True
                For i As System.Int32 = 0 To 4
                    fields(i).Value = values(i)
                Next
                If values.Length = 6 Then fields(7).Value = values(5)
            End If
        End If
        Const assisted As System.String = "Describe how to split (AI)"
        Dim existing As System.String = If(hasSaved, "Use saved rules", "Use built-in rules")
        Dim editableFields = fields
        Const advanced As System.String = "Edit detailed rules"
        Dim choices As New System.Collections.Generic.List(Of System.String) From {assisted, existing, advanced}
        Const revise As System.String = "Revise saved rules with AI"
        If hasSaved Then choices.Insert(1, revise)
        Dim setup As SLib.InputParameter() = {
            New SLib.InputParameter("Rule setup", If(hasSaved, existing, assisted), choices) With {
                .ToolTipText = "Choose AI for a plain-language design, current rules to apply them directly, or detailed rules to enter expressions and the stamp region."},
            New SLib.InputParameter("Description for AI", "") With {.Multiline = True,
                .ToolTipText = "Example: HD 2/1 starts a section. In the upper-right stamp 20-6-960, 20-6 identifies the document and 960 is the page. Keep continuation pages together."},
            New SLib.InputParameter("Preview physical page (0 = skip)", fields(6).Value) With {.ToolTipText = fields(6).ToolTipText},
            New SLib.InputParameter("Read pages again, including completed batches", False) With {.ToolTipText = fields(5).ToolTipText}}
        Dim priorRequest As System.String = Nothing
        Dim priorProposal As System.String = Nothing
        Dim setupGuide As New System.Text.StringBuilder()
        setupGuide.AppendLine(assisted & " — describe a new set of rules in your language. Give a sample code, its position and what should stay together.")
        setupGuide.AppendLine(existing & " — apply the current rules directly.")
        If hasSaved Then setupGuide.AppendLine(revise & " — send the saved rules and describe only what should change.")
        setupGuide.AppendLine(advanced & " — enter exact patterns or change the area where the stamp is read.").AppendLine()
        setupGuide.Append("Preview a representative PDF page before scanning. To continue an interrupted inventory, keep the same reading settings and leave Read pages again off.")
        Do
            If Not SLib.ShowCustomVariableInputForm(setupGuide.ToString(), "Set up exhibit rules", setup) Then Return Nothing
            Dim mode = CStr(setup(0).Value)
            Dim summary As System.String = ""
            Dim basis = If(mode = advanced, editableFields, fields)
            Dim pending = basis.Select(Function(field) New SLib.InputParameter(field.Name, field.Value) With {.ToolTipText = field.ToolTipText}).ToArray()
            pending(5).Value = setup(3).Value
            pending(6).Value = setup(2).Value
            If mode = advanced Then
                If Not SLib.ShowCustomVariableInputForm("Set at least one pattern for a stamp, a separator or a document heading. If the stamp is faint, set its region and preview a page that contains it. Point at each label for group names and examples.", IndexedMethod, pending) Then Continue Do
            ElseIf mode = assisted OrElse mode = revise Then
                Dim description = CStr(setup(1).Value).Trim()
                If description.Length = 0 Then
                    SLib.ShowCustomMessageBox("Enter a description or choose the current or detailed rules.", "Set up exhibit rules")
                    Continue Do
                End If
                Dim request As System.String = description
                If mode = revise Then
                    Dim saved = New With {.stamp = CStr(fields(0).Value), .section = CStr(fields(1).Value),
                        .kind = CStr(fields(2).Value), .regionPercentCsv = CStr(fields(3).Value),
                        .width = CStr(fields(4).Value), .guidance = CStr(fields(7).Value)}
                    request = Json.JsonConvert.SerializeObject(New With {.savedRules = saved, .requestedChanges = description})
                End If
                Try
                    Dim reply As System.String
                    If System.String.Equals(request, priorRequest, System.StringComparison.Ordinal) Then
                        reply = priorProposal
                    Else
                        reply = Await GenerateIndexRulesAsync(request, mode = revise, token)
                    End If
                    summary = ApplyRuleProposal(reply, pending, count)
                    priorRequest = request
                    priorProposal = reply
                Catch ex As System.OperationCanceledException
                    token.ThrowIfCancellationRequested()
                    Return Nothing
                Catch ex As System.Exception When Not (TypeOf ex Is System.OutOfMemoryException)
                    log("rule_builder_failed type=" & ex.GetType().Name)
                    SLib.ShowCustomMessageBox("Could not prepare usable rules. " & ex.Message & System.Environment.NewLine & "Revise your description or choose detailed rules.", "Set up exhibit rules")
                    Continue Do
                End Try
            End If
            Try
                Dim r = ParseIndexRules(pending, count)
                Dim preview As System.String = ""
                If r.Sample > 0 Then preview = Await PreviewIndexAsync(engine, source, work, r, plan, log, token)
                If mode = assisted OrElse mode = revise OrElse r.Sample > 0 Then
                    Dim review = System.String.Join(System.Environment.NewLine & System.Environment.NewLine,
                        {summary, preview}.Where(Function(s) s.Length > 0))
                    If (mode = assisted OrElse mode = revise) AndAlso r.Guidance.Length > 0 AndAlso plan.Model Is Nothing Then
                        review &= System.Environment.NewLine & "Document-boundary AI is off. Only the local rules will run."
                    End If
                    Dim choice = SLib.ShowCustomYesNoBox(review, "Use these rules", "Adjust rules", IndexedMethod)
                    If choice <> 1 AndAlso choice <> 2 Then Return Nothing
                    If choice = 2 Then
                        editableFields = pending
                        setup(2).Value = pending(6).Value
                        setup(3).Value = pending(5).Value
                        Continue Do
                    End If
                End If
                If mode = existing AndAlso hasSaved Then Return r
                System.IO.Directory.CreateDirectory(profileDir)
                Dim temp = profile & "." & System.Guid.NewGuid().ToString("N") & ".tmp"
                Try
                    System.IO.File.WriteAllText(temp, Json.JsonConvert.SerializeObject(pending.Take(5).Select(Function(field) CStr(field.Value)).Concat({r.Guidance}).ToArray(), Json.Formatting.Indented))
                    If System.IO.File.Exists(profile) Then
                        System.IO.File.Replace(temp, profile, Nothing)
                    Else
                        System.IO.File.Move(temp, profile)
                    End If
                Finally
                    System.IO.File.Delete(temp)
                End Try
                Return r
            Catch ex As System.Exception When TypeOf ex Is System.ArgumentException OrElse TypeOf ex Is System.FormatException OrElse TypeOf ex Is System.OverflowException OrElse TypeOf ex Is System.Text.RegularExpressions.RegexMatchTimeoutException
                If mode = advanced Then
                    editableFields = pending
                    setup(2).Value = pending(6).Value
                    setup(3).Value = pending(5).Value
                End If
                SLib.ShowCustomMessageBox(ex.Message, IndexedMethod)
            End Try
        Loop
    End Function

    Private Shared Function ParseIndexRules(fields As SLib.InputParameter(), count As System.Int32) As IndexRules
        Dim r As New IndexRules With {.Stamp = RuleExpression(CStr(fields(0).Value), "index"), .Divider = RuleExpression(CStr(fields(1).Value), "section"),
            .Kind = RuleExpression(CStr(fields(2).Value), "kind"), .Fresh = CBool(fields(5).Value)}
        r.Guidance = CStr(fields(7).Value).Trim()
        If Not System.Int32.TryParse(CStr(fields(6).Value), r.Sample) OrElse r.Sample < 0 OrElse r.Sample > count Then Throw New System.ArgumentException("Preview page outside the source.")
        If r.Stamp Is Nothing AndAlso r.Divider Is Nothing AndAlso r.Kind Is Nothing Then Throw New System.ArgumentException("Supply at least one printed identifier, separator or document heading rule.")
        If r.Stamp IsNot Nothing AndAlso Not r.Stamp.GetGroupNames().Contains("page") Then Throw New System.ArgumentException("The stamp requires index and page groups.")
        r.Box = CStr(fields(3).Value).Split(","c).Select(Function(s) System.Double.Parse(s, System.Globalization.NumberStyles.AllowDecimalPoint Or System.Globalization.NumberStyles.AllowLeadingWhite Or System.Globalization.NumberStyles.AllowTrailingWhite, System.Globalization.CultureInfo.InvariantCulture) / 100).ToArray()
        If r.Box.Length <> 4 OrElse r.Box.Any(Function(n) Not (n >= 0 AndAlso n <= 1)) OrElse r.Box(2) <= 0 OrElse r.Box(3) <= 0 OrElse r.Box(0) + r.Box(2) > 1.0000001 OrElse r.Box(1) + r.Box(3) > 1.0000001 Then Throw New System.ArgumentException("The region must fit inside the page and have positive width and height.")
        If Not System.Int32.TryParse(CStr(fields(4).Value), r.Width) OrElse r.Width < 0 OrElse r.Width > 12 Then Throw New System.ArgumentException("Choose a width from 0 to 12.")
        Return r
    End Function

    Private Async Function GenerateIndexRulesAsync(request As System.String, revise As System.Boolean,
            token As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of System.String)
        Dim model = SLib.ResolveIsolatedSpecialTaskModel(_context, "SplitPDF")
        If model Is Nothing Then Throw New System.InvalidOperationException("No SplitPDF model is configured.")
        Const instruction As System.String =
            "Translate the user's description, in any language, into rules for a two-pass PDF exhibit splitter. Reply with one JSON object. " &
            "The host matches stamp on lines from a rectangular page region, with named .NET regex groups index and page (unsigned decimal counter). Use an empty stamp when the description only uses separators or headings. " &
            "Changes in index start a document. Preserve separators between index components. Use anchored precise regexes tolerant of whitespace and dash variants where appropriate. " &
            "section is a regex with named group section for the first line of a short unstamped sheet attached to the next document. kind is a regex with named group kind for explicit document headings. A section sheet has at most four nonempty lines and 220 characters. A change of kind splits, repeated headings of the same kind stay together. Use empty strings for unused section or kind. At least one local rule must apply. " &
            "guidance is optional plain-language guidance for the separate semantic boundary model; do not claim it runs when disabled. " &
            "Return stamp, section, kind, guidance, region (array of four percentages, left/top/width/height), width (0..12, default 0 to preserve digits), summary (plain language in the user's language, include inferred region and limitations), " &
            "and example (object). For a stamp include text, index, page with one input line and its exact expected captures as strings. For each nonempty section or kind include sectionText and sectionValue, or kindText and kindValue in example. Use the user's examples when available. " &
            "If an essential detail is missing or the request cannot be represented by these rules, return only clarification (a short question/explanation in the user's language). Do not invent new splitting capabilities."
        Dim reply As System.String
        Using progress As New SLib.OcrChunkStatusDialog("Design exhibit rules")
            Await progress.ShowAsync("Preparing rules from your description...", token)
            Using link = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(token, progress.CancellationToken)
                Dim prompt = instruction
                If revise Then prompt &= " The user message contains savedRules and requestedChanges. Apply the requested changes to those saved rules. Preserve every unaffected setting and return a complete proposal, including worked examples. regionPercentCsv lists left, top, width and height as percentages."
                reply = Await SLib.LLM(model.Context, prompt, request, Timeout:=model.TimeoutMilliseconds,
                    UseSecondAPI:=model.UsesSecondApi, Hidesplash:=True, cancellationToken:=link.Token)
                link.Token.ThrowIfCancellationRequested()
            End Using
        End Using
        Return reply
    End Function

    Private Shared Function ProposalText(obj As JObject, key As System.String, Optional allowEmpty As System.Boolean = False,
            Optional allowInteger As System.Boolean = False) As System.String
        Dim v = obj.GetValue(key, System.StringComparison.OrdinalIgnoreCase)
        If v Is Nothing OrElse v.Type = Json.Linq.JTokenType.Null Then
            If allowEmpty Then Return ""
            Throw New System.FormatException("Missing proposal field " & key & ".")
        End If
        If v.Type <> Json.Linq.JTokenType.String AndAlso Not (allowInteger AndAlso v.Type = Json.Linq.JTokenType.Integer) Then Throw New System.FormatException("Missing or invalid proposal field " & key & ".")
        Dim value = v.ToString().Trim()
        If value.Length > 4096 OrElse (value.Length = 0 AndAlso Not allowEmpty) Then Throw New System.FormatException("Invalid proposal field " & key & ".")
        Return value
    End Function

    Private Shared Function ApplyRuleProposal(reply As System.String, fields As SLib.InputParameter(), count As System.Int32) As System.String
        Dim body = If(reply, "").Trim()
        If body.Length > 32768 Then Throw New System.FormatException("The rule proposal exceeds the supported size.")
        Dim fence = RX.Match(body, "\A```(?:json)?\s*([\s\S]*?)\s*```\z", RXOptions.IgnoreCase)
        If fence.Success Then body = fence.Groups(1).Value
        Dim proposal = JObject.Parse(body)
        Dim clarification = proposal.GetValue("clarification", System.StringComparison.OrdinalIgnoreCase)
        If clarification IsNot Nothing AndAlso clarification.Type <> Json.Linq.JTokenType.Null Then Throw New System.ArgumentException(ProposalText(proposal, "clarification"))
        fields(0).Value = ProposalText(proposal, "stamp", True)
        fields(1).Value = ProposalText(proposal, "section", True)
        fields(2).Value = ProposalText(proposal, "kind", True)
        fields(7).Value = ProposalText(proposal, "guidance", True)
        Dim region = TryCast(proposal.GetValue("region", System.StringComparison.OrdinalIgnoreCase), JArray)
        If region Is Nothing OrElse region.Count <> 4 OrElse region.Any(Function(v) v.Type <> Newtonsoft.Json.Linq.JTokenType.Integer AndAlso v.Type <> Newtonsoft.Json.Linq.JTokenType.Float) Then Throw New System.FormatException("The proposal needs four region percentages.")
        fields(3).Value = System.String.Join(",", region.Select(Function(v) v.ToString(Json.Formatting.None)))
        If proposal.GetValue("width", System.StringComparison.OrdinalIgnoreCase) Is Nothing Then Throw New System.FormatException("The proposal is missing number formatting.")
        fields(4).Value = proposal.GetValue("width", System.StringComparison.OrdinalIgnoreCase).ToString()
        Dim r = ParseIndexRules(fields, count)
        Dim example = TryCast(proposal.GetValue("example", System.StringComparison.OrdinalIgnoreCase), JObject)
        If example Is Nothing Then Throw New System.FormatException("The proposal needs worked examples.")
        Dim review As New System.Text.StringBuilder(ProposalText(proposal, "summary"))
        If r.Stamp IsNot Nothing Then
            Dim stamp = ProposalText(example, "text")
            Dim key = ProposalText(example, "index", allowInteger:=True)
            Dim serial = ProposalText(example, "page", allowInteger:=True)
            Dim m = r.Stamp.Match(stamp)
            Dim pageNumber As System.Int64
            If stamp.Contains(Microsoft.VisualBasic.vbCr) OrElse stamp.Contains(Microsoft.VisualBasic.vbLf) OrElse r.Stamp.IsMatch("") OrElse Not m.Success OrElse m.Groups("index").Value <> key OrElse m.Groups("page").Value <> serial OrElse
                Not System.Int64.TryParse(serial, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, pageNumber) Then
                Throw New System.FormatException("The proposed stamp rule fails its worked example.")
            End If
            review.AppendLine().Append("Stamp  ").Append(stamp).Append("   →   Index  ").Append(key).Append("   Page  ").Append(serial)
        End If
        For Each group In {"section", "kind"}
            Dim rule = If(group = "section", r.Divider, r.Kind)
            If rule Is Nothing Then Continue For
            Dim sample = ProposalText(example, group & "Text")
            Dim expected = ProposalText(example, group & "Value")
            Dim m = rule.Match(sample)
            If sample.Contains(Microsoft.VisualBasic.vbCr) OrElse sample.Contains(Microsoft.VisualBasic.vbLf) OrElse rule.IsMatch("") OrElse Not m.Success OrElse m.Groups(group).Value <> expected Then Throw New System.FormatException("The proposed " & group & " rule fails its worked example.")
            review.AppendLine().Append(If(group = "section", "Separator  ", "Document heading  ")).Append(sample).Append("   →   ").Append(expected)
        Next
        Return review.ToString()
    End Function

    Private Async Function PreviewIndexAsync(engine As LargePdfPages, source As System.String, work As System.String, rules As IndexRules,
            plan As LargeSplitPlan, log As System.Action(Of System.String), token As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of System.String)
        Dim probe As New LargeSplitPlan With {.OcrTag = plan.OcrTag, .NumberedDividerPrefix = plan.NumberedDividerPrefix}
        Using progress As New SLib.OcrChunkStatusDialog(IndexedMethod)
            Await progress.ShowAsync("Reading preview page...", token)
            Using linked = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(token, progress.CancellationToken)
                Dim rows = Await CollectIndexBatch(engine, source, work, rules.Sample, rules.Sample, probe, rules, progress, log, linked.Token)
                Dim p = InterpretPage(rows(0), rules)
                Dim preview = "Physical page " & rules.Sample.ToString() & System.Environment.NewLine &
                    "Section: " & p.Section & "   Heading: " & p.Kind
                If rules.Stamp IsNot Nothing Then
                    preview &= System.Environment.NewLine & "Printed identifier: " & If(p.Conflict, "(conflicting readings)", If(p.Stamp.Length = 0, "(unread)", p.Stamp)) &
                        System.Environment.NewLine & "Native region: " & Excerpt(p.Row.NativeRegion) &
                        System.Environment.NewLine & "Windows OCR region: " & Excerpt(p.Row.OcrRegion) &
                        If(System.String.IsNullOrWhiteSpace(p.Row.RotatedRegion), "", System.Environment.NewLine & "Rotated region: " & Excerpt(p.Row.RotatedRegion))
                End If
                If p.Section.Length = 0 AndAlso p.Stamp.Length = 0 AndAlso p.Kind.Length = 0 Then
                    preview &= System.Environment.NewLine & "No rule matched this page. Choose Adjust rules to preview a representative page or refine your description."
                End If
                Return preview
            End Using
        End Using
    End Function

    Private Shared Function HashBytes(bytes As System.Byte()) As System.String
        Using hash = System.Security.Cryptography.SHA256.Create()
            Return System.BitConverter.ToString(hash.ComputeHash(bytes)).Replace("-", "")
        End Using
    End Function

    Private Shared Function SourceIdentity(lease As System.IO.FileStream, token As System.Threading.CancellationToken) As System.String
        Using hash = System.Security.Cryptography.SHA256.Create()
            Dim buffer(CInt(System.Math.Max(1L, System.Math.Min(1048576L, lease.Length))) - 1) As System.Byte
            lease.Position = 0
            Do
                token.ThrowIfCancellationRequested()
                Dim n = lease.Read(buffer, 0, buffer.Length)
                If n = 0 Then Exit Do
                hash.TransformBlock(buffer, 0, n, buffer, 0)
            Loop
            hash.TransformFinalBlock(buffer, 0, 0)
            Return System.BitConverter.ToString(hash.Hash).Replace("-", "")
        End Using
    End Function

    Private Shared Function NativeIndexRegion(page As UglyToad.PdfPig.Content.Page, box As System.Double()) As System.String
        Dim bounds = page.CropBox.GetVisibleBounds(page.Rotation)
        Dim words = page.GetWords().Where(Function(w)
            Dim x = ((w.BoundingBox.Left + w.BoundingBox.Right) / 2 - bounds.Left) / bounds.Width
            Dim y = (bounds.Top - (w.BoundingBox.Top + w.BoundingBox.Bottom) / 2) / bounds.Height
            Return x >= box(0) AndAlso x <= box(0) + box(2) AndAlso y >= box(1) AndAlso y <= box(1) + box(3)
        End Function).OrderByDescending(Function(w) w.BoundingBox.Bottom).ToList()
        Dim lines As New System.Collections.Generic.List(Of System.String)()
        While words.Count > 0 AndAlso lines.Count < 100
            Dim y = words(0).BoundingBox.Bottom
            Dim tolerance = System.Math.Max(1, words(0).BoundingBox.Height * 0.42)
            Dim line = words.TakeWhile(Function(w) y - w.BoundingBox.Bottom <= tolerance).OrderBy(Function(w) w.BoundingBox.Left).ToArray()
            lines.Add(System.String.Join(" ", line.Select(Function(w) w.Text)))
            words.RemoveRange(0, line.Length)
        End While
        Return LimitRegion(System.String.Join(Microsoft.VisualBasic.vbLf, lines))
    End Function

    Private Shared Function LimitRegion(value As System.String) As System.String
        Return If(value.Length <= 4000, value, value.Substring(0, 2000) & Microsoft.VisualBasic.vbLf & value.Substring(value.Length - 2000))
    End Function

    Private Async Function CollectIndexBatch(engine As LargePdfPages, source As System.String, work As System.String, first As System.Int32, last As System.Int32,
            plan As LargeSplitPlan, rules As IndexRules, progress As SLib.OcrChunkStatusDialog, log As System.Action(Of System.String),
            token As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of PageEvidence())
        Dim rows As New System.Collections.Generic.List(Of PageEvidence)()
        Dim slice = System.IO.Path.Combine(work, "inventory.pdf")
        Dim localSource = source
        Dim offset As System.Int32 = 0
        Dim block = System.IO.Path.Combine(work, "inventory-block.pdf")
        System.IO.File.Delete(block)
        Dim hasBlock = Await engine.CopyPagesAsync(source, first, last, block, token, 256L * 1024 * 1024).ConfigureAwait(False)
        If hasBlock Then
            localSource = block
            offset = first - 1
        Else
            System.IO.File.Delete(block)
        End If
        Dim useEntireBlock = hasBlock AndAlso New System.IO.FileInfo(block).Length <= MaxSliceBytes
        Dim cursor = first
        While cursor <= last
            Dim size = System.Math.Min(ScanPages, last - cursor + 1)
            Dim fits As System.Boolean
            If useEntireBlock Then
                size = last - first + 1
                slice = block
                fits = True
            Else
                Do
                    System.IO.File.Delete(slice)
                    fits = Await engine.CopyPagesAsync(localSource, cursor - offset, cursor + size - 1 - offset, slice, token, MaxSliceBytes).ConfigureAwait(False)
                    If fits OrElse size = 1 Then Exit Do
                    size = (size + 1) \ 2
                Loop
            End If
            Dim body(size - 1) As System.String
            Dim zones(size - 1) As System.String
            Dim image(size - 1) As System.Boolean
            If fits Then
                body = Await ReadLargePdfSliceAsync(slice, cursor, size, plan, progress, log, token).ConfigureAwait(False)
                If rules.Stamp IsNot Nothing Then
                    Try
                        Using pdf = UglyToad.PdfPig.PdfDocument.Open(slice)
                            For i As System.Int32 = 0 To size - 1
                                token.ThrowIfCancellationRequested()
                                Dim pg = pdf.GetPage(i + 1)
                                zones(i) = NativeIndexRegion(pg, rules.Box)
                                image(i) = pg.GetImages().Any()
                            Next
                        End Using
                    Catch ex As System.Exception When Not (TypeOf ex Is System.OperationCanceledException OrElse TypeOf ex Is System.OutOfMemoryException)
                        log("index_geometry_failed first=" & cursor.ToString() & " type=" & ex.GetType().Name)
                    End Try
                End If
            Else
                System.IO.File.Delete(slice)
                Await engine.CopyPagesAsync(localSource, cursor - offset, cursor - offset, slice, token).ConfigureAwait(False)
                plan.Review.Add(cursor)
                If plan.OcrTag IsNot Nothing Then
                    Try
                        Dim read = Await SLib.ReadSelectedPdfPagesWithRouteAsync(slice, New System.String() {""}, New System.Int32() {1}, _context, token, SLib.OcrRoute.Windows, plan.OcrTag).ConfigureAwait(False)
                        If read.PageTexts.Count = 1 Then body(0) = Excerpt(read.PageTexts(0))
                    Catch ex As System.Exception When Not (TypeOf ex Is System.OperationCanceledException OrElse TypeOf ex Is System.OutOfMemoryException)
                        log("oversized_body_unavailable page=" & cursor.ToString())
                    End Try
                End If
            End If
            Dim cropNumbers = System.Linq.Enumerable.Range(1, size).Where(Function(n) rules.Stamp IsNot Nothing AndAlso (image(n - 1) OrElse Not rules.Stamp.IsMatch(If(zones(n - 1), "").Replace(Microsoft.VisualBasic.vbCr, "")))).ToArray()
            Dim rotated(size - 1) As System.String
            Dim crops As New System.Collections.Generic.Dictionary(Of System.Int32, System.String)()
            If rules.Stamp IsNot Nothing AndAlso plan.OcrTag IsNot Nothing AndAlso cropNumbers.Length > 0 Then
                Try
                    Dim startPage = cursor
                    crops = Await SLib.ReadPdfIndexRegionsAsync(slice, cropNumbers, rules.Box, plan.OcrTag, token,
                        Sub(n, detail) log("index_region_ocr_failed page=" & (startPage + n - 1).ToString() & " type=" & detail),
                        Function(n, upright) rules.Stamp.IsMatch(If(zones(n - 1), "")) OrElse rules.Stamp.IsMatch(upright.Replace(Microsoft.VisualBasic.vbCr, "")),
                        Sub(n, evidence) rotated(n - 1) = LimitRegion(evidence)).ConfigureAwait(False)
                Catch ex As System.Exception When Not (TypeOf ex Is System.OperationCanceledException OrElse TypeOf ex Is System.OutOfMemoryException)
                    log("index_region_batch_failed first=" & cursor.ToString() & " type=" & ex.GetType().Name)
                End Try
            End If
            For i As System.Int32 = 0 To size - 1
                Dim crop As System.String = Nothing
                Dim obtained = crops.TryGetValue(i + 1, crop)
                Dim failed = rules.Stamp IsNot Nothing AndAlso plan.OcrTag IsNot Nothing AndAlso Not obtained AndAlso cropNumbers.Contains(i + 1)
                rows.Add(New PageEvidence With {.Number = cursor + i, .Body = If(body(i), ""), .NativeRegion = If(zones(i), ""),
                    .OcrRegion = LimitRegion(If(crop, "")), .RotatedRegion = If(rotated(i), ""), .Weak = failed OrElse plan.Review.Contains(cursor + i)})
            Next
            cursor += size
        End While
        System.IO.File.Delete(block)
        Return rows.ToArray()
    End Function

    Private Shared Function LoadEvidence(file As System.String, first As System.Int32, last As System.Int32) As PageEvidence()
        If New System.IO.FileInfo(file).Length > 16L * 1024 * 1024 Then Throw New System.IO.InvalidDataException("Inventory batch exceeds the evidence limit.")
        Dim lines = System.IO.File.ReadAllLines(file, System.Text.Encoding.UTF8)
        If lines.Length <> 2 OrElse lines(0) <> HashBytes(System.Text.Encoding.UTF8.GetBytes(lines(1))) Then Throw New System.IO.InvalidDataException("Invalid inventory batch checksum.")
        Dim rows = Json.JsonConvert.DeserializeObject(Of PageEvidence())(lines(1))
        If rows Is Nothing OrElse rows.Length <> last - first + 1 Then Throw New System.IO.InvalidDataException("Incomplete inventory batch.")
        For i As System.Int32 = 0 To rows.Length - 1
            Dim r = rows(i)
            If r Is Nothing OrElse r.Number <> first + i OrElse r.Body Is Nothing OrElse r.NativeRegion Is Nothing OrElse r.OcrRegion Is Nothing Then Throw New System.IO.InvalidDataException("Invalid inventory page.")
        Next
        Return rows
    End Function

    Private Shared Function BatchPath(folder As System.String, first As System.Int32) As System.String
        Return System.IO.Path.Combine(folder, first.ToString("D8") & ".json")
    End Function

    Private Async Function ScanIndexedAsync(engine As LargePdfPages, source As System.String, count As System.Int32, work As System.String, fingerprint As System.String,
            rules As IndexRules, plan As LargeSplitPlan, progress As SLib.OcrChunkStatusDialog, log As System.Action(Of System.String),
            token As System.Threading.CancellationToken) As System.Threading.Tasks.Task
        Dim extraction = Json.JsonConvert.SerializeObject(New With {.version = If(rules.Stamp Is Nothing, 2, 1), .source = fingerprint, .pages = count, .region = rules.Box, .language = plan.OcrTag, .modelOcr = plan.ModelOcr, .prefix = plan.NumberedDividerPrefix})
        Dim folder = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(source), "RedInk-Split-Inventory", HashBytes(System.Text.Encoding.UTF8.GetBytes(extraction)).Substring(0, 32))
        System.IO.Directory.CreateDirectory(folder)
        Using guard As New System.IO.FileStream(System.IO.Path.Combine(folder, "inventory.lock"), System.IO.FileMode.OpenOrCreate, System.IO.FileAccess.ReadWrite, System.IO.FileShare.None)
            System.IO.File.WriteAllText(System.IO.Path.Combine(folder, "source.json"), extraction)
            progress.SetProgress(0, count)
            For first As System.Int32 = 1 To count Step EvidenceBatch
                token.ThrowIfCancellationRequested()
                Dim last = System.Math.Min(count, first + EvidenceBatch - 1)
                Dim file = BatchPath(folder, first)
                Dim valid = False
                If Not rules.Fresh AndAlso System.IO.File.Exists(file) Then
                    Try
                        LoadEvidence(file, first, last)
                        valid = True
                    Catch ex As System.Exception When TypeOf ex Is System.IO.InvalidDataException OrElse TypeOf ex Is Json.JsonException
                        log("rebuild_invalid_batch first=" & first.ToString())
                    End Try
                End If
                If Not valid Then
                    progress.UpdateStatus($"Collecting page evidence {first}–{last} of {count}")
                    Dim rows = Await CollectIndexBatch(engine, source, work, first, last, plan, rules, progress, log, token).ConfigureAwait(False)
                    Dim jsonText = Json.JsonConvert.SerializeObject(rows, New Json.JsonSerializerSettings With {.StringEscapeHandling = Json.StringEscapeHandling.EscapeNonAscii})
                    Dim tmp = file & ".partial"
                    System.IO.File.WriteAllLines(tmp, {HashBytes(System.Text.Encoding.UTF8.GetBytes(jsonText)), jsonText}, New System.Text.UTF8Encoding(False))
                    If System.IO.File.Exists(file) Then
                        System.IO.File.Replace(tmp, file, Nothing)
                    Else
                        System.IO.File.Move(tmp, file)
                    End If
                End If
                If valid Then progress.UpdateStatus($"Reusing page evidence {first}–{last} of {count}")
                progress.SetProgress(last, count, valid)
            Next
            log("index_inventory_complete pages=" & count.ToString())
            progress.UpdateStatus("Planning exhibits from saved page evidence")
            progress.SetPhase("Applying exhibit rules")
            progress.SetProgress(0, count)
            Await PlanIndexedAsync(folder, count, rules, plan, progress, log, token).ConfigureAwait(False)
            progress.UpdateStatus("Writing the proposed page plan")
            progress.SetProgress(0, count)
            Dim report = System.IO.Path.Combine(folder, "proposed-page-plan.tsv")
            Dim temp = report & ".partial"
            Using writer As New System.IO.StreamWriter(temp, False, New System.Text.UTF8Encoding(True))
                writer.WriteLine(System.String.Join(Microsoft.VisualBasic.vbTab, {"physical_page", "section_sheet", "printed_identifier", "document_key", "kind", "review", "proposed_start", "proposed_title", "stamp_status", "native_region", "ocr_region", "rotated_ocr_region"}))
                For Each p In InventoryPages(folder, count, rules)
                    token.ThrowIfCancellationRequested()
                    If p.Row.Number Mod EvidenceBatch = 0 OrElse p.Row.Number = count Then progress.SetProgress(p.Row.Number, count)
                    Dim title As System.String = Nothing
                    Dim start = plan.Starts.TryGetValue(p.Row.Number, title)
                    writer.WriteLine(System.String.Join(Microsoft.VisualBasic.vbTab, {p.Row.Number.ToString(), CleanSplitTitle(p.Section), CleanSplitTitle(p.Stamp),
                        CleanSplitTitle(p.Key), CleanSplitTitle(p.Kind), plan.Review.Contains(p.Row.Number).ToString(), start.ToString(), CleanSplitTitle(title),
                        If(p.Conflict, "conflict", If(p.Stamp.Length > 0, "read", If(p.Section.Length > 0, "separator", If(rules.Stamp Is Nothing, "unused", "missing")))),
                        RX.Replace(p.Row.NativeRegion, "[\p{Cc}]+", " "), RX.Replace(p.Row.OcrRegion, "[\p{Cc}]+", " "), RX.Replace(If(p.Row.RotatedRegion, ""), "[\p{Cc}]+", " ")}))
                Next
            End Using
            If System.IO.File.Exists(report) Then
                System.IO.File.Replace(temp, report, Nothing)
            Else
                System.IO.File.Move(temp, report)
            End If
            plan.Notices.Add("Page-by-page proposed plan: " & report)
        End Using
    End Function

    Private Class IndexedPage
        Public Row As PageEvidence
        Public Key, Stamp, Section, Kind, Title As System.String
        Public Serial As System.Int64
        Public Conflict As System.Boolean
    End Class

    Private Shared Function IndexComponent(value As System.String, width As System.Int32) As System.String
        Dim normalized = RX.Replace(value.Trim(), "[ \t]*[-–—][ \t]*", "-")
        Return RX.Replace(normalized, "[0-9]+", Function(m) m.Value.PadLeft(width, "0"c))
    End Function

    Private Shared Function InterpretPage(row As PageEvidence, rules As IndexRules) As IndexedPage
        Dim p As New IndexedPage With {.Row = row, .Key = "", .Stamp = "", .Section = "", .Title = "", .Kind = ""}
        Dim found As New System.Collections.Generic.Dictionary(Of System.String, System.Tuple(Of System.String, System.Int64))(System.StringComparer.OrdinalIgnoreCase)
        Dim regions = {row.NativeRegion, row.OcrRegion, If(row.RotatedRegion, "")}
        For i As System.Int32 = 0 To regions.Length - 1
            If rules.Stamp Is Nothing OrElse (i = 2 AndAlso (found.Count > 0 OrElse p.Conflict)) Then Exit For
            Dim region = regions(i)
            For Each m As System.Text.RegularExpressions.Match In rules.Stamp.Matches(region.Replace(Microsoft.VisualBasic.vbCr, ""))
                Dim key = IndexComponent(m.Groups("index").Value, rules.Width)
                Dim serial = m.Groups("page").Value.Trim()
                Dim n As System.Int64
                If key.Length = 0 OrElse Not System.Int64.TryParse(serial, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, n) Then
                    p.Conflict = True
                Else
                    found(key & "-" & IndexComponent(serial, rules.Width)) = System.Tuple.Create(key, n)
                End If
            Next
        Next
        If found.Count = 1 AndAlso Not p.Conflict Then
            Dim hit = found.First()
            p.Key = hit.Value.Item1
            p.Serial = hit.Value.Item2
            p.Stamp = hit.Key
        ElseIf found.Count > 1 Then
            p.Conflict = True
        End If
        Dim lines = row.Body.Replace(Microsoft.VisualBasic.vbCr, Microsoft.VisualBasic.vbLf).Split({Microsoft.VisualBasic.ChrW(10)}, System.StringSplitOptions.RemoveEmptyEntries).
            Select(Function(line) line.Trim()).Where(Function(line) line.Length > 0).ToArray()
        If lines.Length > 0 AndAlso lines.Length <= 4 AndAlso row.Body.Length <= 220 AndAlso rules.Divider IsNot Nothing AndAlso found.Count = 0 AndAlso Not p.Conflict Then
            Dim heading = rules.Divider.Match(lines(0))
            If heading.Success Then p.Section = heading.Groups("section").Value.Trim()
        End If
        For Each line In lines
            If p.Section.Length > 0 AndAlso line = lines(0) Then Continue For
            If (rules.Stamp IsNot Nothing AndAlso rules.Stamp.IsMatch(line)) OrElse RX.IsMatch(line, "\A[\da-fA-F-]{24,}\z") Then Continue For
            If p.Title.Length = 0 AndAlso line.Count(Function(c) System.Char.IsLetter(c)) >= 3 Then p.Title = CleanSplitTitle(line)
            If rules.Kind IsNot Nothing Then
                Dim heading = rules.Kind.Match(line)
                If heading.Success Then
                    Dim kind = heading.Groups("kind").Value.Trim()
                    If p.Kind.Length > 0 AndAlso Not System.String.Equals(p.Kind, kind, System.StringComparison.OrdinalIgnoreCase) Then p.Conflict = True
                    p.Kind = kind
                End If
            End If
        Next
        Return p
    End Function

    Private Shared Iterator Function InventoryPages(folder As System.String, count As System.Int32, rules As IndexRules) As System.Collections.Generic.IEnumerable(Of IndexedPage)
        For first As System.Int32 = 1 To count Step EvidenceBatch
            For Each row In LoadEvidence(BatchPath(folder, first), first, System.Math.Min(first + EvidenceBatch - 1, count))
                Yield InterpretPage(row, rules)
            Next
        Next
    End Function

    Private Class IndexState
        Public Key As System.String = ""
        Public Section As System.String = ""
        Public Caption As System.String = ""
        Public Kind As System.String = ""
        Public Child As System.Int32
        Public GroupStart As System.Int32 = 1
        Public UnstampedTitle As System.String = Nothing
        Public FirstContent As System.Int32 = 1
        Public AwaitingContent As System.Boolean
        Public Serial As System.Int64 = -1
        Public ReadOnly Window As New System.Collections.Generic.List(Of IndexedPage)()
        Public ReadOnly Before As New System.Collections.Generic.List(Of IndexedPage)()
    End Class

    Private Shared Function IndexTitle(state As IndexState, p As IndexedPage, title As System.String) As System.String
        Dim parts As New System.Collections.Generic.List(Of System.String)()
        If state.Section.Length > 0 Then parts.Add(state.Section & "/" & state.Child.ToString(System.Globalization.CultureInfo.InvariantCulture))
        If p.Stamp.Length > 0 Then parts.Add(p.Stamp)
        If title.Length > 0 Then parts.Add(title)
        If parts.Count = 0 Then parts.Add("Page " & p.Row.Number.ToString())
        Return CleanSplitTitle(System.String.Join(" - ", parts))
    End Function

    Private Shared Async Function FlushIndexedAsync(state As IndexState, plan As LargeSplitPlan, log As System.Action(Of System.String),
            token As System.Threading.CancellationToken, Optional lookahead As IndexedPage = Nothing) As System.Threading.Tasks.Task
        If state.Window.Count = 0 Then Return
        If plan.Model IsNot Nothing AndAlso plan.ConsecutiveFailures < 2 Then
            Dim pages As New JArray()
            Dim targets As New System.Collections.Generic.List(Of System.Int32)()
            Dim context = state.Before.Concat(state.Window)
            If lookahead IsNot Nothing Then context = context.Concat({lookahead})
            For Each p In context
                Dim isTarget = state.Window.Contains(p) AndAlso p.Row.Number > state.GroupStart AndAlso p.Row.Number <> state.FirstContent AndAlso p.Section.Length = 0 AndAlso p.Row.Body.Length > 0
                If isTarget Then targets.Add(p.Row.Number)
                pages.Add(New JObject From {{"page", p.Row.Number}, {"role", If(isTarget, "assess document kind", "context")}, {"text", p.Row.Body}})
            Next
            If targets.Count > 0 Then
                Dim accepted As New System.Collections.Generic.Dictionary(Of System.Int32, System.String)()
                Dim complete = Await ResolveLargePdfTargetsAsync(pages, targets, plan, accepted, log, token).ConfigureAwait(False)
                plan.ConsecutiveFailures = If(complete, 0, plan.ConsecutiveFailures + 1)
                For Each p In state.Window
                    If accepted.ContainsKey(p.Row.Number) Then
                        state.Child += 1
                        plan.Starts(p.Row.Number) = IndexTitle(state, p, accepted(p.Row.Number))
                        plan.LastStart = p.Row.Number
                    End If
                Next
                If plan.ConsecutiveFailures = 2 Then plan.Notices.Add("Semantic analysis stopped after two incomplete windows. Check subsequent document kinds.")
            End If
        ElseIf plan.Model IsNot Nothing Then
            For Each p In state.Window
                plan.Review.Add(p.Row.Number)
            Next
        End If
        state.Before.AddRange(state.Window)
        If state.Before.Count > 2 Then state.Before.RemoveRange(0, state.Before.Count - 2)
        state.Window.Clear()
    End Function

    Private Shared Async Function PlanIndexedAsync(folder As System.String, count As System.Int32, rules As IndexRules, plan As LargeSplitPlan,
            progress As SLib.OcrChunkStatusDialog, log As System.Action(Of System.String), token As System.Threading.CancellationToken) As System.Threading.Tasks.Task
        plan.GroupingGuidance = rules.Guidance
        Dim st As New IndexState()
        plan.Notices.Add("Names use the separator and child number, first observed printed identifier, and a heading or suggested title. Review page starts, missing stamps and proposed names.")
        If rules.Kind Is Nothing AndAlso plan.Model Is Nothing Then plan.Notices.Add("Document-kind subdivision is off. Add starts manually or supply a heading expression or enable semantic analysis.")
        Using it = InventoryPages(folder, count, rules).GetEnumerator()
            If Not it.MoveNext() Then Throw New System.IO.InvalidDataException("Empty page inventory.")
            Dim current = it.Current
            Do
                token.ThrowIfCancellationRequested()
                Dim following As IndexedPage = If(it.MoveNext(), it.Current, Nothing)
                Dim n = current.Row.Number
                If current.Row.Weak OrElse current.Conflict Then plan.Review.Add(n)
                If current.Section.Length > 0 AndAlso st.AwaitingContent AndAlso current.Section.StartsWith(st.Section & "/", System.StringComparison.OrdinalIgnoreCase) Then
                    ' An unstamped child heading after its parent can also be another divider.
                    current.Title = If(current.Title.Length > 0, current.Title, current.Section)
                    current.Section = ""
                    plan.Review.Add(n)
                End If
                If current.Section.Length > 0 AndAlso st.AwaitingContent Then plan.Review.Add(st.GroupStart)
                Dim sectionStart = current.Section.Length > 0
                Dim changedKey = current.Key.Length > 0 AndAlso st.Key.Length > 0 AndAlso Not System.String.Equals(current.Key, st.Key, System.StringComparison.OrdinalIgnoreCase)
                If changedKey AndAlso following IsNot Nothing AndAlso System.String.Equals(following.Key, st.Key, System.StringComparison.OrdinalIgnoreCase) Then
                    ' An isolated contradictory stamp is a review candidate, including real one-page exhibits.
                    plan.Review.Add(n)
                End If
                Dim changedKind = current.Kind.Length > 0 AndAlso st.Kind.Length > 0 AndAlso Not System.String.Equals(current.Kind, st.Kind, System.StringComparison.OrdinalIgnoreCase)
                If sectionStart OrElse ((changedKey OrElse changedKind) AndAlso Not st.AwaitingContent) Then
                    Await FlushIndexedAsync(st, plan, log, token).ConfigureAwait(False)
                    st.Before.Clear()
                    st.UnstampedTitle = Nothing
                    st.GroupStart = n
                    plan.LastStart = n
                    If sectionStart Then
                        st.Section = current.Section
                        st.Caption = current.Title
                        st.Child = 0
                        st.Key = ""
                        st.Kind = ""
                        st.Serial = -1
                        st.AwaitingContent = True
                        plan.Starts(n) = CleanSplitTitle(current.Section & " " & current.Title)
                    Else
                        st.Child += 1
                        plan.Starts(n) = IndexTitle(st, current, If(current.Kind.Length > 0, current.Kind, current.Title))
                        If changedKey Then st.Kind = ""
                    End If
                End If
                If Not sectionStart Then
                    If current.Key.Length = 0 Then
                        If rules.Stamp IsNot Nothing Then plan.Review.Add(n)
                    Else
                        If Not changedKey AndAlso st.Serial >= 0 AndAlso current.Serial - st.Serial <> 1 Then plan.Review.Add(n)
                        st.Serial = current.Serial
                        st.Key = current.Key
                        If st.UnstampedTitle IsNot Nothing AndAlso plan.LastStart = st.GroupStart Then
                            plan.Starts(st.GroupStart) = IndexTitle(st, current, st.UnstampedTitle)
                            st.UnstampedTitle = Nothing
                        End If
                    End If
                    If current.Kind.Length > 0 Then st.Kind = current.Kind
                    If st.AwaitingContent AndAlso (current.Key.Length > 0 OrElse current.Title.Length > 0) Then
                        st.AwaitingContent = False
                        st.FirstContent = n
                        st.Child = 1
                        Dim title = If(current.Kind.Length > 0, current.Kind, If(st.Caption.Length > 0, st.Caption, current.Title))
                        plan.Starts(st.GroupStart) = IndexTitle(st, current, title)
                        If current.Stamp.Length = 0 Then st.UnstampedTitle = title
                    ElseIf n = 1 Then
                        st.Child = 1
                        Dim firstTitle = If(current.Kind.Length > 0, current.Kind, current.Title)
                        plan.Starts(n) = IndexTitle(st, current, firstTitle)
                        If current.Stamp.Length = 0 Then st.UnstampedTitle = firstTitle
                    End If
                End If
                st.Window.Add(current)
                If st.Window.Count >= ScanPages Then
                    ' Context ends at a known hierarchy or index boundary.
                    Dim nextContext = If(following IsNot Nothing AndAlso following.Section.Length = 0 AndAlso
                        (following.Key.Length = 0 OrElse following.Key = st.Key), following, Nothing)
                    Await FlushIndexedAsync(st, plan, log, token, nextContext).ConfigureAwait(False)
                End If
                If n Mod EvidenceBatch = 0 OrElse following Is Nothing Then progress.SetProgress(n, count)
                current = following
                If current Is Nothing Then Exit Do
            Loop
        End Using
        Await FlushIndexedAsync(st, plan, log, token).ConfigureAwait(False)
        If st.AwaitingContent Then plan.Review.Add(st.GroupStart)
        log("indexed_plan starts=" & plan.Starts.Count.ToString() & " review=" & plan.Review.Count.ToString())
    End Function
End Class
