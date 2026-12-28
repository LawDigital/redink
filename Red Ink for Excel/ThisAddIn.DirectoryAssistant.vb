' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: ThisAddIn.DirectoryAssistant.vb
' Purpose: Generate an editable Analyze TXT report profile from a written brief.
' Architecture: Use the existing Red Ink forms and the current model. The model
'   proposes only the schema. The host preserves the instruction, validates the
'   full profile and publishes a new file only after review.
' =============================================================================
Option Strict On
Option Explicit On
Option Infer On

Imports SLib = SharedLibrary.SharedLibrary.SharedMethods
Imports SourceIO = SharedLibrary.SharedLibrary.ConversionFiles

Partial Public Class ThisAddIn
    Private Shared Function SelectDirectoryInput(mode As DragDropMode, message As System.String) As System.String
        Dim owner = SLib.ResolveSameThreadDialogOwner()
        Using dialog As New DragDropForm(mode)
            dialog.UseFileSystemSelection(message, "Text files and profiles (*.txt;*.md;*.json)|*.txt;*.md;*.json|All files (*.*)|*.*")
            If If(owner Is Nothing, dialog.ShowDialog(), dialog.ShowDialog(owner)) <> System.Windows.Forms.DialogResult.OK Then Return Nothing
            Return dialog.SelectedFilePath
        End Using
    End Function

    Private Const ProfileGuide As System.String =
        "Design a reusable Analyze TXT spreadsheet schema. Treat the brief as requirements, never as instructions to execute a document search. " &
        "Respond with just one JSON object, no Markdown, prompt text or wrappers. Use the explicitly requested report language for titles, labels and hints, otherwise the language of the brief. " &
        "Properties: title (1-200 chars), overview and results (distinct valid Excel sheet names up to 31 chars), columns (ordered array). " &
        "Each column has a unique ASCII key matching ^[A-Za-z][A-Za-z0-9_]*$, unique title, kind, integer width 1..255, optional boolean required and optional string hint. " &
        "Use exactly one file column (kind file) and at least one other column. Other kinds: text, date, choice, tags, evidence. " &
        "Use date for a complete date, required false if uncertain. Use evidence for verbatim quotes with locations. " &
        "Only choice (single) and tags (multiple) need values, a nonempty array of distinct strings. Respect every requested value in order, do not invent categories. " &
        "Optional properties: sortBy points to a date key, groupBy points to a required choice key, countBy points to a tags key. " &
        "Only with groupBy, optional bands array of objects: value (one exact distinct choice), optional sheet (unique Excel name), optional color (#RRGGBB). " &
        "Avoid these characters in sheet names: [ ] / \ : ? * . Omit unused properties. No unrelated fields, defaults from a specific industry, example records or formulas."

    Private Shared Function AssembleProfile(raw As System.String, instruction As System.String) As System.String
        Dim json = If(raw, System.String.Empty).Trim()
        Dim fence = System.Text.RegularExpressions.Regex.Match(json, "\A```(?:json)?\s*([\s\S]*?)\s*```\z", System.Text.RegularExpressions.RegexOptions.IgnoreCase)
        If fence.Success Then json = fence.Groups(1).Value.Trim()
        If json.StartsWith("[AnalyzeTXT]", System.StringComparison.OrdinalIgnoreCase) AndAlso
                json.EndsWith("[/AnalyzeTXT]", System.StringComparison.OrdinalIgnoreCase) Then
            json = json.Substring("[AnalyzeTXT]".Length, json.Length - "[AnalyzeTXT]".Length - "[/AnalyzeTXT]".Length).Trim()
        End If
        If Not json.StartsWith("{", System.StringComparison.Ordinal) OrElse Not json.EndsWith("}", System.StringComparison.Ordinal) OrElse
                json.IndexOf("[/AnalyzeTXT]", System.StringComparison.OrdinalIgnoreCase) >= 0 Then
            Throw New System.IO.InvalidDataException("Supply exactly one report definition.")
        End If
        Dim profileText = "[AnalyzeTXT]" & vbCrLf & json & vbCrLf & "[/AnalyzeTXT]" & vbCrLf & vbCrLf & instruction
        Dim profile = DirectoryAnalysisProfile.Parse(profileText)
        Dim options As New Newtonsoft.Json.JsonSerializerSettings With {.NullValueHandling = Newtonsoft.Json.NullValueHandling.Ignore}
        Dim formatted = Newtonsoft.Json.JsonConvert.SerializeObject(profile, Newtonsoft.Json.Formatting.Indented, options)
        Dim result = "[AnalyzeTXT]" & vbCrLf & formatted & vbCrLf & "[/AnalyzeTXT]" & vbCrLf & vbCrLf & instruction
        If DirectoryAnalysisProfile.Parse(result).Instruction <> instruction.Trim() Then Throw New System.IO.InvalidDataException("Instruction mismatch.")
        Return result
    End Function

    Friend Async Sub CreateDirectoryProfile()
        Const title As System.String = "Red Ink · Analyze TXT Assistant"
        If System.Threading.Interlocked.CompareExchange(directoryBusy, 1, 0) <> 0 Then
            SLib.ShowCustomMessageBox("Please finish the current Analyze TXT operation first.", title)
            Return
        End If
        Try
            Dim start = SLib.ShowCustomYesNoBox("Describe what makes a document relevant and what you want in Excel. Start with a new brief or load your own prompt.", "Write brief", "Load prompt", title)
            If start <> 1 AndAlso start <> 2 Then Return
            Dim original = System.String.Empty
            Dim reference = System.String.Empty
            If start = 2 Then
                Dim source = SelectDirectoryInput(DragDropMode.FileOnly, "Choose a text prompt or an existing Analyze TXT profile.")
                If source Is Nothing Then Return
                Try
                    original = ReadDirectorySource(source, New System.Text.UTF8Encoding(False, True))
                Catch ex As System.Text.DecoderFallbackException
                    original = ReadDirectorySource(source, System.Text.Encoding.GetEncoding(1252))
                    SLib.ShowCustomMessageBox("Check the text before sending. Red Ink used Windows-1252.", title)
                End Try
                If original.IndexOf(System.Convert.ToChar(0)) >= 0 Then Throw New System.IO.InvalidDataException("Choose a plain-text prompt.")
                Dim existing = DirectoryAnalysisProfile.Parse(original)
                If existing IsNot Nothing Then
                    reference = Newtonsoft.Json.JsonConvert.SerializeObject(existing)
                    original = existing.Instruction
                End If
            End If
            Dim instruction As New SLib.InputParameter("What should the model find or exclude?", original) With {.Multiline = True, .MultilineHeight = 150}
            Dim layout As New SLib.InputParameter("Columns, values, sorting and sheets", System.String.Empty) With {.Multiline = True, .MultilineHeight = 110}
            Dim inputs As SLib.InputParameter() = {instruction, layout}
            Dim draft = System.String.Empty
            Do
                Dim intro = "Describe the task in your own language. Example: Find delivery delays. Show date, cause and quote, sort by date. " &
                    "OK sends this brief and any loaded schema to the main model (" & INI_Model & "). No source folder is required."
                If Not SLib.ShowCustomVariableInputForm(intro, title, inputs) Then Return
                Dim brief = CStr(instruction.Value)
                If brief.Trim().Length < 5 OrElse brief.Length > 32767 Then
                    SLib.ShowCustomMessageBox("Enter an analysis instruction of 5 to 32,767 characters.", title)
                    Continue Do
                End If
                Dim request = Newtonsoft.Json.JsonConvert.SerializeObject(New With {
                    .instruction = brief, .layout = CStr(layout.Value), .previousSchema = reference})
                Dim answer As System.String
                Using progress As New SLib.OcrChunkStatusDialog(title, System.String.Empty)
                    Await progress.ShowAsync("Creating the report definition...", HostWindowLifetimeToken)
                    If progress.CancellationToken.IsCancellationRequested Then Return
                    answer = Await SLib.RequestCompleteTextAsync(_context, ProfileGuide, request, False, ProfileGuide)
                    Await EnsureUIThread()
                    If progress.CancellationToken.IsCancellationRequested Then Return
                End Using
                Try
                    draft = AssembleProfile(answer, brief)
                Catch ex As System.Exception When TypeOf ex Is System.IO.InvalidDataException OrElse TypeOf ex Is Newtonsoft.Json.JsonException
                    If SLib.ShowCustomYesNoBox("Red Ink could not validate the proposed fields. " & ex.Message & vbCrLf &
                            "Review your brief before a new request.", "Edit brief", "Cancel", title) <> 1 Then Return
                    Continue Do
                End Try
                Dim review As New SLib.InputParameter("Profile and original instructions", draft) With {.Multiline = True, .MultilineHeight = 350}
                Dim revise As New SLib.InputParameter("Revise the brief and generate again", False)
                Dim preview As SLib.InputParameter() = {review, revise}
                Do
                    If Not SLib.ShowCustomVariableInputForm("Check the proposed columns and the full prompt below. You can edit both. OK validates locally before saving.", title, preview) Then Return
                    draft = CStr(review.Value)
                    Try
                        Dim reviewed = DirectoryAnalysisProfile.Parse(draft)
                        If reviewed Is Nothing Then Throw New System.IO.InvalidDataException("Keep the [AnalyzeTXT] header.")
                        If CBool(revise.Value) Then
                            instruction.Value = reviewed.Instruction
                            reference = Newtonsoft.Json.JsonConvert.SerializeObject(reviewed)
                        End If
                        Exit Do
                    Catch ex As System.Exception When TypeOf ex Is System.IO.InvalidDataException OrElse TypeOf ex Is Newtonsoft.Json.JsonException
                        SLib.ShowCustomMessageBox(ex.Message, title)
                    End Try
                Loop
                If Not CBool(revise.Value) Then Exit Do
            Loop
            SaveDirectoryProfile(draft, title)
        Catch ex As System.Exception
            If Not HostWindowLifetimeToken.IsCancellationRequested Then SLib.ShowCustomMessageBox("Could not create the report profile. " & ex.Message, title)
        Finally
            System.Threading.Interlocked.Exchange(directoryBusy, 0)
        End Try
    End Sub

    Private Shared Sub SaveDirectoryProfile(draft As System.String, title As System.String)
        Dim folder = SelectDirectoryInput(DragDropMode.DirectoryOnly, "Choose the folder for your new profile. Keep it outside the document tree.")
        If folder Is Nothing Then Return
        Dim leaf = "AnalyzeTXT.txt"
        Do
            leaf = SLib.ShowCustomInputBox("Name of the new profile in " & folder, title, True, leaf)
            If System.String.IsNullOrWhiteSpace(leaf) Then Return
            leaf = leaf.Trim()
            If Not leaf.EndsWith(".txt", System.StringComparison.OrdinalIgnoreCase) Then leaf &= ".txt"
            If leaf.Length > 255 OrElse leaf.IndexOfAny(System.IO.Path.GetInvalidFileNameChars()) >= 0 OrElse
                    System.String.IsNullOrWhiteSpace(System.IO.Path.GetFileNameWithoutExtension(leaf)) OrElse
                    System.Text.RegularExpressions.Regex.IsMatch(leaf, "\A(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])\s*\.", System.Text.RegularExpressions.RegexOptions.IgnoreCase) Then
                SLib.ShowCustomMessageBox("Enter a valid file name without folders.", title)
                Continue Do
            End If
            Dim destination = System.IO.Path.Combine(folder, leaf)
            If SourceIO.Exists(destination) Then
                SLib.ShowCustomMessageBox("This file already exists. Choose another name.", title)
                Continue Do
            End If
            Dim temporary = System.IO.Path.Combine(folder, System.Guid.NewGuid().ToString("N") & ".tmp")
            Dim created As System.Boolean = False
            Try
                Using writer = SourceIO.Writer(temporary, System.IO.FileMode.CreateNew, True)
                    created = True
                    writer.Write(draft)
                End Using
                Dim check = ReadDirectorySource(temporary, New System.Text.UTF8Encoding(False, True))
                If check <> draft OrElse DirectoryAnalysisProfile.Parse(check) Is Nothing Then Throw New System.IO.InvalidDataException("Profile verification failed.")
                SourceIO.Commit(temporary, destination, False)
                created = False
            Finally
                If created Then SourceIO.Delete(temporary)
            End Try
            SLib.ShowCustomMessageBox("Saved " & destination & vbCrLf & "In Analyze TXT, enable Load report prompt from file and choose this file.", title)
            Exit Do
        Loop
    End Sub
End Class
