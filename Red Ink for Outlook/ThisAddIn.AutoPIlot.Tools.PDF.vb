' Part of "Red Ink for Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: ThisAddIn.AutoPIlot.Tools.PDF.vb
' Purpose:
'   Defines and executes AutoPilot internal tools for PDF document operations
'   within Outlook AutoPilot Chat-Agent runs, including text extraction,
'   merging, splitting, watermarking, commenting, redacting, and overlaying.
'
' Tools Provided:
'   - extract_pdf_text: Extracts text content from PDF attachments
'   - merge_pdfs: Merges multiple PDF attachments into a single PDF
'   - split_pdf: Extracts a page range from a PDF into a new PDF
'   - add_pdf_watermark: Adds a watermark to all pages of a PDF
'   - comment_pdf_document: Adds annotations/comments to a PDF
'   - redact_pdf: Redacts sensitive text from a PDF (prepare/finalize modes)
'   - overlay_pdf: Overlays content, shapes, or text onto PDF pages
'
' Tool Interface Architecture:
'   - Registration:
'       * Tools are exposed as `ModelConfig` entries (`Tool=True`, `ToolOnly=True`)
'         so they participate in the same tool-calling pipeline as external tools.
'       * Tool metadata (`ToolDefinition`, `ToolInstructionsPrompt`) is generated
'         inline and consumed by `ExecuteToolCall` / `ExecuteToolingLoop`.
'   - Dispatch:
'       * `TryExecuteAutoPilotTool` routes parsed tool calls to strongly scoped
'         executor methods (`ExecuteExtractPdfTextTool`, `ExecuteMergePdfsTool`,
'         `ExecuteCommentPdfTool`, `ExecuteRedactPdfTool`, etc.) and returns
'         `ToolResponse` payloads.
'   - Session scope:
'       * All tools use AutoPilot session state from `ThisAddIn.Autopilot.vb`:
'           - `_apCurrentAttachments`: attachment registry for input/output lookups
'           - `_apCurrentTempDir`: per-mail temp directory for file creation
'           - `_apCurrentMailInfo`: metadata about the current email session
'       * Supports tool chaining via output registration (`OutputFiles`) and
'         attachment lookup via `FindAttachment` (original + prior tool outputs).
'   - PDF processing:
'       * Direct PDF operations via PdfSharp for watermarking and merging.
'       * PdfPig for text extraction with OCR-aware handling.
'       * Windows.Data.Pdf rasterization when direct editing fails.
'       * Font resolution via `EnsureApPdfSharpFontResolver`.
'   - Error handling:
'       * Returns structured `ToolResponse` with success flag, message, and
'         error details. Encryption and corruption are handled gracefully with
'         fallback strategies.
'       * Temp files are cleaned up even on failure.
'   - Logging and UX:
'       * Emits execution traces to tooling context (`context.Log`) and
'         AutoPilot dashboard (`ApDashboardLog`) with concise status summaries.
'
' Security & Safety:
'   - Path containment:
'       * All tool outputs are created in `_apCurrentTempDir` and re-used only
'         via resolved attachment/output references.
'   - File validation:
'       * Size checks prevent oversized attachments from processing.
'       * PDF format validation and encryption detection.
'       * Filename collision prevention via counter-based renaming.
'   - Encryption handling:
'       * Encrypted PDFs are detected and handled via rasterization or user
'         notification as appropriate.
'
'
' Architecture:
'   - Surface: ThisAddIn, ApPdfInlineRun (host partial/UI).
'   - Entry points/helpers: ExecuteCommentPdfTool, ExecuteCreateCodeFileTool,
'     NormalizePdfTextArguments.
' =============================================================================



Option Explicit On
Option Strict Off

Imports System.Diagnostics
Imports System.IO
Imports System.IO.Compression
Imports System.Text
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Xml
Imports Newtonsoft.Json
Imports Newtonsoft.Json.Linq
Imports SharedLibrary
Imports SharedLibrary.SharedLibrary
Imports SharedLibrary.SharedLibrary.SharedMethods

Partial Public Class ThisAddIn

    ' Local Chat PDF inputs (begin)
    ' The same tools are also registered for unattended mail. Clone the selected
    ' session definitions only. Retain their parameter names and artifact protocol.
    Private Shared Function LocalChatFileTool(tool As Global.SharedLibrary.SharedLibrary.ModelConfig) As Global.SharedLibrary.SharedLibrary.ModelConfig
        If tool Is Nothing Then Return Nothing
        Dim summary As System.String
        Dim key As System.String = Nothing
        Dim reader As System.Boolean = False
        Select Case tool.ToolName
            Case Global.SharedLibrary.Agents.WorkspaceTools.ToolExtractText
                summary = "Use for workspace PDF page numbers. Returns 1-based physical pages with text, including empty pages."
                reader = True
            Case Global.SharedLibrary.Agents.WorkspaceTools.ToolExtractTextMany
                summary = "Multiple workspace PDFs with physical page numbers. For one use workspace_extract_text."
                reader = True
            Case AP_Tool_ExtractPdfText
                summary = "Use for session PDF page numbers. Choose output_format=text for physical pages and their text."
                reader = True
            Case AP_Tool_ReadAttachment
                summary = "General attachment reader. For PDF page numbers use extract_pdf_text with output_format=text."
                reader = True
            Case CA_Tool_WorkspaceRead
                summary = "Stage a workspace file for session tools. For PDF page numbers prefer workspace_extract_text."
                reader = True
            Case AP_Tool_SplitPdf
                summary = "Copy an inclusive physical page range from a workspace or session PDF. The first page is 1."
                key = "attachment_name"
            Case AP_Tool_MergePdfs
                summary = "Merge workspace or session PDFs. Use placements to insert before or after physical pages of the first PDF."
                key = "attachment_names"
            Case AP_Tool_ListAttachments
                summary = "List files loaded in this Local Chat session. Discover other workspace files with agent_workspace_find_files. For session-only tools, use agent_workspace_read and its session_file_name."
            Case Else
                Return tool
        End Select

        ' Both selected tools and the additional workspace tools pass here.
        ' Keep the compact discovery text at the front even after lazy loading.
        Dim heading As System.String = tool.ToolName & " - " & summary
        If If(tool.ToolInstructionsPrompt, "").StartsWith(heading, System.StringComparison.Ordinal) Then Return tool
        Dim local = tool.Clone()
        Dim definition As Newtonsoft.Json.Linq.JObject
        Try
            definition = Newtonsoft.Json.Linq.JObject.Parse(tool.ToolDefinition)
            If key IsNot Nothing Then
                Dim inputs = TryCast(definition("parameters")?("properties"), Newtonsoft.Json.Linq.JObject)
                If inputs Is Nothing OrElse TryCast(inputs(key), Newtonsoft.Json.Linq.JObject) Is Nothing OrElse
                   TryCast(inputs("output_filename"), Newtonsoft.Json.Linq.JObject) Is Nothing Then Return tool
            End If
        Catch ex As System.Exception
            ToolingFileLogger.LogWarn("Unexpected schema, keeping the original tool definition.", details:=tool.ToolName, ex:=ex)
            Return tool
        End Try
        Dim detail As System.String = ""
        If reader Then
            Dim guidance As System.String = If(tool.ToolInstructionsPrompt, "")
            Dim originalDescription As System.String = If(definition("description")?.ToString(), "")
            If tool.ToolName = CA_Tool_WorkspaceRead Then
                guidance = "Use this to stage an Office document or other file. Use start_char with next_offset for subsequent windows. Pass the exact session_file_name to tools that need a staged copy."
            ElseIf tool.ToolName = AP_Tool_ExtractPdfText Then
                originalDescription = "Read one or more session PDFs. Default text output includes page metadata. Markdown has no physical page coordinates."
                guidance = "Use attachment_names with exact session filenames. A single string is accepted. For one file attachment_name and filename are aliases. Do not combine conflicting selectors. Omit selectors or pass [] only for all eligible PDFs. An invalid, missing, ambiguous or non-PDF target fails the request. " &
                    "Use markdown only for layout. Text-based PDFs convert directly to Markdown without OCR. Honor OCR engine requests using ocr_engine. Windows OCR requires text output when OCR is needed."
                definition("parameters")("properties")("output_format")("description") = "Default text gives physical page numbers with the extracted text when verified. Markdown is for layout only."
            ElseIf tool.ToolName = Global.SharedLibrary.Agents.WorkspaceTools.ToolExtractText Then
                Dim arguments = DirectCast(definition("parameters")("properties"), Newtonsoft.Json.Linq.JObject)
                arguments("max_chars")("description") = "Inline character limit, default 100000, minimum 1000, maximum 500000. Use context_expand with result_ref for omitted ranges."
                For Each hint As System.String In New System.String() {"start_page", "end_page", "start_char", "offset"}
                    If arguments(hint) IsNot Nothing Then arguments(hint)("description") = "Unused in Local Chat. Omit this hint. Read physical PDF page numbers in pages and expand any truncated result using result_ref."
                Next
            End If
            If tool.ToolName = Global.SharedLibrary.Agents.WorkspaceTools.ToolExtractText OrElse
               tool.ToolName = Global.SharedLibrary.Agents.WorkspaceTools.ToolExtractTextMany OrElse tool.ToolName = AP_Tool_ExtractPdfText Then
                detail = " Read pages[].page and pages[].text. Check physical_pages_available, extraction_complete and any truncation before relying on page positions."
            End If
            definition("description") = summary & detail & " " & originalDescription
            local.ToolDefinition = definition.ToString(Newtonsoft.Json.Formatting.None)
            local.ToolInstructionsPrompt = heading & detail & " " & guidance
            Return local
        End If
        If key IsNot Nothing Then
            Dim props = DirectCast(definition("parameters")("properties"), Newtonsoft.Json.Linq.JObject)
            detail = " Use exact workspace-relative PDF paths or session filenames in " & key &
                ". Use workspace: or session: before the name to resolve a collision. Keep commas inside names."
            If key = "attachment_names" Then
                detail &= " Supply all requested inputs in an ordered array. Omitted or empty means all session PDFs only. Without placements, concatenate in that order."
                props("placements") = Newtonsoft.Json.Linq.JObject.FromObject(New With {
                    .type = "array", .description = "For page-relative merges only. Give exactly one object for each input AFTER the first, in attachment_names order. Use either before_page or after_page. Count original physical pages from 1, including blanks. All pages of all inputs are retained.",
                    .items = New With {.type = "object", .properties = New With {
                        .before_page = New With {.type = "integer", .description = "Immediately before this physical page of input 1."},
                        .after_page = New With {.type = "integer", .description = "Immediately after this physical page of input 1."}
                    }}})
                detail &= " For page-relative merges keep input 1 intact and use placements. Read physical page numbers from the PDF extraction. Do not infer them from line breaks, printed text or output offsets. Equal positions preserve input order."
            End If
            props(key)("description") = detail.Trim()
            If key = "attachment_name" Then
                props("start_page")("description") = "First physical page, inclusive. The first page is 1. Count blank pages."
                props("end_page")("description") = "Last physical page, inclusive. Equal to start_page for a single page."
            End If
            props("output_filename")("description") = "Output PDF filename only. Reuse the returned session name in later calls. Use agent_workspace_save_session_file for a requested workspace copy."
            detail &= " To locate content by page, first use workspace_extract_text for a workspace PDF or extract_pdf_text with output_format=text for a session PDF. Use the returned PDF filename for later calls."
        End If
        definition("description") = summary
        local.ToolDefinition = definition.ToString(Newtonsoft.Json.Formatting.None)
        local.ToolInstructionsPrompt = heading & detail
        Return local
    End Function

    Private _localChatFileRegistry As System.Collections.Generic.List(Of AutoPilotAttachmentInfo)

    Private Function IsLocalChatFileSession() As System.Boolean
        ' Batch jobs can mirror both chat fields. Only ChatAgentSetupToolContext
        ' pins its fresh per-turn registry here. Do not infer the caller from paths.
        Return Not _apActive AndAlso _chatAgentActive AndAlso _chatAgentFiles IsNot Nothing AndAlso
            _apCurrentAttachments Is _localChatFileRegistry AndAlso _apCurrentAttachments Is _chatAgentFiles AndAlso
            Not System.String.IsNullOrWhiteSpace(_chatAgentTempDir) AndAlso
            System.String.Equals(_apCurrentTempDir, _chatAgentTempDir, System.StringComparison.OrdinalIgnoreCase)
    End Function

    Private Shared Function LocalPdfInputs(callData As ToolCall, merge As System.Boolean) As System.Collections.Generic.List(Of System.String)
        Dim names As New System.Collections.Generic.List(Of System.String)()
        Dim selectors As System.String() = If(merge, New System.String() {"attachment_names", "file_paths", "files", "paths"},
                                                      New System.String() {"attachment_name", "file_path", "path", "file_name"})
        Dim supplied As System.Boolean = False
        If callData.Arguments IsNot Nothing Then
            For Each pair In callData.Arguments
                If Not selectors.Contains(pair.Key, System.StringComparer.OrdinalIgnoreCase) Then Continue For
                If supplied OrElse pair.Value Is Nothing Then Throw New System.ArgumentException("Supply one PDF input selector.")
                supplied = True
                Dim token As Newtonsoft.Json.Linq.JToken = Newtonsoft.Json.Linq.JToken.FromObject(pair.Value)
                If merge AndAlso token.Type = Newtonsoft.Json.Linq.JTokenType.String AndAlso token.ToString().TrimStart().StartsWith("[", System.StringComparison.Ordinal) Then
                    token = Newtonsoft.Json.Linq.JArray.Parse(token.ToString())
                End If
                Dim entries = TryCast(token, Newtonsoft.Json.Linq.JArray)
                If entries Is Nothing Then entries = New Newtonsoft.Json.Linq.JArray(token)
                For Each entry As Newtonsoft.Json.Linq.JToken In entries
                    If entry.Type <> Newtonsoft.Json.Linq.JTokenType.String OrElse System.String.IsNullOrWhiteSpace(entry.ToString()) Then
                        Throw New System.ArgumentException("Each PDF reference must be a non-empty string.")
                    End If
                    names.Add(entry.ToString().Trim())
                Next
            Next
        End If
        If Not merge AndAlso names.Count <> 1 Then Throw New System.ArgumentException("Supply exactly one PDF in attachment_name.")
        If merge AndAlso Not supplied AndAlso callData.Arguments IsNot Nothing Then
            ' Optional delivery metadata does not change the legacy all-session selector.
            For Each key As System.String In callData.Arguments.Keys
                Select Case key.ToLowerInvariant()
                    Case "output_filename", "repair_of_failure", "expected_artifacts", "artifact_id", "logical_deliverable_id",
                         "output_slot_id", "supersedes_artifact_id", "artifact_state", "artifact_delivery_intent", "storage_kind"
                        Continue For
                    Case Else
                        Throw New System.ArgumentException("Supply attachment_names as an ordered array. Use [] only for all eligible PDFs in this session.")
                End Select
            Next
        End If
        Return names
    End Function

    Private Function CheckedLocalPdf(root As System.String, path As System.String, workspace As System.Boolean) As System.String
        If System.String.IsNullOrWhiteSpace(path) OrElse Not System.IO.File.Exists(path) OrElse
           Not IsPathWithinOrEqual(path, root) OrElse ContainsReparsePointBetween(root, path) OrElse
           Not System.String.Equals(System.IO.Path.GetExtension(path), ".pdf", System.StringComparison.OrdinalIgnoreCase) OrElse
           (System.IO.File.GetAttributes(path) And System.IO.FileAttributes.ReparsePoint) <> 0 Then
            Throw New System.IO.InvalidDataException("The PDF is missing or outside the permitted location.")
        End If
        If workspace Then
            Dim current As System.String = path
            Dim boundary = root.TrimEnd(System.IO.Path.DirectorySeparatorChar, System.IO.Path.AltDirectorySeparatorChar)
            While Not System.String.Equals(current.TrimEnd(System.IO.Path.DirectorySeparatorChar, System.IO.Path.AltDirectorySeparatorChar), boundary, System.StringComparison.OrdinalIgnoreCase)
                If ShouldSkipHiddenSystem(current) Then Throw New System.UnauthorizedAccessException("The workspace excludes this PDF or its folder.")
                current = System.IO.Path.GetDirectoryName(current)
                If System.String.IsNullOrEmpty(current) OrElse Not IsPathWithinOrEqual(current, root) Then Throw New System.UnauthorizedAccessException("Invalid workspace path.")
            End While
            If Not _chatAgentWorkspace.AllowRead Then Throw New System.UnauthorizedAccessException("Workspace reading is disabled.")
            Return Global.SharedLibrary.Agents.PathPolicy.Resolve(path, Global.SharedLibrary.Agents.PathAccess.Read)
        End If
        Return path
    End Function

    Private Function ResolveLocalChatPdf(reference As System.String) As System.String
        Dim useWorkspace = reference.StartsWith("workspace:", System.StringComparison.OrdinalIgnoreCase)
        Dim useSession = reference.StartsWith("session:", System.StringComparison.OrdinalIgnoreCase)
        Dim name = If(useWorkspace OrElse useSession, reference.Substring(reference.IndexOf(":"c) + 1).Trim(), reference)
        If name.Length = 0 OrElse name.Contains(":") OrElse System.IO.Path.IsPathRooted(name) OrElse
           name.StartsWith("\", System.StringComparison.Ordinal) OrElse
           name.Split("/"c, "\"c).Any(Function(part) part = ".." OrElse part.Length = 0) OrElse
           Not name.EndsWith(".pdf", System.StringComparison.OrdinalIgnoreCase) Then
            Throw New System.ArgumentException("Use a relative PDF path or an exact session filename.")
        End If
        Dim staged As AutoPilotAttachmentInfo = Nothing
        If Not useWorkspace Then
            For Each entry As AutoPilotAttachmentInfo In _chatAgentFiles
                If entry Is Nothing OrElse Not System.String.Equals(entry.OriginalFileName, name, System.StringComparison.OrdinalIgnoreCase) Then Continue For
                If staged IsNot Nothing Then Throw New System.IO.InvalidDataException("The session filename is ambiguous. Use an exact workspace: path.")
                staged = entry
            Next
        End If

        Dim candidate As System.String = Nothing
        If Not useSession AndAlso IsChatAgentWorkspaceConnected() AndAlso _chatAgentWorkspace.AllowRead Then
            Dim full = ResolveWorkspacePath(name)
            If full IsNot Nothing AndAlso System.IO.File.Exists(full) Then
                Dim root = Global.SharedLibrary.Agents.FilePathBudget.GetFullPath(_chatAgentWorkspace.RootPath)
                candidate = CheckedLocalPdf(root, full, True)
            End If
        End If
        If staged IsNot Nothing Then
            If candidate IsNot Nothing AndAlso Not System.String.Equals(candidate, staged.SourcePath, System.StringComparison.OrdinalIgnoreCase) AndAlso
               Not System.String.Equals(candidate, staged.TempFilePath, System.StringComparison.OrdinalIgnoreCase) Then
                Throw New System.IO.InvalidDataException("Both locations have that name. Use workspace: or session: to identify the intended PDF.")
            End If
            If staged.IsOverSizeLimit Then Throw New System.IO.InvalidDataException("This session PDF exceeds the allowed size.")
            Return CheckedLocalPdf(_chatAgentTempDir, staged.TempFilePath, False)
        End If
        If candidate IsNot Nothing Then Return candidate
        If Not useSession AndAlso IsChatAgentWorkspaceConnected() AndAlso Not _chatAgentWorkspace.AllowRead Then
            Throw New System.UnauthorizedAccessException("Workspace reading is disabled.")
        End If
        Throw New System.IO.FileNotFoundException("No accessible PDF with this name. Check the session filename or list the connected workspace and use the exact relative path.")
    End Function

    ' Physical PDF pages are one-based in both directions. Do not reconstruct
    ' page breaks from Content: a line break can also occur within a page.
    Private Shared Function LocalPdfTextForAgent(pdf As Global.SharedLibrary.SharedLibrary.SharedMethods.PdfReadResult) As System.String
        If pdf Is Nothing Then Return System.String.Empty
        Dim count As System.Int32 = pdf.PageCount.GetValueOrDefault()
        Dim aligned As System.Boolean = count > 0 AndAlso pdf.PageTexts IsNot Nothing AndAlso pdf.PageTexts.Count = count AndAlso
            (pdf.TextPageSequenceComplete OrElse (pdf.OcrUsed AndAlso pdf.ExtractionComplete.GetValueOrDefault()))
        Dim data As New Newtonsoft.Json.Linq.JObject()
        If count > 0 Then data("page_count") = count
        data("physical_pages_available") = aligned
        data("extraction_complete") = pdf.ExtractionComplete.GetValueOrDefault()
        If Not System.String.IsNullOrWhiteSpace(pdf.UnverifiedOcrPages) Then data("unverified_ocr_pages") = pdf.UnverifiedOcrPages
        If Not System.String.IsNullOrWhiteSpace(pdf.ErrorCode) Then data("read_error") = pdf.ErrorCode
        If aligned Then
            Dim pages As New Newtonsoft.Json.Linq.JArray()
            For index As System.Int32 = 0 To count - 1
                pages.Add(New Newtonsoft.Json.Linq.JObject(
                    New Newtonsoft.Json.Linq.JProperty("page", index + 1),
                    New Newtonsoft.Json.Linq.JProperty("text", If(pdf.PageTexts(index), System.String.Empty))))
            Next
            data("pages") = pages
        Else
            data("text") = If(pdf.Content, System.String.Empty)
            data("warning") = "No verified page boundaries. Do not infer physical page numbers from this text."
            ToolingFileLogger.LogWarn("Local Chat PDF reader could not verify the page map.", details:=$"pages={count} code={pdf.ErrorCode}")
        End If
        Return data.ToString(Newtonsoft.Json.Formatting.None)
    End Function

    ' Boundary k is the gap after k original pages. A placement refers only to
    ' the unchanged first input. Other inputs never advance this coordinate.
    Private Shared Function LocalPdfPlacements(callData As ToolCall, originalCount As System.Int32, inputCount As System.Int32) As System.Collections.Generic.SortedDictionary(Of System.Int32, System.Collections.Generic.List(Of System.Int32))
        Dim groups As System.Collections.Generic.SortedDictionary(Of System.Int32, System.Collections.Generic.List(Of System.Int32)) = Nothing
        For Each pair In callData.Arguments
            If Not System.String.Equals(pair.Key, "placements", System.StringComparison.OrdinalIgnoreCase) Then Continue For
            If groups IsNot Nothing OrElse pair.Value Is Nothing Then
                Throw New System.ArgumentException("placements requires an explicit ordered merge of at least two inputs.")
            End If
            Dim entries = TryCast(Newtonsoft.Json.Linq.JToken.FromObject(pair.Value), Newtonsoft.Json.Linq.JArray)
            If entries Is Nothing OrElse entries.Count <> inputCount - 1 Then
                Throw New System.ArgumentException($"Supply exactly {inputCount - 1} placements, one for each input after the first.")
            End If
            groups = New System.Collections.Generic.SortedDictionary(Of System.Int32, System.Collections.Generic.List(Of System.Int32))()
            For index As System.Int32 = 1 To entries.Count
                Dim position = TryCast(entries(index - 1), Newtonsoft.Json.Linq.JObject)
                Dim value As Newtonsoft.Json.Linq.JToken = Nothing
                If position Is Nothing OrElse position.Count <> 1 Then Throw New System.ArgumentException($"Placement {index} must specify exactly one of before_page and after_page.")
                Dim before As System.Boolean = position.TryGetValue("before_page", System.StringComparison.OrdinalIgnoreCase, value)
                If Not before AndAlso Not position.TryGetValue("after_page", System.StringComparison.OrdinalIgnoreCase, value) Then
                    Throw New System.ArgumentException($"Placement {index} must specify before_page or after_page.")
                End If
                Dim page As System.Int32
                If (value.Type <> Newtonsoft.Json.Linq.JTokenType.Integer AndAlso value.Type <> Newtonsoft.Json.Linq.JTokenType.String) OrElse
                    Not System.Int32.TryParse(value.ToString().Trim(), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, page) OrElse page < 1 Then
                    Throw New System.ArgumentException($"Placement {index} requires a positive physical page number.")
                End If
                If page > originalCount Then Throw New System.ArgumentException($"Placement {index} refers to page {page}. Input 1 has {originalCount} physical pages.")
                Dim boundary As System.Int32 = If(before, page - 1, page)
                If Not groups.ContainsKey(boundary) Then groups.Add(boundary, New System.Collections.Generic.List(Of System.Int32)())
                groups(boundary).Add(index)
            Next
        Next
        Return groups
    End Function

    Private Function OpenLocalPdf(path As System.String, registry As System.Collections.Generic.List(Of AutoPilotAttachmentInfo),
                                  readers As System.Collections.Generic.List(Of Global.SharedLibrary.Agents.FilePathBudget.ReaderInput)) As Global.PdfSharp.Pdf.PdfDocument
        If Not IsLocalChatFileSession() OrElse registry IsNot _localChatFileRegistry Then Throw New System.OperationCanceledException()
        If Not IsPathWithinOrEqual(path, _chatAgentTempDir) Then
            If Not IsChatAgentWorkspaceConnected() Then Throw New System.UnauthorizedAccessException("Workspace disconnected.")
            CheckedLocalPdf(_chatAgentWorkspace.RootPath, path, True)
        End If
        Dim copy = Global.SharedLibrary.Agents.FilePathBudget.PrepareReaderInput(path)
        readers.Add(copy)
        Return Global.PdfSharp.Pdf.IO.PdfReader.Open(copy.Path, Global.PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import)
    End Function

    Private Shared Sub CopyLocalPdfRange(source As Global.PdfSharp.Pdf.PdfDocument, result As Global.PdfSharp.Pdf.PdfDocument,
                                         inputNumber As System.Int32, first As System.Int32, last As System.Int32,
                                         ranges As System.Collections.Generic.List(Of System.String), ct As System.Threading.CancellationToken)
        If first < 1 OrElse last < first OrElse last > source.PageCount Then
            Throw New System.IO.InvalidDataException($"Invalid range {first}-{last} for input {inputNumber}. Available pages = {source.PageCount}.")
        End If
        Dim prior As System.Int32 = result.PageCount
        For page As System.Int32 = first To last
            ct.ThrowIfCancellationRequested()
            result.AddPage(source.Pages(page - 1))
        Next
        If result.PageCount - prior <> last - first + 1 Then Throw New System.IO.InvalidDataException($"Incomplete copy of input {inputNumber}.")
        ranges.Add($"input {inputNumber} pages {first}-{last} -> output {prior + 1}-{result.PageCount}")
    End Sub

    Private Function ExecuteLocalChatPdf(callData As ToolCall, context As ToolExecutionContext,
                                         ct As System.Threading.CancellationToken) As ToolResponse
        Dim response As New ToolResponse With {.CallId = callData.CallId, .ToolName = callData.ToolName, .Timestamp = System.DateTime.UtcNow}
        Dim temporary As System.String = Nothing
        ' An importer may still need a bounded reader copy when writing the final document.
        Dim readers As New System.Collections.Generic.List(Of Global.SharedLibrary.Agents.FilePathBudget.ReaderInput)()
        Dim stepName As System.String = "PDF inputs"
        Try
            ct.ThrowIfCancellationRequested()
            Dim merge As System.Boolean = System.String.Equals(callData.ToolName, AP_Tool_MergePdfs, System.StringComparison.OrdinalIgnoreCase)
            Dim names = LocalPdfInputs(callData, merge)
            Dim positioned As System.Boolean = callData.Arguments IsNot Nothing AndAlso callData.Arguments.Keys.Any(Function(k) System.String.Equals(k, "placements", System.StringComparison.OrdinalIgnoreCase))
            If positioned AndAlso (Not merge OrElse names.Count < 2) Then Throw New System.ArgumentException("Use placements only with an explicit list of at least two PDFs in merge_pdfs.")
            Dim outputName As System.String = If(GetArgString(callData.Arguments, "output_filename"), "").Trim()
            If outputName = "" Then outputName = If(merge, "merged.pdf", "split.pdf")
            If outputName.IndexOfAny(System.IO.Path.GetInvalidFileNameChars()) >= 0 OrElse outputName.IndexOfAny(New System.Char() {"/"c, "\"c, ":"c}) >= 0 OrElse
               Not outputName.EndsWith(".pdf", System.StringComparison.OrdinalIgnoreCase) OrElse outputName.Length <= 4 Then
                Throw New System.ArgumentException("Provide output_filename as a PDF filename without directories.")
            End If
            Dim firstPage = GetArgInt(callData.Arguments, "start_page", 0)
            Dim lastPage = GetArgInt(callData.Arguments, "end_page", 0)
            If Not merge AndAlso (firstPage < 1 OrElse lastPage < firstPage) Then Throw New System.ArgumentException("Use an inclusive page range starting at page 1 or later.")

            ' Refresh once for a whole batch, including earlier split/merge outputs.
            ' Never turn a failed explicit selector into a merge of the available subset.
            RefreshSessionStagingAttachments()
            If merge AndAlso names.Count = 0 Then
                For Each entry As AutoPilotAttachmentInfo In _chatAgentFiles
                    If entry IsNot Nothing AndAlso Not entry.IsOverSizeLimit AndAlso System.String.Equals(entry.Extension, ".pdf", System.StringComparison.OrdinalIgnoreCase) Then
                        names.Add("session:" & entry.OriginalFileName)
                    End If
                Next
            End If
            If merge AndAlso names.Count < 2 Then Throw New System.ArgumentException("Provide at least two PDFs. List workspace paths explicitly in attachment_names.")
            Dim registry = _localChatFileRegistry
            Dim paths As New System.Collections.Generic.List(Of System.String)()
            For Each name As System.String In names
                ct.ThrowIfCancellationRequested()
                stepName = "Input " & (paths.Count + 1).ToString(System.Globalization.CultureInfo.InvariantCulture) & " (" & name & ")"
                paths.Add(ResolveLocalChatPdf(name))
            Next

            If context IsNot Nothing Then context.Log($"Local Chat PDF inputs resolved: {paths.Count}.")
            Dim count As System.Int32 = 0
            Dim ranges As New System.Collections.Generic.List(Of System.String)()
            Dim destination = Global.SharedLibrary.Agents.FilePathBudget.UniqueCopyPath(_chatAgentTempDir, UniqueSessionFileName(outputName),
                Global.SharedLibrary.Agents.FilePathBudget.ToolWorkingReserve)
            Dim actualName = System.IO.Path.GetFileName(destination)
            Dim pending = Global.SharedLibrary.Agents.FilePathBudget.UniqueCopyPath(_chatAgentTempDir, System.Guid.NewGuid().ToString("N") & ".tmp")
            Using result As New Global.PdfSharp.Pdf.PdfDocument()
                If Not positioned Then
                    For index As System.Int32 = 0 To paths.Count - 1
                        ct.ThrowIfCancellationRequested()
                        stepName = $"Input {index + 1} ({names(index)})"
                        Using input = OpenLocalPdf(paths(index), registry, readers)
                            Dim first As System.Int32 = If(merge, 1, firstPage)
                            Dim last As System.Int32 = If(merge, input.PageCount, lastPage)
                            CopyLocalPdfRange(input, result, index + 1, first, last, ranges, ct)
                            count += last - first + 1
                        End Using
                    Next
                Else
                    stepName = "Input 1"
                    Using original = OpenLocalPdf(paths(0), registry, readers)
                        count = original.PageCount
                        If count < 1 Then Throw New System.IO.InvalidDataException("The first PDF has no pages.")
                        Dim copied As System.Int32 = 0
                        Dim consumed As System.Int32 = 1
                        For Each group In LocalPdfPlacements(callData, original.PageCount, paths.Count)
                            If group.Key > copied Then
                                CopyLocalPdfRange(original, result, 1, copied + 1, group.Key, ranges, ct)
                                copied = group.Key
                            End If
                            For Each index As System.Int32 In group.Value
                                ct.ThrowIfCancellationRequested()
                                stepName = $"Input {index + 1} ({names(index)})"
                                Using input = OpenLocalPdf(paths(index), registry, readers)
                                    CopyLocalPdfRange(input, result, index + 1, 1, input.PageCount, ranges, ct)
                                    count += input.PageCount
                                    consumed += 1
                                End Using
                            Next
                        Next
                        If copied < original.PageCount Then CopyLocalPdfRange(original, result, 1, copied + 1, original.PageCount, ranges, ct)
                        If consumed <> paths.Count Then Throw New System.IO.InvalidDataException("The merge did not consume every declared input.")
                    End Using
                End If
                stepName = "PDF output"
                ct.ThrowIfCancellationRequested()
                If result.PageCount <> count Then Throw New System.IO.InvalidDataException("The page count differs from the requested total.")
                temporary = pending
                result.Save(temporary)
            End Using
            ct.ThrowIfCancellationRequested()
            Using check = Global.PdfSharp.Pdf.IO.PdfReader.Open(temporary, Global.PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import)
                If check.PageCount <> count Then Throw New System.IO.InvalidDataException("The saved PDF did not pass the page count check.")
            End Using
            If context IsNot Nothing Then
                For Each item As System.String In ranges
                    context.Log("Local Chat PDF copy: " & item, level:="diag")
                Next
            End If
            ct.ThrowIfCancellationRequested()
            If Not IsLocalChatFileSession() OrElse registry IsNot _localChatFileRegistry Then Throw New System.InvalidOperationException("The original Local Chat session is no longer available.")
            System.IO.File.Move(temporary, destination)
            temporary = destination
            ' Publish the verified file to both the current file list (follow-up calls)
            ' and the existing output registry (normal artifact delivery).
            If RegisterSessionFile(destination, "Local Chat PDF", isToolOutput:=True) Is Nothing Then
                Throw New System.IO.IOException("The verified PDF could not be registered.")
            End If
            RegisterAutoPilotGeneratedOutputFile(destination)
            temporary = Nothing
            response.Success = True
            response.Response = $"Created session PDF {actualName} with {count} pages from {paths.Count} input(s). Use session:{actualName} in split_pdf or merge_pdfs." &
                System.Environment.NewLine & "Physical pages (1-based, inclusive): " & System.String.Join(" | ", ranges)
        Catch ex As System.OperationCanceledException
            Throw
        Catch ex As System.Exception
            response.Success = False
            response.ResultKind = "error"
            response.ErrorCode = "local_pdf_failed"
            response.ErrorMessage = stepName & " - " & ex.Message
            response.Response = response.ErrorMessage
            ToolingFileLogger.LogWarn("Local Chat PDF operation failed.", details:=stepName, ex:=ex)
        Finally
            For Each reader As Global.SharedLibrary.Agents.FilePathBudget.ReaderInput In readers
                reader.Dispose()
            Next
            If temporary IsNot Nothing Then
                Try
                    System.IO.File.Delete(temporary)
                Catch cleanup As System.Exception
                    ToolingFileLogger.LogWarn("Local Chat could not remove an incomplete PDF.", ex:=cleanup)
                End Try
            End If
        End Try
        Return response
    End Function
    ' Local Chat PDF inputs (end)



    ' ═══════════════════════════════════════════════════════════════════════════
    '  TOOL EXECUTION: comment_pdf_document
    ' ═══════════════════════════════════════════════════════════════════════════

    Private Async Function ExecuteCommentPdfTool(
            toolCall As ToolCall,
            context As ToolExecutionContext,
            ct As CancellationToken) As Task(Of ToolResponse)

        Dim response As New ToolResponse() With {
            .CallId = toolCall.CallId, .ToolName = toolCall.ToolName, .Timestamp = DateTime.UtcNow
        }

        Try
            Dim instruction = GetArgString(toolCall.Arguments, "instruction")
            If String.IsNullOrWhiteSpace(instruction) Then
                response.Success = False
                response.ErrorMessage = "Missing required parameter: instruction"
                response.Response = response.ErrorMessage
                Return response
            End If

            Dim author = GetArgString(toolCall.Arguments, "author")
            Dim targetNames = GetArgStringArray(toolCall.Arguments, "attachment_names")

            Dim toProcess As List(Of AutoPilotAttachmentInfo)
            If targetNames.Count > 0 Then
                toProcess = _apCurrentAttachments?.Where(
                    Function(a) targetNames.Any(
                        Function(n) a.OriginalFileName.Equals(n, StringComparison.OrdinalIgnoreCase)
                    ) AndAlso Not a.IsOverSizeLimit AndAlso a.TempFilePath IsNot Nothing
                ).ToList()
            Else
                toProcess = _apCurrentAttachments?.Where(
                    Function(a) a.Extension = ".pdf" AndAlso
                                Not a.IsOverSizeLimit AndAlso a.TempFilePath IsNot Nothing
                ).ToList()
            End If

            If toProcess Is Nothing OrElse toProcess.Count = 0 Then
                response.Success = False
                response.Response = "No processable PDF attachments found."
                Return response
            End If

            Dim effectiveAuthor = If(String.IsNullOrWhiteSpace(author), AN6, author.Trim())
            Dim authorNote = If(effectiveAuthor.Equals(AN6, StringComparison.OrdinalIgnoreCase), "", $" (author: {effectiveAuthor})")
            Dim resultMessages As New List(Of String)()

            For Each att In toProcess
                context.Log($"Adding PDF comments to: {att.OriginalFileName} with instruction: {instruction}{authorNote}")
                ApDashboardLog($"💬 Adding PDF comments to: {att.OriginalFileName}{authorNote}", "step")

                If Not att.TempFilePath.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                    resultMessages.Add($"✗ {att.OriginalFileName}: Only PDF files are supported for PDF comment insertion.")
                    Continue For
                End If

                Dim outputName = Path.GetFileNameWithoutExtension(att.OriginalFileName) & "_commented.pdf"
                Dim outputPath = Global.SharedLibrary.Agents.FilePathBudget.GeneratedFilePath(_apCurrentTempDir, outputName)

                ' Prevent filename collision
                Dim counter = 1
                While File.Exists(outputPath)
                    outputName = Path.GetFileNameWithoutExtension(att.OriginalFileName) & $"_commented_{counter}.pdf"
                    outputPath = Global.SharedLibrary.Agents.FilePathBudget.GeneratedFilePath(_apCurrentTempDir, outputName)
                    counter += 1
                End While
                outputName = System.IO.Path.GetFileName(outputPath)

                Dim commentReport As New PdfCommentProcessingReport()
                Dim commentRunId As System.String = System.Guid.NewGuid().ToString("N")
                context.Log("PdfCommentRun=" & Newtonsoft.Json.JsonConvert.SerializeObject(New With {
                    .runId = commentRunId, .inputFile = att.OriginalFileName, .outputFile = outputName
                }), "diag")
                Dim success = Await CommentPdfForAutoPilot(att.TempFilePath, outputPath, instruction, ct, author,
                    commentReport, Sub(message As System.String) context.Log("PdfCommentRunId=" & commentRunId & "; " & message, "diag"))

                If success Then
                    att.OutputFiles.Add(outputPath)
                    resultMessages.Add($"✓ {att.OriginalFileName}: PDF saved. Anchored comments: {commentReport.HighlightedCount}; " &
                        $"unanchored comments: {commentReport.UnanchoredCount}; anchoring_complete={(commentReport.UnanchoredCount = 0).ToString().ToLowerInvariant()}; " &
                        $"unconfirmed_review_batches={commentReport.UnconfirmedBatchCount}. Output: {outputName}")
                    If commentReport.UnanchoredCount > 0 Then
                        resultMessages.Add("Review required: unverified or ambiguous references are labelled sticky notes on page 1; they are not highlights on a verified passage.")
                        context.Log($"PDF comment anchoring incomplete for {att.OriginalFileName}: {commentReport.UnanchoredCount} unanchored comments retained as notes.", "warn")
                    End If
                    If commentReport.UnconfirmedBatchCount > 0 Then
                        resultMessages.Add($"Review coverage is unconfirmed for {commentReport.UnconfirmedBatchCount} batch(es) with no usable comment response. This may also mean no findings; a complete review is not confirmed.")
                        context.Log($"PDF review coverage unconfirmed for {att.OriginalFileName}: {commentReport.UnconfirmedBatchCount} batch(es) returned no usable comment response.", "warn")
                    End If
                    ApDashboardLog($"✓ PDF comments saved to: {att.OriginalFileName}", "info")
                Else
                    resultMessages.Add($"✗ {att.OriginalFileName}: Failed to add PDF comments (document may be empty, image-only, or unsupported).")
                    ApDashboardLog($"⚠ Failed to add PDF comments to: {att.OriginalFileName}", "warn")
                End If
            Next

            response.Success = resultMessages.Any(Function(m) m.StartsWith("✓"))
            response.Response = String.Join(vbCrLf, resultMessages)

        Catch ex As System.OperationCanceledException
            response.Success = False
            response.ErrorMessage = "Operation was cancelled."
            response.Response = response.ErrorMessage
        Catch ex As System.Exception
            response.Success = False
            response.ErrorMessage = ex.Message
            response.Response = $"Error adding comments to PDF(s): {ex.Message}"
        End Try

        Return response
    End Function


    ' ═══════════════════════════════════════════════════════════════════════════
    '  TOOL EXECUTION: create_code_file
    ' ═══════════════════════════════════════════════════════════════════════════

    Private Async Function ExecuteCreateCodeFileTool(
            toolCall As ToolCall, context As ToolExecutionContext, ct As CancellationToken) As Task(Of ToolResponse)

        Dim response As New ToolResponse() With {
            .CallId = toolCall.CallId, .ToolName = toolCall.ToolName, .Timestamp = DateTime.UtcNow
        }

        Try
            Dim fileName = GetArgString(toolCall.Arguments, "file_name")
            Dim content = GetArgString(toolCall.Arguments, "content")
            Dim description = GetArgString(toolCall.Arguments, "description")

            If String.IsNullOrWhiteSpace(fileName) Then
                response.Success = False
                response.Response = "Missing required parameter: file_name"
                Return response
            End If

            If String.IsNullOrWhiteSpace(content) Then
                response.Success = False
                response.Response = "Missing required parameter: content"
                Return response
            End If

            ' Sanitize filename — preserve the extension but clean invalid chars
            For Each c In Path.GetInvalidFileNameChars()
                fileName = fileName.Replace(c, "_"c)
            Next
            fileName = fileName.Trim()

            ' Ensure the file has an extension; default to .txt if none provided
            If String.IsNullOrWhiteSpace(Path.GetExtension(fileName)) Then
                fileName &= ".txt"
            End If

            ' Guard against binary/Office extensions that should use dedicated tools
            Dim ext = Path.GetExtension(fileName).ToLowerInvariant()
            Dim blockedExtensions = {".docx", ".doc", ".xlsx", ".xls", ".pptx", ".ppt", ".pdf", ".exe", ".dll", ".zip", ".rar"}
            If blockedExtensions.Contains(ext) Then
                response.Success = False
                response.Response = $"Cannot create binary file with extension '{ext}' using this tool. " &
                    "Use the dedicated tools (create_word_document, create_excel_spreadsheet, create_powerpoint, create_pdf_from_text) instead."
                Return response
            End If

            Dim outputPath = Global.SharedLibrary.Agents.FilePathBudget.GeneratedFilePath(_apCurrentTempDir, fileName)

            ' Prevent filename collision
            Dim counter = 1
            While File.Exists(outputPath)
                Dim baseName = Path.GetFileNameWithoutExtension(fileName)
                Dim extension = Path.GetExtension(fileName)
                fileName = baseName & $"_{counter}{extension}"
                outputPath = Global.SharedLibrary.Agents.FilePathBudget.GeneratedFilePath(_apCurrentTempDir, fileName)
                counter += 1
            End While
            fileName = System.IO.Path.GetFileName(outputPath)

            context.Log($"Creating code file: {fileName}")
            ApDashboardLog($"💻 Creating code file: {fileName}", "step")

            ' Write the file with UTF-8 encoding (with BOM for maximum compatibility)
            Await Task.Run(Sub() File.WriteAllText(outputPath, content, Encoding.UTF8), ct)

            If File.Exists(outputPath) Then
                RegisterAutoPilotGeneratedOutputFile(outputPath)

                Dim sizeKb = New FileInfo(outputPath).Length / 1024
                Dim lineCount = content.Split({vbCrLf, vbLf, vbCr}, StringSplitOptions.None).Length

                Dim resultMsg As New StringBuilder()
                resultMsg.Append($"Code file created: {fileName} ({lineCount} lines, {sizeKb:F0} KB)")
                If Not String.IsNullOrWhiteSpace(description) Then
                    resultMsg.Append($". {description}")
                End If
                resultMsg.Append(". The file will be attached to the reply.")

                response.Success = True
                response.Response = resultMsg.ToString()
                ApDashboardLog($"✓ Code file created: {fileName} ({lineCount} lines)", "info")
            Else
                response.Success = False
                response.Response = "Failed to create code file."
            End If

        Catch ex As OperationCanceledException
            response.Success = False
            response.ErrorMessage = "Operation was cancelled."
            response.Response = response.ErrorMessage
        Catch ex As Exception
            response.Success = False
            response.ErrorMessage = ex.Message
            response.Response = $"Error creating code file: {ex.Message}"
        End Try

        Return response
    End Function


    ' ═══════════════════════════════════════════════════════════════════════════
    '  TOOL EXECUTION: extract_pdf_text
    ' ═══════════════════════════════════════════════════════════════════════════

    Private Shared Function NormalizePdfTextArguments(
        arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object)) As System.Collections.Generic.Dictionary(Of System.String, System.Object)

        Dim normalized As New System.Collections.Generic.Dictionary(Of System.String, System.Object)(System.StringComparer.OrdinalIgnoreCase)
        If arguments Is Nothing Then Return normalized
        For Each item As System.Collections.Generic.KeyValuePair(Of System.String, System.Object) In arguments
            normalized.Add(item.Key, item.Value)
        Next
        ' Use the existing tool-owned preflight hook; do not add a PDF exception to the shared validator.
        For Each key As System.String In New System.Collections.Generic.List(Of System.String)(normalized.Keys)
            If Not System.String.Equals(key, "attachment_names", System.StringComparison.OrdinalIgnoreCase) Then Continue For
            Dim value As System.Object = normalized(key)
            If TypeOf value Is System.String Then
                normalized(key) = New Newtonsoft.Json.Linq.JArray(DirectCast(value, System.String))
            Else
                Dim token As Newtonsoft.Json.Linq.JToken = TryCast(value, Newtonsoft.Json.Linq.JToken)
                If token IsNot Nothing AndAlso token.Type = Newtonsoft.Json.Linq.JTokenType.String Then
                    normalized(key) = New Newtonsoft.Json.Linq.JArray(token.ToString())
                End If
            End If
        Next
        Return normalized
    End Function

    ''' <summary>Normalize selectors before resolving files. An invalid explicit selector never means all PDFs.</summary>
    Private Shared Function TryReadPdfTextTargetNames(
        arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object),
        ByRef names As System.Collections.Generic.List(Of System.String),
        ByRef failureMessage As System.String) As System.Boolean

        names = New System.Collections.Generic.List(Of System.String)()
        failureMessage = System.String.Empty
        Dim canonicalSet As System.Collections.Generic.HashSet(Of System.String) = Nothing
        If arguments Is Nothing Then Return True
        For Each argument As System.Collections.Generic.KeyValuePair(Of System.String, System.Object) In arguments
            Dim key As System.String = argument.Key.ToLowerInvariant()
            Select Case key
                Case "output_format", "operation_id", "step_id",
                     "ocr_engine", "ocr_language", "ocr_batch_pages", "ocr_large_min_pages"
                    ' AgentPdfOcrPolicy.Parse validates these options after filename selection.
                    Continue For
                Case "attachment_names", "attachment_name", "filename"
                    ' Only these selector names are accepted. Unknown fields must not cause a batch fallback.
                Case Else
                    failureMessage = "Unsupported argument for extract_pdf_text. Use attachment_names (or attachment_name/filename for one PDF), output_format, supported OCR options and operation_id/step_id metadata."
                    Return False
            End Select

            Dim token As Newtonsoft.Json.Linq.JToken = TryCast(argument.Value, Newtonsoft.Json.Linq.JToken)
            Try
                If token Is Nothing AndAlso argument.Value IsNot Nothing Then token = Newtonsoft.Json.Linq.JToken.FromObject(argument.Value)
            Catch ex As System.Exception
                failureMessage = "A PDF target selector could not be read. Use exact filenames as strings."
                Return False
            End Try
            If token Is Nothing OrElse (token.Type <> Newtonsoft.Json.Linq.JTokenType.String AndAlso
                (key <> "attachment_names" OrElse token.Type <> Newtonsoft.Json.Linq.JTokenType.Array)) Then
                failureMessage = "A PDF target selector must contain exact filenames, not null, an object or a number."
                Return False
            End If

            Dim entries As New System.Collections.Generic.List(Of Newtonsoft.Json.Linq.JToken)()
            If token.Type = Newtonsoft.Json.Linq.JTokenType.Array Then
                For Each entry As Newtonsoft.Json.Linq.JToken In DirectCast(token, Newtonsoft.Json.Linq.JArray)
                    entries.Add(entry)
                Next
            Else
                entries.Add(token)
            End If
            Dim candidate As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            Dim orderedCandidate As New System.Collections.Generic.List(Of System.String)()
            For Each entry As Newtonsoft.Json.Linq.JToken In entries
                If entry Is Nothing OrElse entry.Type <> Newtonsoft.Json.Linq.JTokenType.String Then
                    failureMessage = "Every PDF target must be a non-empty filename string."
                    Return False
                End If
                Dim name As System.String = entry.ToString().Trim()
                If name.Length = 0 OrElse name.Length > 255 OrElse name.IndexOfAny(New System.Char() {"/"c, "\"c, "*"c, "?"c, ":"c, System.Convert.ToChar(0), System.Convert.ToChar(10), System.Convert.ToChar(13)}) >= 0 Then
                    failureMessage = "Use exact non-empty PDF session filenames (at most 255 characters), not paths, wildcards or blank entries."
                    Return False
                End If
                If candidate.Add(name) Then orderedCandidate.Add(name)
            Next
            If canonicalSet IsNot Nothing AndAlso Not canonicalSet.SetEquals(candidate) Then
                failureMessage = "The PDF target selectors disagree. Supply attachment_names only; do not combine an all-files selector with a single target."
                Return False
            End If
            If canonicalSet Is Nothing Then
                canonicalSet = candidate
                names = orderedCandidate
            End If
        Next
        Return True
    End Function

    Private Shared Function TrySelectPdfTextAttachments(
        names As System.Collections.Generic.List(Of System.String),
        attachments As System.Collections.Generic.List(Of AutoPilotAttachmentInfo),
        ByRef selected As System.Collections.Generic.List(Of AutoPilotAttachmentInfo),
        ByRef failureCode As System.String,
        ByRef failureMessage As System.String) As System.Boolean

        selected = New System.Collections.Generic.List(Of AutoPilotAttachmentInfo)()
        failureCode = System.String.Empty
        failureMessage = System.String.Empty
        Dim available As System.Collections.Generic.List(Of AutoPilotAttachmentInfo) = If(attachments, New System.Collections.Generic.List(Of AutoPilotAttachmentInfo)())
        For Each name As System.String In names
            Dim matches As System.Collections.Generic.List(Of AutoPilotAttachmentInfo) = available.Where(
                Function(item) item IsNot Nothing AndAlso System.String.Equals(item.OriginalFileName, name, System.StringComparison.OrdinalIgnoreCase)).ToList()
            If matches.Count <> 1 Then
                failureCode = If(matches.Count = 0, "pdf_target_not_found", "pdf_target_ambiguous")
                failureMessage = "The requested PDF filename '" & name & "' does not resolve to exactly one session attachment. No PDFs were processed."
                Return False
            End If
            Dim target As AutoPilotAttachmentInfo = matches(0)
            If Not System.String.Equals(target.Extension, ".pdf", System.StringComparison.OrdinalIgnoreCase) OrElse
               target.IsOverSizeLimit OrElse System.String.IsNullOrWhiteSpace(target.TempFilePath) OrElse Not System.IO.File.Exists(target.TempFilePath) Then
                failureCode = "pdf_target_unavailable"
                failureMessage = "The requested attachment '" & name & "' is not an available PDF (type, size limit or staged file). No PDFs were processed."
                Return False
            End If
        Next

        ' Preserve session order and the intentional legacy empty/omitted-selector batch mode.
        For Each item As AutoPilotAttachmentInfo In available
            If item Is Nothing Then Continue For
            If names.Count > 0 Then
                If Not names.Any(Function(name) System.String.Equals(item.OriginalFileName, name, System.StringComparison.OrdinalIgnoreCase)) Then Continue For
            ElseIf Not System.String.Equals(item.Extension, ".pdf", System.StringComparison.OrdinalIgnoreCase) OrElse item.IsOverSizeLimit OrElse item.TempFilePath Is Nothing Then
                Continue For
            End If
            If System.String.IsNullOrWhiteSpace(item.TempFilePath) OrElse Not System.IO.File.Exists(item.TempFilePath) Then
                failureCode = "pdf_target_unavailable"
                failureMessage = "A selected PDF is no longer available in session staging. No PDFs were processed; refresh the attachment references."
                Return False
            End If
            selected.Add(item)
        Next
        If selected.Count = 0 Then
            failureCode = "pdf_targets_empty"
            failureMessage = "No eligible PDF attachments were found. No PDFs were processed."
            Return False
        End If
        Return True
    End Function

    Private Async Function ExecuteExtractPdfTextTool(
            toolCall As ToolCall, context As ToolExecutionContext, ct As CancellationToken) As Task(Of ToolResponse)

        Dim response As New ToolResponse() With {
            .CallId = toolCall.CallId, .ToolName = toolCall.ToolName, .Timestamp = DateTime.UtcNow
        }

        Try
            Dim targetNames As System.Collections.Generic.List(Of System.String) = Nothing
            Dim selectionFailure As System.String = System.String.Empty
            If Not TryReadPdfTextTargetNames(toolCall.Arguments, targetNames, selectionFailure) Then
                response.Success = False
                response.ErrorCode = "pdf_target_arguments_invalid"
                response.ErrorMessage = selectionFailure
                response.Response = selectionFailure
                Return response
            End If
            Dim policy As SharedMethods.AgentPdfOcrPolicy
            Try
                policy = SharedMethods.AgentPdfOcrPolicy.Parse(toolCall.Arguments)
            Catch ex As System.ArgumentException
                response.ErrorCode = "invalid_ocr_policy"
                response.ErrorMessage = ex.Message
                response.Response = ex.Message
                Return response
            End Try
            Dim outputFormatRaw As String = If(GetArgString(toolCall.Arguments, "output_format"), "text").Trim()
            Dim returnMarkdown As Boolean = False
            Dim ocrMarkdownInstruction As String = String.Empty

            If outputFormatRaw.Length = 0 Then
                outputFormatRaw = "text"
            End If

            If outputFormatRaw.Equals("markdown", StringComparison.OrdinalIgnoreCase) Then
                returnMarkdown = True
                ocrMarkdownInstruction =
                    "Provide the output as Markdown. " &
                    "Use Markdown formatting where it helps preserve the original structure, including headings, lists, tables and other tabular content. " &
                    "Return only the Markdown content and no surrounding code fences."
            ElseIf Not outputFormatRaw.Equals("text", StringComparison.OrdinalIgnoreCase) Then
                response.Success = False
                response.Response = "Invalid output_format. Use 'text' or 'markdown'."
                Return response
            End If

            Dim toProcess As System.Collections.Generic.List(Of AutoPilotAttachmentInfo) = Nothing
            Dim selectionFailureCode As System.String = System.String.Empty
            If Not TrySelectPdfTextAttachments(targetNames, _apCurrentAttachments, toProcess, selectionFailureCode, selectionFailure) Then
                response.Success = False
                response.ErrorCode = selectionFailureCode
                response.ErrorMessage = selectionFailure
                response.Response = selectionFailure
                Return response
            End If

            Dim sb As New StringBuilder()
            For Each att In toProcess
                context.Log($"Extracting text from: {att.OriginalFileName}")
                ApDashboardLog($"📄 Extracting text from: {att.OriginalFileName}", "step")

                Dim pdfResult As PdfReadResult = Await SharedMethods.ReadPdfAsTextEx(
                    att.TempFilePath, ReturnErrorInsteadOfEmpty:=False, DoOCR:=True, AskUser:=False,
                    context:=_context, ocrAdditionalInstruction:=If(returnMarkdown, ocrMarkdownInstruction, Nothing),
                    ReturnMarkdown:=returnMarkdown, OcrBatchPages:=policy.BatchPages.GetValueOrDefault(-1),
                    CancellationToken:=ct, agentPolicy:=policy)
                If Not System.String.IsNullOrWhiteSpace(pdfResult.ErrorCode) Then
                    If System.String.IsNullOrEmpty(response.ErrorCode) Then response.ErrorCode = pdfResult.ErrorCode
                    response.ErrorMessage = att.OriginalFileName & ": " & pdfResult.ErrorMessage
                    sb.AppendLine(response.ErrorMessage)
                    Continue For
                End If
                sb.AppendLine($"[{att.OriginalFileName}]")
                If pdfResult.OcrAttempted Then
                    context.Log($"OCR {att.OriginalFileName}: " & System.String.Join(" | ", pdfResult.ExtractionWarnings))
                    If Not pdfResult.ExtractionComplete.GetValueOrDefault() Then sb.AppendLine("(OCR coverage incomplete.)")
                End If
                If IsLocalChatFileSession() AndAlso Not returnMarkdown Then
                    sb.AppendLine(LocalPdfTextForAgent(pdfResult))
                Else
                    sb.AppendLine(If(System.String.IsNullOrWhiteSpace(pdfResult.Content), "(no extractable text)", pdfResult.Content))
                End If
                sb.AppendLine()
            Next

            response.Success = System.String.IsNullOrEmpty(response.ErrorCode)
            response.Response = sb.ToString().TrimEnd()

        Catch ex As System.OperationCanceledException
            Throw
        Catch ex As System.Exception
            response.Success = False
            response.ErrorMessage = ex.Message
            response.Response = $"Error extracting PDF text: {ex.Message}"
        End Try

        Return response
    End Function



    ' ═══════════════════════════════════════════════════════════════════════════
    '  TOOL EXECUTION: merge_pdfs
    ' ═══════════════════════════════════════════════════════════════════════════

    Private Async Function ExecuteMergePdfsTool(
            toolCall As ToolCall, context As ToolExecutionContext, ct As CancellationToken) As Task(Of ToolResponse)

        If IsLocalChatFileSession() Then Return ExecuteLocalChatPdf(toolCall, context, ct)

        Dim response As New ToolResponse() With {
            .CallId = toolCall.CallId, .ToolName = toolCall.ToolName, .Timestamp = DateTime.UtcNow
        }

        Try
            Dim targetNames = GetArgStringArray(toolCall.Arguments, "attachment_names")
            Dim outputName = If(GetArgString(toolCall.Arguments, "output_filename"), "merged.pdf")

            Dim toMerge As List(Of AutoPilotAttachmentInfo)
            If targetNames.Count > 0 Then
                toMerge = New List(Of AutoPilotAttachmentInfo)()
                For Each name In targetNames
                    Dim found = _apCurrentAttachments?.FirstOrDefault(
                        Function(a) a.OriginalFileName.Equals(name, StringComparison.OrdinalIgnoreCase) AndAlso
                                    Not a.IsOverSizeLimit AndAlso a.TempFilePath IsNot Nothing)
                    If found IsNot Nothing Then toMerge.Add(found)
                Next
            Else
                toMerge = _apCurrentAttachments?.Where(
                    Function(a) a.Extension = ".pdf" AndAlso Not a.IsOverSizeLimit AndAlso a.TempFilePath IsNot Nothing).ToList()
            End If

            If toMerge Is Nothing OrElse toMerge.Count < 2 Then
                response.Success = False
                response.Response = "Need at least 2 PDF attachments to merge."
                Return response
            End If

            context.Log($"Merging {toMerge.Count} PDFs into {outputName}")
            Dim outputPath = Global.SharedLibrary.Agents.FilePathBudget.GeneratedFilePath(_apCurrentTempDir, outputName)
            outputName = System.IO.Path.GetFileName(outputPath)

            Using outputDoc As New PdfSharp.Pdf.PdfDocument()
                For Each att In toMerge
                    Using inputDoc = PdfSharp.Pdf.IO.PdfReader.Open(att.TempFilePath, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import)
                        For Each page In inputDoc.Pages
                            outputDoc.AddPage(page)
                        Next
                    End Using
                Next
                outputDoc.Save(outputPath)
            End Using

            toMerge(0).OutputFiles.Add(outputPath)
            response.Success = True
            response.Response = $"Successfully merged {toMerge.Count} PDFs into {outputName} ({New FileInfo(outputPath).Length / 1024:F0} KB)."

        Catch ex As Exception
            response.Success = False
            response.ErrorMessage = ex.Message
            response.Response = $"Error merging PDFs: {ex.Message}"
        End Try

        Return response
    End Function




    ' ═══════════════════════════════════════════════════════════════════════════
    '  TOOL EXECUTION: create_pdf_from_text
    ' ═══════════════════════════════════════════════════════════════════════════

    Private Function ExecuteCreatePdfFromTextTool(toolCall As ToolCall, context As ToolExecutionContext) As ToolResponse
        Dim response As New ToolResponse() With {
            .CallId = toolCall.CallId, .ToolName = toolCall.ToolName, .Timestamp = DateTime.UtcNow
        }

        Try
            Dim content = GetArgString(toolCall.Arguments, "content")
            If String.IsNullOrWhiteSpace(content) Then
                response.Success = False
                response.Response = "Missing required parameter: content"
                Return response
            End If

            Dim outputName = If(GetArgString(toolCall.Arguments, "output_filename"), "output.pdf")
            Dim title = GetArgString(toolCall.Arguments, "title")
            Dim outputPath = Global.SharedLibrary.Agents.FilePathBudget.GeneratedFilePath(_apCurrentTempDir, outputName)
            outputName = System.IO.Path.GetFileName(outputPath)

            context.Log($"Creating PDF: {outputName}")
            ApDashboardLog($"📝 Creating PDF: {outputName}", "step")

            ' Ensure font resolver is configured before any XFont usage
            EnsureApPdfSharpFontResolver()

            Using doc As New PdfSharp.Pdf.PdfDocument()
                doc.Info.Title = If(title, "Generated Document")

                RenderMarkdownToPdf(doc, title, content)

                doc.Save(outputPath)
            End Using

            RegisterAutoPilotGeneratedOutputFile(outputPath)

            response.Success = True
            response.Response = $"PDF created: {outputName} ({New FileInfo(outputPath).Length / 1024:F0} KB)"
            ApDashboardLog($"✓ PDF created: {outputName}", "info")

        Catch ex As Exception
            response.Success = False
            response.ErrorMessage = ex.Message
            response.Response = $"Error creating PDF: {ex.Message}"
        End Try

        Return response
    End Function


    ' ═══════════════════════════════════════════════════════════════════════════
    '  MARKDOWN → PDF RENDERING (word-wrapped, inline formatting)
    ' ═══════════════════════════════════════════════════════════════════════════

    ''' <summary>Represents a single inline text run with its resolved style.</summary>
    Private NotInheritable Class ApPdfInlineRun
        Public Property Text As String
        Public Property Bold As Boolean
        Public Property Italic As Boolean
        Public Property Code As Boolean
        Public Property Url As String
    End Class

    ''' <summary>Page layout state shared while rendering Markdown content to a PDF.</summary>
    Private NotInheritable Class ApPdfLayout
        Implements System.IDisposable

        Public Doc As PdfSharp.Pdf.PdfDocument
        Public Gfx As PdfSharp.Drawing.XGraphics
        Public Page As PdfSharp.Pdf.PdfPage
        Public Y As Double
        Public ReadOnly Margin As Double = 50.0
        Public ReadOnly PageWidth As Double = 595.0  ' A4
        Public ReadOnly PageHeight As Double = 842.0

        Private _disposed As Boolean

        Public ReadOnly Property UsableWidth As Double
            Get
                Return PageWidth - 2 * Margin
            End Get
        End Property

        Public Sub NewPage()
            ' PDFsharp permits only one live XGraphics instance per PdfPage.
            ' Release the previous page graphics before moving to the next page.
            DisposeGraphics()

            Page = Doc.AddPage()
            Page.Width = PageWidth
            Page.Height = PageHeight
            Gfx = PdfSharp.Drawing.XGraphics.FromPdfPage(Page)
            Y = Margin
        End Sub

        Public Sub DisposeGraphics()
            If Gfx IsNot Nothing Then
                Gfx.Dispose()
                Gfx = Nothing
            End If
        End Sub

        ''' <summary>Ensures the given vertical space fits, adding a page if needed.</summary>
        Public Sub EnsureSpace(requiredHeight As Double)
            If Y + requiredHeight > PageHeight - Margin Then NewPage()
        End Sub

        Public Sub Dispose() Implements System.IDisposable.Dispose
            If _disposed Then Return
            DisposeGraphics()
            _disposed = True
        End Sub
    End Class

    ''' <summary>Renders Markdown-formatted content to the PDF with word wrapping and inline styling.</summary>
    Private Sub RenderMarkdownToPdf(doc As PdfSharp.Pdf.PdfDocument, title As String, content As String)
        Using layout As New ApPdfLayout() With {.Doc = doc}
            layout.NewPage()

        If Not String.IsNullOrWhiteSpace(title) Then
            Dim titleFont = New PdfSharp.Drawing.XFont("Arial", 16, PdfSharp.Drawing.XFontStyleEx.Bold)
            DrawWrappedRuns(layout, New List(Of ApPdfInlineRun) From {New ApPdfInlineRun() With {.Text = title, .Bold = True}}, titleFont, 0.0, 20.0)
            layout.Y += 10.0
        End If

        Dim lines = content.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf).Split(vbLf(0))
        Dim i = 0
        While i < lines.Length
            ' Fenced code block: collect lines until the closing fence.
            Dim fenceMatch = System.Text.RegularExpressions.Regex.Match(lines(i), "^\s*(```|~~~)")
            If fenceMatch.Success Then
                Dim fence = fenceMatch.Groups(1).Value
                Dim codeLines As New List(Of String)()
                i += 1
                While i < lines.Length AndAlso Not lines(i).TrimStart().StartsWith(fence)
                    codeLines.Add(lines(i))
                    i += 1
                End While
                If i < lines.Length Then i += 1 ' skip closing fence
                DrawCodeBlock(layout, codeLines)
            ElseIf IsTableRow(lines(i)) AndAlso i + 1 < lines.Length AndAlso IsTableSeparator(lines(i + 1)) Then
                ' Pipe table: header row, separator row, then body rows until a non-table line.
                Dim tableLines As New List(Of String)()
                tableLines.Add(lines(i))          ' header
                i += 2                             ' skip separator
                While i < lines.Length AndAlso IsTableRow(lines(i))
                    tableLines.Add(lines(i))
                    i += 1
                End While
                DrawTable(layout, tableLines)
            Else
                RenderMarkdownLine(layout, lines(i))
                i += 1
            End If
        End While

            ' The last page still has a live drawing context at this point.
            ' Dispose it before reopening pages to append page-number footers.
            layout.DisposeGraphics()
            DrawPageNumbers(layout)
        End Using
    End Sub

    ''' <summary>Returns True when a line looks like a Markdown pipe-table row.</summary>
    Private Function IsTableRow(line As String) As Boolean
        If String.IsNullOrWhiteSpace(line) Then Return False
        Return line.Trim().Contains("|"c)
    End Function

    ''' <summary>Returns True when a line is a Markdown table separator (e.g. |---|:--:|).</summary>
    Private Function IsTableSeparator(line As String) As Boolean
        If String.IsNullOrWhiteSpace(line) Then Return False
        Return System.Text.RegularExpressions.Regex.IsMatch(line.Trim(), "^\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?$")
    End Function

    ''' <summary>Splits a pipe-table row into trimmed cell values, ignoring outer pipes.</summary>
    Private Function SplitTableRow(line As String) As List(Of String)
        Dim trimmed = line.Trim()
        If trimmed.StartsWith("|") Then trimmed = trimmed.Substring(1)
        If trimmed.EndsWith("|") Then trimmed = trimmed.Substring(0, trimmed.Length - 1)
        ' Split on unescaped pipes.
        Dim parts = System.Text.RegularExpressions.Regex.Split(trimmed, "(?<!\\)\|")
        Return parts.Select(Function(p) p.Replace("\|", "|").Trim()).ToList()
    End Function

    ''' <summary>
    ''' Renders a Markdown pipe table as a bordered grid with a shaded, bold header row.
    ''' Column widths are distributed evenly across the usable page width; cell text wraps.
    ''' </summary>
    Private Sub DrawTable(layout As ApPdfLayout, tableLines As List(Of String))
        Const fontSize As Double = 10.0
        Const cellPad As Double = 4.0
        Dim lineHeight = fontSize + 3.0

        Dim rows = tableLines.Select(AddressOf SplitTableRow).ToList()
        If rows.Count = 0 Then Return
        Dim colCount = rows.Max(Function(r) r.Count)
        If colCount = 0 Then Return

        Dim colWidth = layout.UsableWidth / colCount
        Dim headerFont = New PdfSharp.Drawing.XFont("Arial", fontSize, PdfSharp.Drawing.XFontStyleEx.Bold)
        Dim bodyFont = New PdfSharp.Drawing.XFont("Arial", fontSize)
        Dim borderPen As New PdfSharp.Drawing.XPen(PdfSharp.Drawing.XColor.FromArgb(180, 180, 180), 0.6)
        Dim headerBrush As New PdfSharp.Drawing.XSolidBrush(PdfSharp.Drawing.XColor.FromArgb(238, 238, 238))

        layout.Y += 4.0

        For rowIndex = 0 To rows.Count - 1
            Dim row = rows(rowIndex)
            Dim isHeader = (rowIndex = 0)
            Dim cellFont = If(isHeader, headerFont, bodyFont)

            ' Pre-compute wrapped lines per cell to determine the row height.
            Dim wrappedCells As New List(Of List(Of String))()
            Dim maxLines = 1
            For col = 0 To colCount - 1
                Dim cellText = If(col < row.Count, row(col), String.Empty)
                Dim wrapped = WrapPlainText(layout, cellText, cellFont, colWidth - 2 * cellPad)
                wrappedCells.Add(wrapped)
                maxLines = Math.Max(maxLines, wrapped.Count)
            Next

            Dim rowHeight = maxLines * lineHeight + 2 * cellPad
            layout.EnsureSpace(rowHeight)
            Dim rowTop = layout.Y

            ' Header background.
            If isHeader Then
                layout.Gfx.DrawRectangle(headerBrush, layout.Margin, rowTop, layout.UsableWidth, rowHeight)
            End If

            ' Cell text and vertical borders.
            For col = 0 To colCount - 1
                Dim cellX = layout.Margin + col * colWidth
                Dim textY = rowTop + cellPad
                For Each cellLine In wrappedCells(col)
                    layout.Gfx.DrawString(cellLine, cellFont, PdfSharp.Drawing.XBrushes.Black,
                                          New PdfSharp.Drawing.XRect(cellX + cellPad, textY, colWidth - 2 * cellPad, lineHeight),
                                          PdfSharp.Drawing.XStringFormats.TopLeft)
                    textY += lineHeight
                Next
                layout.Gfx.DrawLine(borderPen, cellX, rowTop, cellX, rowTop + rowHeight)
            Next

            ' Right border and horizontal borders.
            layout.Gfx.DrawLine(borderPen, layout.Margin + layout.UsableWidth, rowTop, layout.Margin + layout.UsableWidth, rowTop + rowHeight)
            layout.Gfx.DrawLine(borderPen, layout.Margin, rowTop, layout.Margin + layout.UsableWidth, rowTop)
            layout.Gfx.DrawLine(borderPen, layout.Margin, rowTop + rowHeight, layout.Margin + layout.UsableWidth, rowTop + rowHeight)

            layout.Y += rowHeight
        Next

        layout.Y += 6.0
    End Sub

    ''' <summary>Word-wraps plain (unstyled) text to a maximum width, returning the wrapped lines.</summary>
    Private Function WrapPlainText(layout As ApPdfLayout, text As String,
                                   font As PdfSharp.Drawing.XFont, maxWidth As Double) As List(Of String)
        Dim result As New List(Of String)()
        ' Strip inline markers so table cells read cleanly (deterministic, format-agnostic).
        Dim plain = System.Text.RegularExpressions.Regex.Replace(text, "\[([^\]]+)\]\(([^)]+)\)", "$1")
        plain = plain.Replace("**", "").Replace("`", "")

        If String.IsNullOrEmpty(plain) Then
            result.Add(String.Empty)
            Return result
        End If

        Dim words = plain.Split(" "c)
        Dim current As New System.Text.StringBuilder()
        For Each word In words
            Dim candidate = If(current.Length = 0, word, current.ToString() & " " & word)
            If layout.Gfx.MeasureString(candidate, font).Width > maxWidth AndAlso current.Length > 0 Then
                result.Add(current.ToString())
                current.Clear()
                current.Append(word)
            Else
                current.Clear()
                current.Append(candidate)
            End If
        Next
        If current.Length > 0 Then result.Add(current.ToString())
        If result.Count = 0 Then result.Add(String.Empty)
        Return result
    End Function

    ''' <summary>Stamps a centered "Page X of Y" footer on every page of the document.</summary>
    Private Sub DrawPageNumbers(layout As ApPdfLayout)
        Dim footerFont = New PdfSharp.Drawing.XFont("Arial", 8)
        Dim total = layout.Doc.PageCount
        For idx = 0 To total - 1
            Dim pg = layout.Doc.Pages(idx)
            Using g = PdfSharp.Drawing.XGraphics.FromPdfPage(pg)
                Dim label = $"Page {idx + 1} of {total}"
                g.DrawString(label, footerFont, PdfSharp.Drawing.XBrushes.Gray,
                             New PdfSharp.Drawing.XRect(0, layout.PageHeight - 30, layout.PageWidth, 20),
                             PdfSharp.Drawing.XStringFormats.TopCenter)
            End Using
        Next
    End Sub

    ''' <summary>Renders a verbatim code block in a monospace font over a light shaded background.</summary>
    Private Sub DrawCodeBlock(layout As ApPdfLayout, codeLines As List(Of String))
        Const fontSize As Double = 9.5
        Dim lineHeight = fontSize + 3.0
        Dim codeFont = New PdfSharp.Drawing.XFont("Courier New", fontSize)
        Dim pad = 6.0
        layout.Y += 4.0

        For Each cl In codeLines
            layout.EnsureSpace(lineHeight)
            ' Shaded background strip for the line.
            layout.Gfx.DrawRectangle(New PdfSharp.Drawing.XSolidBrush(PdfSharp.Drawing.XColor.FromArgb(245, 245, 245)),
                                     layout.Margin, layout.Y, layout.UsableWidth, lineHeight)
            layout.Gfx.DrawString(If(cl, String.Empty), codeFont, PdfSharp.Drawing.XBrushes.DarkSlateGray,
                                  New PdfSharp.Drawing.XRect(layout.Margin + pad, layout.Y, layout.UsableWidth - pad, lineHeight),
                                  PdfSharp.Drawing.XStringFormats.TopLeft)
            layout.Y += lineHeight
        Next
        layout.Y += 4.0
    End Sub

    ''' <summary>Renders one Markdown source line (heading, rule, list item, or paragraph) into the layout.</summary>
    Private Sub RenderMarkdownLine(layout As ApPdfLayout, rawLine As String)
        ' Blank line → paragraph spacing.
        If String.IsNullOrWhiteSpace(rawLine) Then
            layout.Y += 8.0
            Return
        End If

        ' Horizontal rule: a line consisting only of 3+ of -, *, or _ (optionally spaced).
        Dim ruleCandidate = rawLine.Trim()
        If System.Text.RegularExpressions.Regex.IsMatch(ruleCandidate, "^(\s*([-*_])\s*){3,}$") Then
            DrawHorizontalRule(layout)
            Return
        End If

        ' Blockquote: leading '>' → indented, gray, with a left rule bar.
        Dim quoteMatch = System.Text.RegularExpressions.Regex.Match(rawLine, "^\s*>\s?(.*)$")
        If quoteMatch.Success Then
            DrawBlockquoteLine(layout, quoteMatch.Groups(1).Value)
            Return
        End If

        Dim text = rawLine
        Dim indent = 0.0
        Dim fontSize = 11.0
        Dim bold = False
        Dim bulletPrefix As String = Nothing

        ' Headings: leading '#' markers.
        Dim headingMatch = System.Text.RegularExpressions.Regex.Match(text, "^(#{1,6})\s+(.*)$")
        If headingMatch.Success Then
            Dim level = headingMatch.Groups(1).Value.Length
            text = headingMatch.Groups(2).Value
            fontSize = Math.Max(12.0, 20.0 - (level - 1) * 2.0)
            bold = True
            layout.Y += 6.0
        Else
            ' Unordered list items: -, *, or + followed by space.
            Dim bulletMatch = System.Text.RegularExpressions.Regex.Match(text, "^(\s*)([-*+])\s+(.*)$")
            Dim orderedMatch = System.Text.RegularExpressions.Regex.Match(text, "^(\s*)(\d+[.)])\s+(.*)$")
            If bulletMatch.Success Then
                indent = ListIndent(bulletMatch.Groups(1).Value)
                bulletPrefix = "•  "
                text = bulletMatch.Groups(3).Value
            ElseIf orderedMatch.Success Then
                indent = ListIndent(orderedMatch.Groups(1).Value)
                bulletPrefix = orderedMatch.Groups(2).Value & "  "
                text = orderedMatch.Groups(3).Value
            End If
        End If

        Dim runs = ParseInlineMarkdown(text)
        If bulletPrefix IsNot Nothing Then
            runs.Insert(0, New ApPdfInlineRun() With {.Text = bulletPrefix})
        End If

        Dim style = If(bold, PdfSharp.Drawing.XFontStyleEx.Bold, PdfSharp.Drawing.XFontStyleEx.Regular)
        Dim baseFont = New PdfSharp.Drawing.XFont("Arial", fontSize, style)
        Dim lineHeight = fontSize + 4.0
        DrawWrappedRuns(layout, runs, baseFont, indent, lineHeight)
    End Sub

    ''' <summary>
    ''' Computes the horizontal indent (in points) for a list item from its leading whitespace,
    ''' mapping each nesting level to a fixed step so nested lists are clearly offset from their parent.
    ''' </summary>
    Private Function ListIndent(leadingWhitespace As String) As Double
        Const spacesPerLevel As Integer = 2
        Const pointsPerLevel As Double = 18.0
        Const baseIndent As Double = 18.0

        ' Normalize tabs to the per-level space width so mixed indentation still maps to levels.
        Dim spaceCount = 0
        For Each ch In leadingWhitespace
            spaceCount += If(ch = vbTab(0), spacesPerLevel, 1)
        Next

        Dim level = spaceCount \ spacesPerLevel
        Return baseIndent + level * pointsPerLevel
    End Function

    ''' <summary>
    ''' Registers a clickable web-link annotation over a token rectangle, converting the
    ''' top-left drawing coordinates into PDF user space (bottom-left origin).
    ''' </summary>
    Private Sub AddWebLinkAnnotation(layout As ApPdfLayout, x As Double, topY As Double,
                                     width As Double, height As Double, url As String)
        Dim pdfBottom = layout.PageHeight - (topY + height)
        Dim pdfTop = layout.PageHeight - topY
        Dim rect As New PdfSharp.Pdf.PdfRectangle(
            New PdfSharp.Drawing.XPoint(x, pdfBottom),
            New PdfSharp.Drawing.XPoint(x + width, pdfTop))
        layout.Page.AddWebLink(rect, url)
    End Sub

    ''' <summary>Renders one blockquote line: gray italic text indented behind a left rule bar.</summary>
    Private Sub DrawBlockquoteLine(layout As ApPdfLayout, quoteText As String)
        Const fontSize As Double = 11.0
        Dim lineHeight = fontSize + 4.0
        Dim indent = 18.0
        layout.EnsureSpace(lineHeight)

        ' Left vertical bar.
        Dim barPen As New PdfSharp.Drawing.XPen(PdfSharp.Drawing.XColor.FromArgb(200, 200, 200), 2.0)
        layout.Gfx.DrawLine(barPen, layout.Margin + 6.0, layout.Y, layout.Margin + 6.0, layout.Y + lineHeight)

        Dim runs = ParseInlineMarkdown(quoteText)
        Dim baseFont = New PdfSharp.Drawing.XFont("Arial", fontSize, PdfSharp.Drawing.XFontStyleEx.Italic)
        DrawWrappedRuns(layout, runs, baseFont, indent, lineHeight)
    End Sub

    ''' <summary>Draws a horizontal rule spanning the usable page width, paging if required.</summary>
    Private Sub DrawHorizontalRule(layout As ApPdfLayout)
        layout.Y += 4.0
        layout.EnsureSpace(10.0)
        Dim pen As New PdfSharp.Drawing.XPen(PdfSharp.Drawing.XColors.Gray, 0.75)
        Dim ruleY = layout.Y + 3.0
        layout.Gfx.DrawLine(pen, layout.Margin, ruleY, layout.Margin + layout.UsableWidth, ruleY)
        layout.Y += 12.0
    End Sub

    ''' <summary>Parses inline Markdown (links, **bold**, *italic*/_italic_, `code`) into styled runs.</summary>
    Private Function ParseInlineMarkdown(text As String) As List(Of ApPdfInlineRun)
        Dim runs As New List(Of ApPdfInlineRun)()
        Dim buffer As New System.Text.StringBuilder()
        Dim bold = False
        Dim italic = False
        Dim code = False
        Dim i = 0

        Dim flush = Sub()
                        If buffer.Length > 0 Then
                            runs.Add(New ApPdfInlineRun() With {.Text = buffer.ToString(), .Bold = bold, .Italic = italic, .Code = code})
                            buffer.Clear()
                        End If
                    End Sub

        Dim linkPattern As New System.Text.RegularExpressions.Regex("\[([^\]]+)\]\(([^)]+)\)")

        While i < text.Length
            Dim c = text(i)

            ' Link [label](url): emit the label runs carrying the URL.
            If Not code AndAlso c = "["c Then
                Dim m = linkPattern.Match(text, i)
                If m.Success AndAlso m.Index = i Then
                    flush()
                    Dim label = m.Groups(1).Value
                    Dim url = m.Groups(2).Value
                    For Each labelRun In ParseInlineMarkdown(label)
                        labelRun.Url = url
                        labelRun.Bold = labelRun.Bold Or bold
                        labelRun.Italic = labelRun.Italic Or italic
                        runs.Add(labelRun)
                    Next
                    i = m.Index + m.Length
                    Continue While
                End If
            End If

            If c = "`"c Then
                flush()
                code = Not code
                i += 1
            ElseIf Not code AndAlso c = "*"c AndAlso i + 1 < text.Length AndAlso text(i + 1) = "*"c Then
                flush()
                bold = Not bold
                i += 2
            ElseIf Not code AndAlso (c = "*"c OrElse c = "_"c) Then
                flush()
                italic = Not italic
                i += 1
            ElseIf c = "\"c AndAlso i + 1 < text.Length Then
                buffer.Append(text(i + 1))
                i += 2
            Else
                buffer.Append(c)
                i += 1
            End If
        End While

        flush()
        If runs.Count = 0 Then runs.Add(New ApPdfInlineRun() With {.Text = String.Empty})
        Return runs
    End Function

    ''' <summary>Word-wraps a sequence of styled runs across the page, drawing each token and paging as needed.</summary>
    Private Sub DrawWrappedRuns(layout As ApPdfLayout, runs As List(Of ApPdfInlineRun),
                                baseFont As PdfSharp.Drawing.XFont, indent As Double, lineHeight As Double)
        Dim available = layout.UsableWidth - indent
        Dim x = layout.Margin + indent
        Dim lineStarted = False

        layout.EnsureSpace(lineHeight)

        For Each run In runs
            Dim runFont = ResolveRunFont(baseFont, run)
            ' Preserve spaces by splitting while keeping whitespace tokens.
            Dim tokens = System.Text.RegularExpressions.Regex.Split(run.Text, "(\s+)")
            For Each token In tokens
                If token.Length = 0 Then Continue For
                Dim tokenWidth = layout.Gfx.MeasureString(token, runFont).Width

                ' Wrap when the token no longer fits on the current line.
                If lineStarted AndAlso x + tokenWidth > layout.Margin + indent + available AndAlso Not String.IsNullOrWhiteSpace(token) Then
                    layout.Y += lineHeight
                    layout.EnsureSpace(lineHeight)
                    x = layout.Margin + indent
                    lineStarted = False
                    ' Skip a leading space token at the start of a wrapped line.
                    If String.IsNullOrWhiteSpace(token) Then Continue For
                End If

                ' Avoid a leading space at the very start of a line.
                If Not lineStarted AndAlso String.IsNullOrWhiteSpace(token) Then Continue For

                Dim isLink = Not String.IsNullOrEmpty(run.Url)
                Dim brush As PdfSharp.Drawing.XBrush
                If isLink Then
                    brush = New PdfSharp.Drawing.XSolidBrush(PdfSharp.Drawing.XColor.FromArgb(0, 102, 204))
                ElseIf run.Code Then
                    brush = PdfSharp.Drawing.XBrushes.DarkSlateGray
                Else
                    brush = PdfSharp.Drawing.XBrushes.Black
                End If

                layout.Gfx.DrawString(token, runFont, brush,
                                      New PdfSharp.Drawing.XRect(x, layout.Y, tokenWidth + 2.0, lineHeight),
                                      PdfSharp.Drawing.XStringFormats.TopLeft)

                If isLink AndAlso Not String.IsNullOrWhiteSpace(token) Then
                    ' Underline and register a clickable web-link annotation over the token rectangle.
                    Dim underlineY = layout.Y + runFont.Height - 1.5
                    layout.Gfx.DrawLine(New PdfSharp.Drawing.XPen(PdfSharp.Drawing.XColor.FromArgb(0, 102, 204), 0.6),
                                        x, underlineY, x + tokenWidth, underlineY)
                    AddWebLinkAnnotation(layout, x, layout.Y, tokenWidth, runFont.Height, run.Url)
                End If

                x += tokenWidth
                lineStarted = True
            Next
        Next

        layout.Y += lineHeight
    End Sub

    ''' <summary>Resolves the concrete font (family and style) for an inline run.</summary>
    Private Function ResolveRunFont(baseFont As PdfSharp.Drawing.XFont, run As ApPdfInlineRun) As PdfSharp.Drawing.XFont
        Dim style = baseFont.Style
        If run.Bold Then style = style Or PdfSharp.Drawing.XFontStyleEx.Bold
        If run.Italic Then style = style Or PdfSharp.Drawing.XFontStyleEx.Italic
        Dim family = If(run.Code, "Courier New", baseFont.FontFamily.Name)
        Return New PdfSharp.Drawing.XFont(family, baseFont.Size, style)
    End Function


    ' ═══════════════════════════════════════════════════════════════════════════
    '  TOOL EXECUTION: split_pdf
    ' ═══════════════════════════════════════════════════════════════════════════
    Private Function ExecuteSplitPdfTool(toolCall As ToolCall, context As ToolExecutionContext, ct As System.Threading.CancellationToken) As ToolResponse
        If IsLocalChatFileSession() Then Return ExecuteLocalChatPdf(toolCall, context, ct)

        Dim response As New ToolResponse() With {
            .CallId = toolCall.CallId, .ToolName = toolCall.ToolName, .Timestamp = DateTime.UtcNow
        }

        Try
            Dim fileName = GetArgString(toolCall.Arguments, "attachment_name")
            Dim startPage = GetArgInt(toolCall.Arguments, "start_page", 0)
            Dim endPage = GetArgInt(toolCall.Arguments, "end_page", 0)
            Dim outputName = If(GetArgString(toolCall.Arguments, "output_filename"), "split.pdf")

            If String.IsNullOrWhiteSpace(fileName) OrElse startPage < 1 OrElse endPage < 1 Then
                response.Success = False
                response.Response = "Missing required parameters: attachment_name, start_page, end_page"
                Return response
            End If

            Dim att = FindAttachment(fileName)
            If att Is Nothing Then response.Success = False : response.Response = $"Attachment '{fileName}' not found." : Return response

            Dim outputPath = Global.SharedLibrary.Agents.FilePathBudget.GeneratedFilePath(_apCurrentTempDir, outputName)
            outputName = System.IO.Path.GetFileName(outputPath)

            context.Log($"Splitting PDF: {fileName} pages {startPage}-{endPage}")

            Using inputDoc = PdfSharp.Pdf.IO.PdfReader.Open(att.TempFilePath, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import)
                If endPage > inputDoc.PageCount Then endPage = inputDoc.PageCount
                If startPage > inputDoc.PageCount Then
                    response.Success = False
                    response.Response = $"Start page {startPage} exceeds document page count ({inputDoc.PageCount})."
                    Return response
                End If

                Using outputDoc As New PdfSharp.Pdf.PdfDocument()
                    For i As Integer = startPage - 1 To endPage - 1
                        outputDoc.AddPage(inputDoc.Pages(i))
                    Next
                    outputDoc.Save(outputPath)
                End Using
            End Using

            att.OutputFiles.Add(outputPath)
            response.Success = True
            response.Response = $"Split PDF: pages {startPage}-{endPage} extracted to {outputName} ({New FileInfo(outputPath).Length / 1024:F0} KB)."

        Catch ex As Exception
            response.Success = False
            response.ErrorMessage = ex.Message
            response.Response = $"Error splitting PDF: {ex.Message}"
        End Try

        Return response
    End Function

    ' ═══════════════════════════════════════════════════════════════════════════
    '  TOOL EXECUTION: add_pdf_watermark
    ' ═══════════════════════════════════════════════════════════════════════════

    Private Function ExecuteAddPdfWatermarkTool(toolCall As ToolCall, context As ToolExecutionContext) As ToolResponse
        Dim response As New ToolResponse() With {
            .CallId = toolCall.CallId, .ToolName = toolCall.ToolName, .Timestamp = DateTime.UtcNow
        }

        Try
            Dim fileName = GetArgString(toolCall.Arguments, "attachment_name")
            Dim watermarkText = GetArgString(toolCall.Arguments, "watermark_text")
            Dim outputName = If(GetArgString(toolCall.Arguments, "output_filename"), "watermarked.pdf")

            If String.IsNullOrWhiteSpace(fileName) OrElse String.IsNullOrWhiteSpace(watermarkText) Then
                response.Success = False
                response.Response = "Missing required parameters: attachment_name, watermark_text"
                Return response
            End If

            Dim att = FindAttachment(fileName)
            If att Is Nothing Then response.Success = False : response.Response = $"Attachment '{fileName}' not found." : Return response

            Dim outputPath = Global.SharedLibrary.Agents.FilePathBudget.GeneratedFilePath(_apCurrentTempDir, outputName, 41)
            outputName = System.IO.Path.GetFileName(outputPath)

            context.Log($"Adding watermark to: {fileName}")
            ApDashboardLog($"💧 Adding watermark to: {fileName}", "step")

            ' Ensure font resolver is configured before any XFont usage
            EnsureApPdfSharpFontResolver()

            Dim inputSize As Long = New FileInfo(att.TempFilePath).Length
            Dim rasterizeWarning As String = Nothing

            ' Check for encryption — encrypted PDFs may silently produce invisible overlays
            Dim isEncrypted = APOverlayIsPdfEncrypted(att.TempFilePath)

            Dim directSuccess As Boolean = False

            If Not isEncrypted Then
                ' Try direct PdfSharp overlay first
                Dim tempOutputPath = outputPath & ".tmp_" & Guid.NewGuid().ToString("N") & ".pdf"
                Try
                    File.Copy(att.TempFilePath, tempOutputPath, True)
                    Using doc = PdfSharp.Pdf.IO.PdfReader.Open(tempOutputPath, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Modify)
                        Dim wmFont = New PdfSharp.Drawing.XFont("Arial", 60, PdfSharp.Drawing.XFontStyleEx.Bold)
                        Dim wmBrush = New PdfSharp.Drawing.XSolidBrush(
                            PdfSharp.Drawing.XColor.FromArgb(80, 180, 180, 180))

                        For Each page In doc.Pages
                            Using gfx = PdfSharp.Drawing.XGraphics.FromPdfPage(page, PdfSharp.Drawing.XGraphicsPdfPageOptions.Append)
                                Dim state = gfx.Save()
                                gfx.TranslateTransform(page.Width.Point / 2, page.Height.Point / 2)
                                gfx.RotateTransform(-45)
                                Dim size = gfx.MeasureString(watermarkText, wmFont)
                                gfx.DrawString(watermarkText, wmFont, wmBrush,
                                               New PdfSharp.Drawing.XRect(-size.Width / 2, -size.Height / 2, size.Width, size.Height),
                                               PdfSharp.Drawing.XStringFormats.Center)
                                gfx.Restore(state)
                            End Using
                        Next
                        doc.Save(tempOutputPath)
                    End Using

                    ' Verify output grew (watermark adds data)
                    Dim outputSize = New FileInfo(tempOutputPath).Length
                    If outputSize > inputSize Then
                        If File.Exists(outputPath) Then File.Delete(outputPath)
                        File.Move(tempOutputPath, outputPath)
                        directSuccess = True
                    End If
                Catch
                    directSuccess = False
                Finally
                    Try : If File.Exists(tempOutputPath) Then File.Delete(tempOutputPath)
                    Catch : End Try
                End Try

                ' Verify page count matches if direct succeeded
                If directSuccess Then
                    Dim pageWarning = APOverlayVerifyPageCount(att.TempFilePath, outputPath)
                    If pageWarning IsNot Nothing Then
                        ' Page count mismatch — discard and fall back to rasterize
                        Try : If File.Exists(outputPath) Then File.Delete(outputPath)
                        Catch : End Try
                        directSuccess = False
                    End If
                End If
            End If

            ' Fallback: rasterize all pages, then apply watermark on clean rasterized pages
            If Not directSuccess Then
                context.Log($"Direct watermark failed or PDF is encrypted — falling back to rasterize for: {fileName}")
                ApDashboardLog($"⚠ Rasterize fallback for watermark: {fileName}", "warn")

                Try
                    APOverlayViaRasterize(att.TempFilePath, outputPath,
                        Sub(gfx As PdfSharp.Drawing.XGraphics, pageW As Double, pageH As Double, pageIdx As Integer)
                            Dim wmFont = New PdfSharp.Drawing.XFont("Arial", 60, PdfSharp.Drawing.XFontStyleEx.Bold)
                            Dim wmBrush = New PdfSharp.Drawing.XSolidBrush(
                                PdfSharp.Drawing.XColor.FromArgb(80, 180, 180, 180))
                            Dim state = gfx.Save()
                            gfx.TranslateTransform(pageW / 2, pageH / 2)
                            gfx.RotateTransform(-45)
                            Dim size = gfx.MeasureString(watermarkText, wmFont)
                            gfx.DrawString(watermarkText, wmFont, wmBrush,
                                           New PdfSharp.Drawing.XRect(-size.Width / 2, -size.Height / 2, size.Width, size.Height),
                                           PdfSharp.Drawing.XStringFormats.Center)
                            gfx.Restore(state)
                        End Sub)

                    rasterizeWarning = If(isEncrypted,
                        "PDF is encrypted or restricted — was rasterized to ensure watermark visibility (text no longer selectable).",
                        "PDF could not be watermarked directly — was rasterized instead (text no longer selectable).")
                Catch rasterEx As Exception
                    Dim msg = rasterEx.Message
                    If String.IsNullOrWhiteSpace(msg) OrElse
                       msg.Equals("No error", StringComparison.OrdinalIgnoreCase) OrElse
                       msg.Equals("No error.", StringComparison.OrdinalIgnoreCase) Then
                        msg = "PDF appears to be encrypted or corrupt and could not be processed"
                    End If
                    response.Success = False
                    response.ErrorMessage = msg
                    response.Response = $"Error adding watermark: {msg}"
                    Return response
                End Try
            End If

            ' Validate output
            APOverlayValidateOutput(att.TempFilePath, outputPath)

            att.OutputFiles.Add(outputPath)
            response.Success = True
            Dim resultMsg = $"Watermark '{watermarkText}' added to {outputName} ({New FileInfo(outputPath).Length / 1024:F0} KB)."
            If Not String.IsNullOrWhiteSpace(rasterizeWarning) Then
                resultMsg &= $" Note: {rasterizeWarning}"
            End If
            response.Response = resultMsg
            ApDashboardLog($"✓ Watermark added: {outputName}", "info")

        Catch ex As Exception
            response.Success = False
            response.ErrorMessage = ex.Message
            response.Response = $"Error adding watermark: {ex.Message}"
        End Try

        Return response
    End Function




    ' ═══════════════════════════════════════════════════════════════════════════
    '  TOOL EXECUTION: redact_pdf
    ' ═══════════════════════════════════════════════════════════════════════════

    Private Async Function ExecuteRedactPdfTool(
            toolCall As ToolCall,
            context As ToolExecutionContext,
            ct As CancellationToken) As Task(Of ToolResponse)

        Dim response As New ToolResponse() With {
            .CallId = toolCall.CallId, .ToolName = toolCall.ToolName, .Timestamp = DateTime.UtcNow
        }

        Try
            Dim fileName = GetArgString(toolCall.Arguments, "attachment_name")
            If String.IsNullOrWhiteSpace(fileName) Then
                response.Success = False
                response.Response = "Missing required parameter: attachment_name"
                Return response
            End If

            Dim att = FindAttachment(fileName)
            If att Is Nothing Then
                response.Success = False
                response.Response = $"Attachment '{fileName}' not found."
                Return response
            End If

            If Not att.TempFilePath.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                response.Success = False
                response.Response = $"'{fileName}' is not a PDF file."
                Return response
            End If

            Dim instruction = GetArgString(toolCall.Arguments, "instruction")
            Dim mode = If(GetArgString(toolCall.Arguments, "mode"), "prepare").Trim().ToLowerInvariant()
            Dim includeReasonCodes = GetArgBool(toolCall.Arguments, "include_reason_codes", False)
            Dim outputName = GetArgString(toolCall.Arguments, "output_filename")

            ' Validate mode
            If mode <> "prepare" AndAlso mode <> "finalize" AndAlso mode <> "prepare_and_finalize" Then
                mode = "prepare"
            End If

            ' Instruction required for prepare modes
            If (mode = "prepare" OrElse mode = "prepare_and_finalize") AndAlso String.IsNullOrWhiteSpace(instruction) Then
                response.Success = False
                response.Response = "Missing required parameter: 'instruction' is required for prepare and prepare_and_finalize modes."
                Return response
            End If

            ' Determine output filename
            Dim baseName = Path.GetFileNameWithoutExtension(att.OriginalFileName)
            Dim suffix = If(mode = "finalize", "_final",
                         If(mode = "prepare_and_finalize", "_redacted_final", "_redacted"))

            If String.IsNullOrWhiteSpace(outputName) Then
                outputName = baseName & suffix & ".pdf"
            End If
            If Not outputName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                outputName &= ".pdf"
            End If

            Dim outputPath = Global.SharedLibrary.Agents.FilePathBudget.GeneratedFilePath(_apCurrentTempDir, outputName)

            ' Prevent filename collision
            Dim counter = 1
            While File.Exists(outputPath)
                outputName = baseName & suffix & $"_{counter}.pdf"
                outputPath = Global.SharedLibrary.Agents.FilePathBudget.GeneratedFilePath(_apCurrentTempDir, outputName)
                counter += 1
            End While
            outputName = System.IO.Path.GetFileName(outputPath)

            context.Log($"PDF redaction ({mode}): {fileName}" &
                        If(Not String.IsNullOrWhiteSpace(instruction), $" — {instruction}", ""))
            ApDashboardLog($"🔒 PDF redaction ({mode}): {fileName}", "step")

            EnsureApPdfSharpFontResolver()

            If mode = "finalize" Then
                ' Finalize-only: burn in existing annotations
                Await Task.Run(Sub() APRedactFinalizeOnly(att.TempFilePath, outputPath, includeReasonCodes, 300))

                att.OutputFiles.Add(outputPath)
                response.Success = True
                response.Response = $"PDF finalized (annotations burned in): {outputName} ({New FileInfo(outputPath).Length / 1024:F0} KB). " &
                    "All redaction boxes are now permanent black rectangles."
                ApDashboardLog($"✓ PDF finalized: {outputName}", "info")

            Else
                ' Prepare (with optional finalize)
                Dim finalize As Boolean = (mode = "prepare_and_finalize")
                Dim result = Await APRedactPdf(att.TempFilePath, outputPath, instruction,
                                                finalize, includeReasonCodes, ct)

                If result Is Nothing Then
                    response.Success = False
                    response.Response = $"Redaction failed for '{fileName}'. The PDF may contain no extractable text " &
                        "(run OCR first), the AI may have returned an empty/unparseable response, or no matching " &
                        "text was found for the identified redactions. You may want to retry."
                    ApDashboardLog($"⚠ Redaction failed for: {fileName}", "warn")
                    Return response
                End If

                If result = "no_redactions" Then
                    response.Success = True
                    response.Response = $"The AI found nothing to redact in '{fileName}' based on the instruction: '{instruction}'."
                    ApDashboardLog($"ℹ No redactions found in: {fileName}", "info")
                    Return response
                End If

                att.OutputFiles.Add(outputPath)
                response.Success = True
                Dim sizeKb = If(File.Exists(outputPath), $" ({New FileInfo(outputPath).Length / 1024:F0} KB)", "")
                response.Response = $"PDF redacted: {result} Output: {outputName}{sizeKb}."
                If Not finalize Then
                    response.Response &= " Note: redaction boxes are currently removable annotations. " &
                        "Call this tool again with mode='finalize' on the output file to make them permanent."
                End If
                ApDashboardLog($"✓ PDF redacted: {outputName}", "info")
            End If

        Catch ex As OperationCanceledException
            response.Success = False
            response.ErrorMessage = "Operation was cancelled."
            response.Response = response.ErrorMessage
        Catch ex As Exception
            response.Success = False
            response.ErrorMessage = ex.Message
            response.Response = $"Error during PDF redaction: {ex.Message}"
        End Try

        Return response
    End Function


    ' ═══════════════════════════════════════════════════════════════════════════
    '  HELPER: Ensure PdfSharp font resolver is configured
    ' ═══════════════════════════════════════════════════════════════════════════

    Private Shared Sub EnsureApPdfSharpFontResolver()
        Global.SharedLibrary.Agents.WindowsPdfFontResolver.EnsureAvailable()
    End Sub



    ' ═══════════════════════════════════════════════════════════════════════════
    '  TOOL EXECUTION: overlay_pdf
    ' ═══════════════════════════════════════════════════════════════════════════

    Private Async Function ExecuteOverlayPdfTool(
            toolCall As ToolCall,
            context As ToolExecutionContext,
            ct As CancellationToken) As Task(Of ToolResponse)

        Dim response As New ToolResponse() With {
            .CallId = toolCall.CallId, .ToolName = toolCall.ToolName, .Timestamp = DateTime.UtcNow
        }

        Try
            Dim fileName = GetArgString(toolCall.Arguments, "attachment_name")
            If String.IsNullOrWhiteSpace(fileName) Then
                response.Success = False
                response.Response = "Missing required parameter: attachment_name"
                Return response
            End If

            Dim att = FindAttachment(fileName)
            If att Is Nothing Then
                response.Success = False
                response.Response = $"Attachment '{fileName}' not found."
                Return response
            End If

            If Not att.TempFilePath.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                response.Success = False
                response.Response = $"'{fileName}' is not a PDF file."
                Return response
            End If

            ' Parse elements array
            Dim elementsArray As JArray = Nothing
            If toolCall.Arguments IsNot Nothing AndAlso toolCall.Arguments.ContainsKey("elements") Then
                Dim elemObj = toolCall.Arguments("elements")
                If TypeOf elemObj Is JArray Then elementsArray = DirectCast(elemObj, JArray)
            End If

            If elementsArray Is Nothing OrElse elementsArray.Count = 0 Then
                response.Success = False
                response.Response = "Missing required parameter: elements (must be a non-empty array)"
                Return response
            End If

            ' Determine output filename
            Dim outputName = GetArgString(toolCall.Arguments, "output_filename")
            If String.IsNullOrWhiteSpace(outputName) Then
                outputName = Path.GetFileNameWithoutExtension(att.OriginalFileName) & "_overlay.pdf"
            End If
            If Not outputName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                outputName &= ".pdf"
            End If

            Dim outputPath = Global.SharedLibrary.Agents.FilePathBudget.GeneratedFilePath(_apCurrentTempDir, outputName, 41)

            ' Prevent filename collision
            Dim counter = 1
            While File.Exists(outputPath)
                outputName = Path.GetFileNameWithoutExtension(att.OriginalFileName) & $"_overlay_{counter}.pdf"
                outputPath = Global.SharedLibrary.Agents.FilePathBudget.GeneratedFilePath(_apCurrentTempDir, outputName, 41)
                counter += 1
            End While
            outputName = System.IO.Path.GetFileName(outputPath)

            context.Log($"Overlaying {elementsArray.Count} element(s) on: {fileName}")
            ApDashboardLog($"🖌 Overlaying {elementsArray.Count} element(s) on: {fileName}", "step")

            EnsureApPdfSharpFontResolver()

            ' Pre-resolve all image attachments to avoid repeated lookups
            Dim imageCache As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
            For Each elemObj As JObject In elementsArray
                Dim elemType = If(elemObj.Value(Of String)("type"), "text").ToLowerInvariant()
                If elemType = "image" Then
                    Dim imgName = elemObj.Value(Of String)("image_attachment_name")
                    If Not String.IsNullOrWhiteSpace(imgName) AndAlso Not imageCache.ContainsKey(imgName) Then
                        Dim imgAtt = FindAttachment(imgName)
                        If imgAtt IsNot Nothing AndAlso imgAtt.TempFilePath IsNot Nothing AndAlso File.Exists(imgAtt.TempFilePath) Then
                            imageCache(imgName) = imgAtt.TempFilePath
                        End If
                    End If
                End If
            Next

            Dim inputSize As Long = New FileInfo(att.TempFilePath).Length
            Dim rasterizeWarning As String = Nothing
            Dim textCount = 0
            Dim imageCount = 0

            ' Check for encryption — encrypted PDFs may silently produce invisible overlays
            Dim isEncrypted = APOverlayIsPdfEncrypted(att.TempFilePath)

            Dim directSuccess As Boolean = False

            If Not isEncrypted Then
                ' ── Try direct PdfSharp overlay first ──
                Dim tempWorkPath = outputPath & ".tmp_" & Guid.NewGuid().ToString("N") & ".pdf"
                Dim directTextCount = 0
                Dim directImageCount = 0

                Try
                    File.Copy(att.TempFilePath, tempWorkPath, True)

                    Using doc = PdfSharp.Pdf.IO.PdfReader.Open(tempWorkPath, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Modify)
                        Dim totalPages = doc.PageCount

                        APOverlayDrawElements(doc, totalPages, elementsArray, imageCache, context,
                                              directTextCount, directImageCount)

                        doc.Save(tempWorkPath)
                    End Using

                    ' Verify output grew (overlay adds image/text data)
                    Dim outputSize = New FileInfo(tempWorkPath).Length
                    If outputSize > inputSize Then
                        If File.Exists(outputPath) Then File.Delete(outputPath)
                        File.Move(tempWorkPath, outputPath)
                        directSuccess = True
                        textCount = directTextCount
                        imageCount = directImageCount
                    End If
                Catch
                    directSuccess = False
                Finally
                    Try : If File.Exists(tempWorkPath) Then File.Delete(tempWorkPath)
                    Catch : End Try
                End Try

                ' Verify page count matches if direct succeeded
                If directSuccess Then
                    Dim pageWarning = APOverlayVerifyPageCount(att.TempFilePath, outputPath)
                    If pageWarning IsNot Nothing Then
                        ' Page count mismatch — discard and fall back to rasterize
                        Try : If File.Exists(outputPath) Then File.Delete(outputPath)
                        Catch : End Try
                        directSuccess = False
                    End If
                End If
            End If

            ' ── Fallback: rasterize affected pages, then re-apply overlay ──
            If Not directSuccess Then
                context.Log($"Direct overlay failed or PDF is encrypted — falling back to rasterize for: {fileName}")
                ApDashboardLog($"⚠ Rasterize fallback for overlay: {fileName}", "warn")

                textCount = 0
                imageCount = 0

                Try
                    ' Build a lookup: which page indices need overlay elements?
                    ' We rasterize ALL pages (to handle encrypted PDFs where even non-overlaid
                    ' pages can't be copied via PdfSharp Import mode), then draw elements on
                    ' the appropriate pages.
                    APOverlayViaRasterizeWithElements(att.TempFilePath, outputPath, elementsArray,
                                                      imageCache, context, textCount, imageCount)

                    rasterizeWarning = If(isEncrypted,
                        "PDF is encrypted or restricted — was rasterized to ensure overlay visibility (text no longer selectable).",
                        "PDF could not be overlaid directly — was rasterized instead (text no longer selectable).")
                Catch rasterEx As Exception
                    Dim msg = rasterEx.Message
                    If String.IsNullOrWhiteSpace(msg) OrElse
                       msg.Equals("No error", StringComparison.OrdinalIgnoreCase) OrElse
                       msg.Equals("No error.", StringComparison.OrdinalIgnoreCase) Then
                        msg = "PDF appears to be encrypted or corrupt and could not be processed"
                    End If
                    response.Success = False
                    response.ErrorMessage = msg
                    response.Response = $"Error overlaying PDF: {msg}"
                    Return response
                End Try
            End If

            ' Validate output
            APOverlayValidateOutput(att.TempFilePath, outputPath)

            If File.Exists(outputPath) Then
                att.OutputFiles.Add(outputPath)
                response.Success = True
                Dim resultMsg = $"PDF overlay complete: {textCount} text element(s) and {imageCount} image element(s) placed. " &
                    $"Output: {outputName} ({New FileInfo(outputPath).Length / 1024:F0} KB). The file will be attached to the reply."
                If Not String.IsNullOrWhiteSpace(rasterizeWarning) Then
                    resultMsg &= $" Note: {rasterizeWarning}"
                End If
                response.Response = resultMsg
                ApDashboardLog($"✓ PDF overlay: {outputName} ({textCount} text, {imageCount} image)", "info")
            Else
                response.Success = False
                response.Response = "Failed to create overlaid PDF."
            End If

        Catch ex As OperationCanceledException
            response.Success = False
            response.ErrorMessage = "Operation was cancelled."
            response.Response = response.ErrorMessage
        Catch ex As Exception
            response.Success = False
            response.ErrorMessage = ex.Message
            response.Response = $"Error overlaying PDF: {ex.Message}"
        End Try

        Return response
    End Function

    ' ═══════════════════════════════════════════════════════════════════════════
    '  OVERLAY PDF HELPERS
    ' ═══════════════════════════════════════════════════════════════════════════

    ''' <summary>
    ''' Parses a page specification string into a list of 0-based page indices.
    ''' Supports: "all", "1", "1,3,5", "2-5", "1,3-5,8".
    ''' </summary>
    Private Shared Function ResolvePageIndices(pagesSpec As String, totalPages As Integer) As List(Of Integer)
        Dim result As New List(Of Integer)()
        If String.IsNullOrWhiteSpace(pagesSpec) OrElse pagesSpec = "all" Then
            For i = 0 To totalPages - 1
                result.Add(i)
            Next
            Return result
        End If

        ' Split on commas, then handle each token
        For Each token In pagesSpec.Split(","c)
            Dim trimmed = token.Trim()
            If String.IsNullOrEmpty(trimmed) Then Continue For

            Dim dashIdx = trimmed.IndexOf("-"c)
            If dashIdx > 0 Then
                ' Range: "2-5"
                Dim startStr = trimmed.Substring(0, dashIdx).Trim()
                Dim endStr = trimmed.Substring(dashIdx + 1).Trim()
                Dim startPage As Integer
                Dim endPage As Integer
                If Integer.TryParse(startStr, startPage) AndAlso Integer.TryParse(endStr, endPage) Then
                    startPage = Math.Max(1, startPage)
                    endPage = Math.Min(totalPages, endPage)
                    For i = startPage To endPage
                        If Not result.Contains(i - 1) Then result.Add(i - 1)
                    Next
                End If
            Else
                ' Single page: "3"
                Dim pageNum As Integer
                If Integer.TryParse(trimmed, pageNum) AndAlso pageNum >= 1 AndAlso pageNum <= totalPages Then
                    If Not result.Contains(pageNum - 1) Then result.Add(pageNum - 1)
                End If
            End If
        Next

        Return result
    End Function

    ''' <summary>
    ''' Reads a Double value from a JObject token with a fallback default.
    ''' </summary>
    Private Shared Function GetJDouble(obj As JObject, key As String, defaultVal As Double) As Double
        Dim token = obj(key)
        If token Is Nothing Then Return defaultVal
        Dim result As Double
        If Double.TryParse(token.ToString(), Globalization.NumberStyles.Any,
                          Globalization.CultureInfo.InvariantCulture, result) Then
            Return result
        End If
        Return defaultVal
    End Function

    ' ═══════════════════════════════════════════════════════════════════════════
    '  PDF OVERLAY/WATERMARK HARDENING HELPERS
    ' ═══════════════════════════════════════════════════════════════════════════

    ''' <summary>
    ''' Checks whether a PDF file is encrypted by inspecting PdfSharp's SecurityHandler
    ''' and falling back to a chunked byte-level scan for the /Encrypt marker.
    ''' Mirrors ExhibitStampService.IsPdfEncrypted from the Word add-in.
    ''' </summary>
    Private Shared Function APOverlayIsPdfEncrypted(pdfPath As String) As Boolean
        ' Method 1: Try PdfSharp — check SecurityHandler
        Try
            Using doc As PdfSharp.Pdf.PdfDocument =
                    PdfSharp.Pdf.IO.PdfReader.Open(pdfPath, PdfSharp.Pdf.IO.PdfDocumentOpenMode.InformationOnly)
                If doc.SecurityHandler IsNot Nothing Then
                    Return True
                End If
            End Using
        Catch
            ' PdfSharp couldn't open it at all — likely encrypted with a user password.
            ' Fall through to byte-level scan.
        End Try

        ' Method 2: Byte-level scan for /Encrypt marker (chunked for large files)
        Try
            Const chunkSize As Integer = 65536
            Dim overlap As Integer = 7 ' Length of "/Encrypt" minus 1

            Using fs As New FileStream(pdfPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)
                Dim buffer(chunkSize + overlap - 1) As Byte
                Dim carryOver As Integer = 0

                While True
                    Dim bytesRead As Integer = fs.Read(buffer, carryOver, chunkSize)
                    If bytesRead = 0 Then Exit While

                    Dim totalInBuffer As Integer = carryOver + bytesRead
                    Dim text As String = System.Text.Encoding.ASCII.GetString(buffer, 0, totalInBuffer)
                    If text.IndexOf("/Encrypt", StringComparison.Ordinal) >= 0 Then
                        Return True
                    End If

                    ' Keep the last few bytes for overlap into next chunk
                    If totalInBuffer > overlap Then
                        Array.Copy(buffer, totalInBuffer - overlap, buffer, 0, overlap)
                        carryOver = overlap
                    Else
                        carryOver = totalInBuffer
                    End If
                End While
            End Using

            Return False
        Catch
            Return True ' Can't read → assume encrypted
        End Try
    End Function

    ''' <summary>
    ''' Counts pages in a PDF file using PdfPig (read-only, handles most PDF types).
    ''' Returns -1 if the file cannot be read.
    ''' </summary>
    Private Shared Function APOverlayGetPdfPageCount(pdfPath As String) As Integer
        Try
            Using doc As UglyToad.PdfPig.PdfDocument = UglyToad.PdfPig.PdfDocument.Open(pdfPath)
                Return doc.NumberOfPages
            End Using
        Catch
            Return -1
        End Try
    End Function

    ''' <summary>
    ''' Compares the page count of an original PDF with its output.
    ''' Returns a warning string if they differ, or Nothing if they match.
    ''' </summary>
    Private Shared Function APOverlayVerifyPageCount(originalPath As String, outputPath As String) As String
        Dim origPages = APOverlayGetPdfPageCount(originalPath)
        Dim outPages = APOverlayGetPdfPageCount(outputPath)

        If origPages = -1 OrElse outPages = -1 Then
            Return $"Could not verify page count (original={If(origPages = -1, "unreadable", origPages.ToString())}, output={If(outPages = -1, "unreadable", outPages.ToString())})."
        End If

        If origPages <> outPages Then
            Return $"PAGE COUNT MISMATCH: original has {origPages} page(s) but output has {outPages} page(s)."
        End If

        Return Nothing
    End Function

    ''' <summary>
    ''' Validates that an output PDF file exists, is non-empty, and readable.
    ''' Throws <see cref="InvalidOperationException"/> on failure.
    ''' </summary>
    Private Shared Sub APOverlayValidateOutput(inputPath As String, outputPath As String)
        If Not File.Exists(outputPath) Then
            Throw New InvalidOperationException(
                "Output file was not created — the source PDF may be encrypted or corrupt.")
        End If

        Dim outputSize As Long = New FileInfo(outputPath).Length
        If outputSize = 0 Then
            Try : File.Delete(outputPath) : Catch : End Try
            Throw New InvalidOperationException(
                "Output file is empty — the source PDF may be encrypted or corrupt.")
        End If

        Dim pageCount = APOverlayGetPdfPageCount(outputPath)
        If pageCount = 0 Then
            Try : File.Delete(outputPath) : Catch : End Try
            Throw New InvalidOperationException(
                "Output PDF contains no pages — the source PDF may be encrypted or corrupt.")
        End If
    End Sub

    ''' <summary>
    ''' Draws overlay elements (text and image) onto PdfSharp document pages.
    ''' Shared by both the direct overlay path and the rasterize fallback.
    ''' </summary>
    Private Sub APOverlayDrawElements(
            doc As PdfSharp.Pdf.PdfDocument,
            totalPages As Integer,
            elementsArray As JArray,
            imageCache As Dictionary(Of String, String),
            context As ToolExecutionContext,
            ByRef textCount As Integer,
            ByRef imageCount As Integer)

        For Each elemObj As JObject In elementsArray
            Dim elemType = If(elemObj.Value(Of String)("type"), "text").ToLowerInvariant()
            Dim pagesSpec = If(elemObj.Value(Of String)("pages"), "all").Trim().ToLowerInvariant()
            Dim x As Double = GetJDouble(elemObj, "x", 0)
            Dim y As Double = GetJDouble(elemObj, "y", 0)
            Dim rotation As Double = GetJDouble(elemObj, "rotation", 0)
            Dim opacity As Double = GetJDouble(elemObj, "opacity", 1.0)

            ' Resolve target page indices (0-based)
            Dim pageIndices = ResolvePageIndices(pagesSpec, totalPages)
            If pageIndices.Count = 0 Then Continue For

            For Each pageIdx In pageIndices
                If pageIdx < 0 OrElse pageIdx >= totalPages Then Continue For
                Dim page = doc.Pages(pageIdx)

                Using gfx = PdfSharp.Drawing.XGraphics.FromPdfPage(page, PdfSharp.Drawing.XGraphicsPdfPageOptions.Append)
                    If elemType = "text" Then
                        ' ── TEXT ELEMENT ──
                        Dim text = If(elemObj.Value(Of String)("text"), "")
                        If String.IsNullOrEmpty(text) Then Continue For

                        ' Handle \n escape sequences for multi-line text
                        text = text.Replace("\\n", vbLf).Replace("\n", vbLf)

                        Dim fontFamily = If(elemObj.Value(Of String)("font_family"), "Arial")
                        Dim fontSize As Double = GetJDouble(elemObj, "font_size", 12)
                        Dim isBold = GetJBool(elemObj, "bold")
                        Dim isItalic = GetJBool(elemObj, "italic")
                        Dim hAlign = If(elemObj.Value(Of String)("h_align"), "left").ToLowerInvariant()
                        Dim maxWidth As Double = GetJDouble(elemObj, "max_width", 0)
                        Dim fontColorHex = If(elemObj.Value(Of String)("font_color"), "#000000")

                        ' Build font style
                        Dim fontStyle As PdfSharp.Drawing.XFontStyleEx = PdfSharp.Drawing.XFontStyleEx.Regular
                        If isBold AndAlso isItalic Then
                            fontStyle = PdfSharp.Drawing.XFontStyleEx.BoldItalic
                        ElseIf isBold Then
                            fontStyle = PdfSharp.Drawing.XFontStyleEx.Bold
                        ElseIf isItalic Then
                            fontStyle = PdfSharp.Drawing.XFontStyleEx.Italic
                        End If

                        Dim font = New PdfSharp.Drawing.XFont(fontFamily, fontSize, fontStyle)

                        ' Parse color
                        Dim brush As PdfSharp.Drawing.XBrush = PdfSharp.Drawing.XBrushes.Black
                        Try
                            Dim colorHex = fontColorHex.TrimStart("#"c)
                            If colorHex.Length = 6 Then
                                Dim r = System.Convert.ToInt32(colorHex.Substring(0, 2), 16)
                                Dim g = System.Convert.ToInt32(colorHex.Substring(2, 2), 16)
                                Dim b = System.Convert.ToInt32(colorHex.Substring(4, 2), 16)
                                Dim alphaInt = CInt(Math.Round(Math.Max(0, Math.Min(1, opacity)) * 255))
                                brush = New PdfSharp.Drawing.XSolidBrush(
                                    PdfSharp.Drawing.XColor.FromArgb(alphaInt, r, g, b))
                            End If
                        Catch
                        End Try

                        ' Determine string format for alignment
                        Dim xFormat As New PdfSharp.Drawing.XStringFormat()
                        xFormat.LineAlignment = PdfSharp.Drawing.XLineAlignment.Near
                        Select Case hAlign
                            Case "center" : xFormat.Alignment = PdfSharp.Drawing.XStringAlignment.Center
                            Case "right" : xFormat.Alignment = PdfSharp.Drawing.XStringAlignment.Far
                            Case Else : xFormat.Alignment = PdfSharp.Drawing.XStringAlignment.Near
                        End Select

                        ' Apply rotation if specified
                        Dim state As PdfSharp.Drawing.XGraphicsState = Nothing
                        If rotation <> 0 Then
                            state = gfx.Save()
                            gfx.TranslateTransform(x, y)
                            gfx.RotateTransform(rotation)
                            gfx.TranslateTransform(-x, -y)
                        End If

                        ' Handle multi-line text
                        Dim lines = text.Split({vbLf}, StringSplitOptions.None)
                        Dim lineHeight = fontSize * 1.25
                        Dim currentY = y

                        For Each line In lines
                            If maxWidth > 0 Then
                                Dim rect As New PdfSharp.Drawing.XRect(x, currentY, maxWidth, lineHeight)
                                gfx.DrawString(line, font, brush, rect, xFormat)
                            Else
                                Dim drawPoint As New PdfSharp.Drawing.XPoint(x, currentY)
                                gfx.DrawString(line, font, brush, drawPoint, xFormat)
                            End If
                            currentY += lineHeight
                        Next

                        If state IsNot Nothing Then gfx.Restore(state)
                        textCount += 1

                    ElseIf elemType = "image" Then
                        ' ── IMAGE ELEMENT ──
                        Dim imgName = elemObj.Value(Of String)("image_attachment_name")
                        If String.IsNullOrWhiteSpace(imgName) Then Continue For

                        Dim imgPath As String = Nothing
                        If Not imageCache.TryGetValue(imgName, imgPath) OrElse
                           String.IsNullOrEmpty(imgPath) OrElse Not File.Exists(imgPath) Then
                            context.Log($"Image attachment not found: {imgName}")
                            Continue For
                        End If

                        Dim imgWidth As Double = GetJDouble(elemObj, "width", 0)
                        Dim imgHeight As Double = GetJDouble(elemObj, "height", 0)

                        ' Load image via stream to support all formats
                        Using imgStream As New FileStream(imgPath, FileMode.Open, FileAccess.Read, FileShare.Read)
                            Using xImg = PdfSharp.Drawing.XImage.FromStream(imgStream)
                                ' Default to native size if not specified
                                If imgWidth <= 0 AndAlso imgHeight <= 0 Then
                                    imgWidth = xImg.PointWidth
                                    imgHeight = xImg.PointHeight
                                ElseIf imgWidth > 0 AndAlso imgHeight <= 0 Then
                                    ' Scale proportionally
                                    imgHeight = xImg.PointHeight * (imgWidth / xImg.PointWidth)
                                ElseIf imgHeight > 0 AndAlso imgWidth <= 0 Then
                                    imgWidth = xImg.PointWidth * (imgHeight / xImg.PointHeight)
                                End If

                                ' Apply rotation if specified
                                Dim state As PdfSharp.Drawing.XGraphicsState = Nothing
                                If rotation <> 0 Then
                                    state = gfx.Save()
                                    Dim cx = x + imgWidth / 2
                                    Dim cy = y + imgHeight / 2
                                    gfx.TranslateTransform(cx, cy)
                                    gfx.RotateTransform(rotation)
                                    gfx.TranslateTransform(-cx, -cy)
                                End If

                                gfx.DrawImage(xImg, x, y, imgWidth, imgHeight)

                                If state IsNot Nothing Then gfx.Restore(state)
                                imageCount += 1
                            End Using
                        End Using
                    End If
                End Using
            Next
        Next
    End Sub

    ''' <summary>
    ''' Draw the watermark on each complete Windows-rendered page.
    ''' </summary>
    Private Shared Sub APOverlayViaRasterize(
            inputPath As String,
            outputPath As String,
            drawCallback As Action(Of PdfSharp.Drawing.XGraphics, Double, Double, Integer))

        EnsureApPdfSharpFontResolver()
        Dim pages As System.Int32
        Using document = RenderWindowsPdfDocument(inputPath, 200, System.Threading.CancellationToken.None, pages)
            For index As System.Int32 = 0 To pages - 1
                Dim page = document.Pages(index)
                Using gfx = PdfSharp.Drawing.XGraphics.FromPdfPage(page, PdfSharp.Drawing.XGraphicsPdfPageOptions.Append)
                    drawCallback(gfx, page.Width.Point, page.Height.Point, index)
                End Using
            Next
            SaveRenderedPdf(document, outputPath)
        End Using
    End Sub

    Private Sub APOverlayViaRasterizeWithElements(
            inputPath As String,
            outputPath As String,
            elementsArray As JArray,
            imageCache As Dictionary(Of String, String),
            context As ToolExecutionContext,
            ByRef textCount As Integer,
            ByRef imageCount As Integer)

        EnsureApPdfSharpFontResolver()

        Dim pages As System.Int32
        Using document = RenderWindowsPdfDocument(inputPath, 200, System.Threading.CancellationToken.None, pages)
            APOverlayDrawElements(document, pages, elementsArray, imageCache, context, textCount, imageCount)
            SaveRenderedPdf(document, outputPath)
        End Using
    End Sub

End Class
