' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: FileTools.vb
' Purpose: Built-in shared tools for binary-safe file/directory operations across
'          the PathPolicy-governed roots (workspace, staging/temp, Desktop
'          fallback, and skill scripts/references). Complements TextTools, which
'          is UTF-8 text only.
'
'            inspect_inputs  — read bounded input metadata without executing code.
'            create_zip      — publish and verify a selected set of files.
'            file_copy       — copy a file or directory.
'            file_move       — move a file or directory.
'            file_rename     — rename a file or directory in place.
'            file_delete     — delete a file or directory (Recycle Bin by default).
'            file_make_dir   — create a directory.
'            file_remove_dir — remove a directory (Recycle Bin by default).
'
' Architecture:
'  - Every path is resolved through PathPolicy.Resolve(...); the policy enforces
'    workspace Read/Write permissions and skill-author write gating.
'  - Destructive verbs additionally honor the user-configured workspace
'    MoveCopyRename/Delete flags for targets under the workspace root.
'  - Binary-safe: uses File.Copy / File.Move (no encoding assumptions).
' =============================================================================

Option Strict On
Option Explicit On

Imports System.IO
Imports Microsoft.VisualBasic.FileIO
Imports Newtonsoft.Json
Imports SharedLibrary.SharedLibrary

Namespace Agents

    Public NotInheritable Class FileTools

        Private Sub New()
        End Sub

        Public Const ToolArchive As System.String = "create_zip"
        Public Const ToolInspect As System.String = "inspect_inputs"
        Public Const ToolCopy As String = "file_copy"
        Public Const ToolList As String = "file_list"
        Public Const ToolMove As String = "file_move"
        Public Const ToolRename As String = "file_rename"
        Public Const ToolDelete As String = "file_delete"
        Public Const ToolMakeDir As String = "file_make_dir"
        Public Const ToolRemoveDir As String = "file_remove_dir"

        Public Shared Function IsFileTool(name As String) As Boolean
            If String.IsNullOrWhiteSpace(name) Then Return False
            Select Case name
                Case ToolArchive, ToolInspect, ToolCopy, ToolList, ToolMove, ToolRename, ToolDelete, ToolMakeDir, ToolRemoveDir
                    Return True
                Case Else
                    Return False
            End Select
        End Function

        Public Shared Function BuildAll() As List(Of ModelConfig)
            Dim tools As New List(Of ModelConfig) From {
                BuildArchive(), BuildInspection(), BuildCopy(), BuildList(), BuildMove(), BuildRename(), BuildDelete(), BuildMakeDir(), BuildRemoveDir()
            }

            For Each tool As ModelConfig In tools
                If tool Is Nothing Then Continue For
                Select Case tool.ToolName
                    Case ToolCopy, ToolMove, ToolRename
                        ArtifactDelivery.EnableOptionalSingleFileArtifactProtocol(tool)
                End Select
            Next

            Return tools
        End Function

        ' --------------------------------------------------------------- dispatch

        Public Shared Function Execute(toolName As String, arguments As IDictionary(Of String, Object)) As String
            Return Execute(toolName, arguments, Nothing)
        End Function

        Public Shared Function Execute(toolName As String, arguments As IDictionary(Of String, Object),
                                       runState As Global.SharedLibrary.Agents.ToolCallSequencing.ToolingRunState) As String
            Return Execute(toolName, arguments, runState, System.Threading.CancellationToken.None)
        End Function

        Friend Shared Function Execute(toolName As System.String, arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object),
            runState As ToolCallSequencing.ToolingRunState, cancellation As System.Threading.CancellationToken) As System.String
            Try
                Select Case toolName
                    Case ToolArchive : Return ExecuteArchive(arguments, runState, cancellation)
                    Case ToolInspect : Return ExecuteInspection(arguments, runState)
                    Case ToolCopy : Return ExecuteCopy(arguments)
                    Case ToolList : Return ExecuteList(arguments)
                    Case ToolMove : Return ExecuteMove(arguments)
                    Case ToolRename : Return ExecuteRename(arguments)
                    Case ToolDelete : Return ExecuteDelete(arguments, runState)
                    Case ToolMakeDir : Return ExecuteMakeDir(arguments)
                    Case ToolRemoveDir : Return ExecuteRemoveDir(arguments)
                    Case Else : Return Err_("unknown_file_tool", "Unknown tool: " & toolName)
                End Select
            Catch uae As System.UnauthorizedAccessException
                Return Err_("access_denied", uae.Message)
            Catch ex As System.OperationCanceledException When cancellation.IsCancellationRequested AndAlso toolName = ToolArchive
                Throw
            Catch ex As System.Exception
                Return Err_("file_tool_failed", ex.Message)
            End Try
        End Function

        Private Shared Function PrepareSingleFileArtifact(args As IDictionary(Of String, Object),
                                                         sourcePath As String,
                                                         ByRef metadata As OptionalToolArtifactMetadata) As String
            Dim failureCode As String = ""
            Dim failureMessage As String = ""
            If Not ArtifactDelivery.TryPrepareOptionalToolArtifactMetadata(args, ArtifactStorageKind.Unknown, metadata, failureCode, failureMessage) Then
                Return Err_(failureCode, failureMessage)
            End If

            If metadata IsNot Nothing AndAlso Directory.Exists(sourcePath) Then
                Return Err_("explicit_artifact_requires_single_file", "Explicit artifact metadata is supported only when this operation produces exactly one file, not a directory tree.")
            End If

            Return Nothing
        End Function

        ' --------------------------------------------------------------- operations

        ' Both hosts use the same staging aliases and current workspace permissions.
        ' Do not search directories, guess a missing attachment, or follow filesystem links.
        Friend Shared Function ResolveSelectedFile(requested As System.String,
            Optional state As ToolCallSequencing.ToolingRunState = Nothing) As System.String
            If System.String.IsNullOrWhiteSpace(requested) Then Throw New System.ArgumentException("Select a specific input file.")
            Dim staged As System.String = Nothing
            Dim resolved As System.String
            If PathPolicy.TryResolveSelectedAttachment(requested, staged) Then
                resolved = PathPolicy.Resolve(staged, PathAccess.Read)
                Dim workspace = PathPolicy.WorkspaceRoot
                If Not System.String.IsNullOrWhiteSpace(workspace) Then
                    Dim alternative = System.IO.Path.Combine(workspace, requested)
                    If Not System.String.Equals(workspace, PathPolicy.SessionStagingRoot, System.StringComparison.OrdinalIgnoreCase) AndAlso
                       System.IO.File.Exists(alternative) Then Throw New System.IO.IOException("The name matches an attachment and a workspace file. Supply the full authorized path.")
                End If
            Else
                resolved = PathPolicy.Resolve(requested, PathAccess.Read)
            End If
            Dim registered As System.Boolean = False
            If state IsNot Nothing AndAlso state.RegisteredDeliverableArtifacts IsNot Nothing Then
                For Each item In state.RegisteredDeliverableArtifacts
                    If item IsNot Nothing AndAlso System.String.Equals(item.SessionPath, resolved, System.StringComparison.OrdinalIgnoreCase) Then
                        registered = True
                        Exit For
                    End If
                Next
            End If
            If Not registered AndAlso Not IsUnderWorkspace(resolved) AndAlso Not IsSessionFile(resolved) Then
                Throw New System.UnauthorizedAccessException("Select a current attachment, workspace file or registered output.")
            End If
            CheckLocalPath(resolved, True)
            Return resolved
        End Function

        Private Shared Function IsSessionFile(full As System.String) As System.Boolean
            Dim staging = PathPolicy.SessionStagingRoot
            Return Not System.String.IsNullOrWhiteSpace(staging) AndAlso
                full.StartsWith(System.IO.Path.GetFullPath(staging).TrimEnd("\"c, "/"c) & System.IO.Path.DirectorySeparatorChar,
                    System.StringComparison.OrdinalIgnoreCase)
        End Function

        Private Shared Sub CheckLocalPath(full As System.String, existing As System.Boolean)
            Dim prefix = System.IO.Path.GetPathRoot(full)
            If System.String.IsNullOrEmpty(prefix) OrElse prefix.StartsWith("\", System.StringComparison.Ordinal) OrElse
               full.IndexOf(":"c, prefix.Length) >= 0 Then Throw New System.UnauthorizedAccessException("Select a local file without alternate streams.")
            If existing AndAlso Not System.IO.File.Exists(full) Then Throw New System.IO.FileNotFoundException("A selected file is missing or is a directory.")
            Dim cursor = If(existing, full, System.IO.Path.GetDirectoryName(full))
            While Not System.String.IsNullOrEmpty(cursor)
                If (System.IO.File.GetAttributes(cursor) And System.IO.FileAttributes.ReparsePoint) <> 0 Then
                    Throw New System.UnauthorizedAccessException("Select a direct local path without links or junctions.")
                End If
                cursor = System.IO.Path.GetDirectoryName(cursor)
            End While
        End Sub

        Friend Shared Function InspectInput(full As System.String) As Newtonsoft.Json.Linq.JObject
            Dim info As New System.IO.FileInfo(full)
            Dim data As New Newtonsoft.Json.Linq.JObject From {
                {"extension", info.Extension.ToLowerInvariant()}, {"bytes", info.Length}}
            If info.Length > 32L * 1024L * 1024L Then
                data("detail") = "metadata_only_size_limit"
            ElseIf System.String.Equals(info.Extension, ".pdf", System.StringComparison.OrdinalIgnoreCase) Then
                Try
                    Using pdf = UglyToad.PdfPig.PdfDocument.Open(full)
                        data("pages") = pdf.NumberOfPages
                        If pdf.NumberOfPages > 0 Then
                            Dim first = pdf.GetPage(1)
                            data("first_page_letters") = first.Letters.Count
                            data("first_page_width") = System.Convert.ToDouble(first.Width)
                            data("first_page_height") = System.Convert.ToDouble(first.Height)
                        End If
                    End Using
                Catch ex As System.Exception
                    System.Diagnostics.Trace.TraceWarning("PDF metadata unavailable. " & ex.GetType().FullName)
                    data("detail") = "pdf_metadata_unavailable"
                End Try
            End If
            Return data
        End Function

        Private Shared Function ExecuteInspection(args As System.Collections.Generic.IDictionary(Of System.String, System.Object),
            state As ToolCallSequencing.ToolingRunState) As System.String
            If args Is Nothing OrElse args.Count <> 1 OrElse Not args.ContainsKey("input_files") OrElse args("input_files") Is Nothing Then
                Return Err_("invalid_inspection", "Supply only input_files. This check accepts no code, output or repair arguments.")
            End If
            Dim names = TryCast(Newtonsoft.Json.Linq.JToken.FromObject(args("input_files")), Newtonsoft.Json.Linq.JArray)
            If names Is Nothing OrElse names.Count = 0 OrElse names.Count > 8 Then Return Err_("invalid_inspection", "Select one to eight inputs.")
            Dim items As New Newtonsoft.Json.Linq.JArray()
            For Each name In names
                If name.Type <> Newtonsoft.Json.Linq.JTokenType.String Then Return Err_("invalid_inspection", "Use one filename per input.")
                Dim data = InspectInput(ResolveSelectedFile(name.ToString(), state))
                data("input_index") = items.Count
                items.Add(data)
            Next
            Return Newtonsoft.Json.JsonConvert.SerializeObject(New With {.inspection = items, .metadata_only = True})
        End Function

        Public Shared Function BuildInspection() As ModelConfig
            Return New ModelConfig With {
                .ToolName = ToolInspect, .Tool = True, .ToolPriority = 914, .ToolErrorHandling = "skip",
                .ModelDescription = "Inspect input metadata",
                .ToolDefinition = "{""name"":""inspect_inputs"",""description"":""Read file sizes and limited PDF metadata without executing code or producing outputs."",""parameters"":{""type"":""object"",""properties"":{""input_files"":{""type"":""array"",""minItems"":1,""maxItems"":8,""items"":{""type"":""string""}}},""required"":[""input_files""],""additionalProperties"":false}}",
                .ToolInstructionsPrompt = "Inspect exact current inputs using input_files only. Results follow input order. Metadata cannot prove a full source read or satisfy a missing output. Preserve the original output contract on the real repair."}
        End Function

        Private Const MaxZipEntries As System.Int32 = 100
        Private Const MaxZipBytes As System.Int64 = 100L * 1024L * 1024L
        Private Shared ReadOnly ArchiveTypes As New System.Collections.Generic.HashSet(Of System.String)(
            New System.String() {".docx", ".xlsx", ".pptx", ".pdf", ".txt", ".csv", ".tsv", ".md",
                ".rtf", ".odt", ".ods", ".odp", ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".tif", ".tiff",
                ".json", ".xml", ".html", ".htm", ".css"}, System.StringComparer.OrdinalIgnoreCase)

        Private NotInheritable Class ArchiveMember
            Friend Name As System.String
            Friend Source As System.String
            Friend Digest As System.String
            Friend SourceStream As System.IO.FileStream
        End Class

        Private Shared Function SafeArchiveName(value As System.String, allowFolders As System.Boolean) As System.String
            If System.String.IsNullOrWhiteSpace(value) OrElse value.Length > 220 Then Throw New System.ArgumentException("Choose a shorter, nonempty archive name.")
            Dim name = value.Replace("\"c, "/"c).Normalize(System.Text.NormalizationForm.FormC)
            If Not allowFolders AndAlso name.Contains("/") Then Throw New System.ArgumentException("Use a filename without a directory for output_filename.")
            For Each part As System.String In name.Split("/"c)
                If part.Length = 0 OrElse part <> part.Trim() OrElse part.EndsWith(".", System.StringComparison.Ordinal) OrElse
                   part.IndexOfAny(System.IO.Path.GetInvalidFileNameChars()) >= 0 OrElse
                   System.Text.RegularExpressions.Regex.IsMatch(part, "[\p{Cc}\p{Cf}:*?""<>|]") OrElse
                   System.Text.RegularExpressions.Regex.IsMatch(part, "\A(?:CON|PRN|AUX|NUL|CONIN\$|CONOUT\$|(?:COM|LPT)[0-9¹²³]) *(?:\.|\z)",
                       System.Text.RegularExpressions.RegexOptions.IgnoreCase Or System.Text.RegularExpressions.RegexOptions.CultureInvariant) Then
                    Throw New System.ArgumentException("Use relative names without traversal, device names, reserved characters or empty segments.")
                End If
            Next
            Return name
        End Function

        Private Shared Function UniqueArchiveName(requested As System.String,
            names As System.Collections.Generic.HashSet(Of System.String)) As System.String
            Dim candidate = requested
            Dim extension = System.IO.Path.GetExtension(requested)
            Dim suffix As System.Int32 = 1
            While names.Contains(candidate)
                suffix += 1
                candidate = SafeArchiveName(requested.Substring(0, requested.Length - extension.Length) &
                    " (" & suffix.ToString(System.Globalization.CultureInfo.InvariantCulture) & ")" & extension, True)
            End While
            For Each other In names
                If other.StartsWith(candidate & "/", System.StringComparison.OrdinalIgnoreCase) OrElse
                   candidate.StartsWith(other & "/", System.StringComparison.OrdinalIgnoreCase) Then
                    Throw New System.ArgumentException("An archive file cannot also serve as a folder.")
                End If
            Next
            names.Add(candidate)
            Return candidate
        End Function

        Private Shared Function ByteDigest(stream As System.IO.Stream) As System.String
            Using hash As System.Security.Cryptography.SHA256 = System.Security.Cryptography.SHA256.Create()
                Return System.BitConverter.ToString(hash.ComputeHash(stream)).Replace("-", System.String.Empty)
            End Using
        End Function

        Private Shared Sub CheckArchiveRevision(member As ArchiveMember, selectedId As System.String,
            state As ToolCallSequencing.ToolingRunState)
            Dim seen As System.Boolean = False
            Dim current As System.Boolean = False
            For Each item In state.RegisteredDeliverableArtifacts
                If item Is Nothing OrElse Not System.String.Equals(item.SessionPath, member.Source, System.StringComparison.OrdinalIgnoreCase) Then Continue For
                seen = True
                If item.LifecycleState = ArtifactLifecycleState.Superseded Then Continue For
                If selectedId.Length > 0 AndAlso Not System.String.Equals(item.ArtifactId, selectedId, System.StringComparison.Ordinal) Then Continue For
                Dim expected = If(item.VerifiedContentSha256, "")
                If expected = "" Then expected = If(item.OriginalLegacyHash, "")
                If (item.LifecycleState = ArtifactLifecycleState.Final AndAlso expected = "") OrElse
                   (expected <> "" AndAlso Not System.String.Equals(expected, member.Digest, System.StringComparison.OrdinalIgnoreCase)) Then
                    Throw New System.IO.InvalidDataException("A selected file no longer matches its registered revision.")
                End If
                current = True
            Next
            If (seen OrElse selectedId.Length > 0) AndAlso Not current Then
                Throw New System.IO.InvalidDataException("Choose a current file and matching artifact_id. Superseded revisions cannot enter an archive.")
            End If
        End Sub

        Private Shared Sub WriteAndVerifyArchive(stream As System.IO.FileStream,
            members As System.Collections.Generic.List(Of ArchiveMember), limit As System.Int64,
            cancellation As System.Threading.CancellationToken)
            Using archive As New System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Create, True, System.Text.Encoding.UTF8)
                For Each member In members
                    cancellation.ThrowIfCancellationRequested()
                    Using output = archive.CreateEntry(member.Name, System.IO.Compression.CompressionLevel.Optimal).Open()
                        member.SourceStream.CopyTo(output)
                    End Using
                Next
            End Using
            stream.Flush()
            If stream.Length > limit Then Throw New System.IO.InvalidDataException("The ZIP exceeds the active size limit. Select fewer files.")
            stream.Position = 0
            Using check As New System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Read, True, System.Text.Encoding.UTF8)
                If check.Entries.Count <> members.Count Then Throw New System.IO.InvalidDataException("Archive count mismatch.")
                For i As System.Int32 = 0 To members.Count - 1
                    cancellation.ThrowIfCancellationRequested()
                    Dim entry = check.Entries(i)
                    If Not System.String.Equals(entry.FullName, members(i).Name, System.StringComparison.Ordinal) OrElse
                       entry.Length <> members(i).SourceStream.Length Then Throw New System.IO.InvalidDataException("Archive entry mismatch.")
                    Using content = entry.Open()
                        If Not System.String.Equals(ByteDigest(content), members(i).Digest, System.StringComparison.Ordinal) Then
                            Throw New System.IO.InvalidDataException("Archive content mismatch.")
                        End If
                    End Using
                Next
            End Using
        End Sub

        Private Shared Function ExecuteArchive(args As System.Collections.Generic.IDictionary(Of System.String, System.Object),
            state As ToolCallSequencing.ToolingRunState, cancellation As System.Threading.CancellationToken) As System.String
            If state Is Nothing OrElse state.RegisteredDeliverableArtifacts Is Nothing Then Return Err_("zip_registry_missing", "The host needs an active output registry.")
            If args Is Nothing OrElse Not args.ContainsKey("files") OrElse args("files") Is Nothing Then Return Err_("zip_inputs_missing", "List the exact source files.")
            For Each key As System.String In args.Keys
                Select Case key
                    Case "files", "output_filename", "archive_only", "repair_of_failure", "artifact_id", "logical_deliverable_id",
                         "output_slot_id", "supersedes_artifact_id", "artifact_state", "artifact_delivery_intent", "storage_kind", "expected_artifacts"
                        Continue For
                    Case Else
                        Return Err_("zip_option", "Unsupported ZIP option. Encryption and recursive selection are unavailable.")
                End Select
            Next
            Dim selected = TryCast(Newtonsoft.Json.Linq.JToken.FromObject(args("files")), Newtonsoft.Json.Linq.JArray)
            If selected Is Nothing OrElse selected.Count < 1 OrElse selected.Count > MaxZipEntries Then Return Err_("zip_input_count", "Select 1 to 100 files.")
            Dim leaf = SafeArchiveName(GetStr(args, "output_filename"), False)
            If Not System.String.Equals(System.IO.Path.GetExtension(leaf), ".zip", System.StringComparison.OrdinalIgnoreCase) OrElse
               System.String.IsNullOrWhiteSpace(System.IO.Path.GetFileNameWithoutExtension(leaf)) Then Return Err_("zip_filename", "Use a filename ending in .zip.")
            Dim folder = PathPolicy.SessionStagingRoot
            If System.String.IsNullOrWhiteSpace(folder) Then folder = PathPolicy.GetDefaultWritableRoot()
            Dim destination = PathPolicy.Resolve(System.IO.Path.Combine(folder, leaf), PathAccess.Write)
            CheckLocalPath(destination, False)
            RequireWorkspaceMoveCopyRename(destination)
            If System.IO.File.Exists(destination) OrElse System.IO.Directory.Exists(destination) Then Return Err_("zip_exists", "Choose a new name. The destination already exists.")
            Dim metadata As OptionalToolArtifactMetadata = Nothing
            Dim problem = PrepareSingleFileArtifact(args, destination, metadata)
            If problem IsNot Nothing Then Return problem
            If metadata Is Nothing OrElse Not metadata.ProducesUserDeliverable Then
                Return Err_("zip_final_required", "Use a final ZIP output with the expected slot and complete expected_artifacts. For ZIP-only delivery, give each generated member a separate name, artifact_state intermediate and artifact_delivery_intent none.")
            End If
            Dim slot = state.GetExpectedDeliverableSlot(metadata.LogicalDeliverableId, metadata.OutputSlotId)
            If slot IsNot Nothing AndAlso Not System.String.IsNullOrWhiteSpace(slot.RequiredFileExtension) AndAlso
               Not System.String.Equals(slot.RequiredFileExtension, ".zip", System.StringComparison.OrdinalIgnoreCase) Then
                Return Err_("zip_format_conflict", "The selected output slot requires a different file format.")
            End If
            Dim archiveOnly As System.Boolean = True
            If args.ContainsKey("archive_only") Then
                If Not System.Boolean.TryParse(GetStr(args, "archive_only"), archiveOnly) Then Return Err_("zip_delivery_mode", "Use true or false for archive_only.")
            End If
            If archiveOnly Then
                Dim expected = TryCast(Newtonsoft.Json.Linq.JToken.FromObject(args("expected_artifacts")), Newtonsoft.Json.Linq.JArray)
                If expected Is Nothing OrElse expected.Count <> 1 OrElse (state.HasExpectedDeliverableContract AndAlso
                    (slot Is Nothing OrElse state.ExpectedDeliverableSlots.Count <> 1)) Then
                    Return Err_("zip_output_conflict", "ZIP-only delivery requires exactly one expected ZIP output. Preserve separately requested files.")
                End If
                For Each prior In state.RegisteredDeliverableArtifacts
                    If prior IsNot Nothing AndAlso prior.IsFinalDeliverable AndAlso prior.LifecycleState = ArtifactLifecycleState.Final AndAlso
                       (prior.LogicalDeliverableId <> metadata.LogicalDeliverableId OrElse prior.OutputSlotId <> metadata.OutputSlotId OrElse
                        Not System.String.Equals(System.IO.Path.GetExtension(prior.SessionPath), ".zip", System.StringComparison.OrdinalIgnoreCase)) Then
                        Return Err_("zip_output_conflict", "An earlier final requires separate delivery. Do not silently replace it.")
                    End If
                Next
            End If
            Dim members As New System.Collections.Generic.List(Of ArchiveMember)()
            Dim names As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            Dim sources As New System.Collections.Generic.Dictionary(Of System.String, System.String)(System.StringComparer.OrdinalIgnoreCase)
            Dim manifest As New Newtonsoft.Json.Linq.JArray()
            Dim temporary = System.IO.Path.Combine(folder, System.IO.Path.GetRandomFileName())
            Dim ownsTemporary As System.Boolean = False
            Dim total As System.Int64 = 0
            Try
                For Each token In selected
                    cancellation.ThrowIfCancellationRequested()
                    Dim item = TryCast(token, Newtonsoft.Json.Linq.JObject)
                    If item Is Nothing OrElse item("path") Is Nothing OrElse item("path").Type <> Newtonsoft.Json.Linq.JTokenType.String Then Return Err_("zip_source_missing", "Each member requires a path.")
                    For Each field In item.Properties()
                        If (field.Name <> "path" AndAlso field.Name <> "entry_name" AndAlso field.Name <> "artifact_id") OrElse
                           field.Value.Type <> Newtonsoft.Json.Linq.JTokenType.String Then Return Err_("zip_source_invalid", "Use path and optional entry_name or artifact_id strings only.")
                    Next
                    Dim requested = item("path").ToString()
                    Dim member As New ArchiveMember With {.Source = ResolveSelectedFile(requested, state)}
                    If sources.ContainsKey(member.Source) Then Return Err_("zip_duplicate_source", "Select each file only once.")
                    Dim extension = System.IO.Path.GetExtension(member.Source)
                    Dim entryName = SafeArchiveName(If(item.Value(Of System.String)("entry_name"), System.IO.Path.GetFileName(requested)), True)
                    If Not ArchiveTypes.Contains(extension) OrElse Not System.String.Equals(extension, System.IO.Path.GetExtension(entryName), System.StringComparison.OrdinalIgnoreCase) Then
                        Return Err_("zip_type", "Select supported document, image or text files and keep the source extension. Programs, scripts and nested archives are unavailable.")
                    End If
                    member.Name = UniqueArchiveName(entryName, names)
                    members.Add(member)
                    member.SourceStream = New System.IO.FileStream(member.Source, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.Read)
                    If member.SourceStream.Length > MaxZipBytes - total Then Return Err_("zip_size", "Select at most 100 MiB of input data.")
                    total += member.SourceStream.Length
                    member.Digest = ByteDigest(member.SourceStream)
                    member.SourceStream.Position = 0
                    CheckArchiveRevision(member, If(item.Value(Of System.String)("artifact_id"), ""), state)
                    sources.Add(member.Source, member.Digest)
                    manifest.Add(New Newtonsoft.Json.Linq.JObject From {{"entry_name", member.Name}, {"bytes", member.SourceStream.Length}})
                Next
                Dim archiveHash As System.String
                Using stream As New System.IO.FileStream(temporary, System.IO.FileMode.CreateNew, System.IO.FileAccess.ReadWrite, System.IO.FileShare.None)
                    ownsTemporary = True
                    WriteAndVerifyArchive(stream, members, PathPolicy.CurrentPackageLimit(MaxZipBytes), cancellation)
                    stream.Position = 0
                    archiveHash = ByteDigest(stream)
                End Using
                Dim result = Newtonsoft.Json.JsonConvert.SerializeObject(New With {
                    .path = destination, .entries = manifest, .entry_count = members.Count, .archive_only = archiveOnly, .verified = True,
                    .produces_user_deliverable = True, .produces_intermediate_data = False,
                    .artifacts = New Newtonsoft.Json.Linq.JArray(metadata.BuildArtifact(destination))})
                If Not ArtifactDelivery.ResponseDeclaresExplicitArtifacts(result) Then Return Err_("zip_registration", "Unable to declare the verified archive.")
                cancellation.ThrowIfCancellationRequested()
                System.IO.File.Move(temporary, destination)
                ownsTemporary = False
                state.PendingPackage = New ToolCallSequencing.PackageEvidence With {
                    .Path = destination, .ArtifactId = metadata.ArtifactId, .Digest = archiveHash, .Sources = sources}
                Return result
            Finally
                For Each member In members
                    If member.SourceStream IsNot Nothing Then member.SourceStream.Dispose()
                Next
                If ownsTemporary Then
                    Try
                        System.IO.File.Delete(temporary)
                    Catch cleanup As System.Exception
                        System.Diagnostics.Trace.TraceWarning("ZIP cleanup failed. " & cleanup.GetType().FullName)
                    End Try
                End If
            End Try
        End Function

        Public Shared Function BuildArchive() As ModelConfig
            Dim tool As New ModelConfig With {
                .ToolName = ToolArchive, .Tool = True, .ToolPriority = 914, .ToolErrorHandling = "skip",
                .ModelDescription = "Create verified ZIP archive",
                .ToolDefinition = "{""name"":""create_zip"",""description"":""Package 1-100 selected attachment, workspace or output files into one verified ZIP. Up to 100 MiB of inputs. No directories, nested archives, scripts or encryption."",""parameters"":{""type"":""object"",""properties"":{" &
                    """files"":{""type"":""array"",""minItems"":1,""maxItems"":100,""items"":{""type"":""object"",""properties"":{""path"":{""type"":""string""},""entry_name"":{""type"":""string"",""description"":""Optional relative folder/name inside ZIP. Keep the file extension. Duplicate names receive numbered suffixes.""},""artifact_id"":{""type"":""string"",""description"":""Optional registered source revision id.""}},""required"":[""path""],""additionalProperties"":false}}," &
                    """output_filename"":{""type"":""string""},""archive_only"":{""type"":""boolean"",""description"":""Default true. Set false only for separately requested additional outputs.""}},""required"":[""files"",""output_filename""],""additionalProperties"":false}}",
                .ToolInstructionsPrompt = "Use create_zip for requested ZIP delivery. List exact authorized inputs and a new .zip filename. Only include requested revisions. Plan a single final ZIP slot for archive_only delivery. Generate members with distinct output_filename values, artifact_state intermediate and artifact_delivery_intent none. Use the full output contract if separate finals are required. Check the returned entry list."}
            Return ArtifactDelivery.EnableOptionalSingleFileArtifactProtocol(tool)
        End Function

        Private Shared Function ExecuteCopy(args As IDictionary(Of String, Object)) As String
            Dim src = PathPolicy.Resolve(GetStr(args, "source"), PathAccess.Read)
            Dim dst = PathPolicy.Resolve(GetStr(args, "destination"), PathAccess.Write)
            RequireWorkspaceMoveCopyRename(dst)
            Dim overwrite = GetBool(args, "overwrite", False)

            If Not File.Exists(src) AndAlso Not Directory.Exists(src) Then
                Return Err_("not_found", "Source not found.")
            End If

            Dim artifactMetadata As OptionalToolArtifactMetadata = Nothing
            Dim artifactError As String = PrepareSingleFileArtifact(args, src, artifactMetadata)
            If artifactError IsNot Nothing Then Return artifactError

            Dim parent = Path.GetDirectoryName(dst)
            If Not String.IsNullOrWhiteSpace(parent) AndAlso Not Directory.Exists(parent) Then
                Directory.CreateDirectory(parent)
            End If

            If File.Exists(src) Then
                File.Copy(src, dst, overwrite)
            Else
                FileSystem.CopyDirectory(src, dst, overwrite)
            End If

            Dim resultJson As String = JsonConvert.SerializeObject(New With {Key .source = src, Key .destination = dst, Key .overwrite = overwrite})
            Return ArtifactDelivery.AttachOptionalSingleFileArtifactToResult(resultJson, artifactMetadata, dst)
        End Function

        Private Shared Function ExecuteMove(args As IDictionary(Of String, Object)) As String
            Dim src = PathPolicy.Resolve(GetStr(args, "source"), PathAccess.Write)
            Dim dst = PathPolicy.Resolve(GetStr(args, "destination"), PathAccess.Write)
            RequireWorkspaceMoveCopyRename(src)
            RequireWorkspaceMoveCopyRename(dst)

            If Not File.Exists(src) AndAlso Not Directory.Exists(src) Then
                Return Err_("not_found", "Source not found.")
            End If

            Dim artifactMetadata As OptionalToolArtifactMetadata = Nothing
            Dim artifactError As String = PrepareSingleFileArtifact(args, src, artifactMetadata)
            If artifactError IsNot Nothing Then Return artifactError

            Dim parent = Path.GetDirectoryName(dst)
            If Not String.IsNullOrWhiteSpace(parent) AndAlso Not Directory.Exists(parent) Then
                Directory.CreateDirectory(parent)
            End If

            If File.Exists(src) Then
                File.Move(src, dst)
            Else
                Directory.Move(src, dst)
            End If

            Dim resultJson As String = JsonConvert.SerializeObject(New With {Key .source = src, Key .destination = dst, Key .moved = True})
            Return ArtifactDelivery.AttachOptionalSingleFileArtifactToResult(resultJson, artifactMetadata, dst)
        End Function

        Private Shared Function ExecuteRename(args As IDictionary(Of String, Object)) As String
            Dim src = PathPolicy.Resolve(GetStr(args, "path"), PathAccess.Write)
            RequireWorkspaceMoveCopyRename(src)

            Dim newName = SanitizeName(GetStr(args, "new_name"))
            If String.IsNullOrWhiteSpace(newName) Then Return Err_("missing_name", "new_name is required.")

            Dim parent = Path.GetDirectoryName(src)
            Dim dst = PathPolicy.Resolve(Path.Combine(parent, newName), PathAccess.Write)
            RequireWorkspaceMoveCopyRename(dst)

            Dim artifactMetadata As OptionalToolArtifactMetadata = Nothing
            Dim artifactError As String = PrepareSingleFileArtifact(args, src, artifactMetadata)
            If artifactError IsNot Nothing Then Return artifactError

            If File.Exists(src) Then
                File.Move(src, dst)
            ElseIf Directory.Exists(src) Then
                Directory.Move(src, dst)
            Else
                Return Err_("not_found", "Path not found.")
            End If

            Dim resultJson As String = JsonConvert.SerializeObject(New With {Key .path = dst})
            Return ArtifactDelivery.AttachOptionalSingleFileArtifactToResult(resultJson, artifactMetadata, dst)
        End Function

        Private Shared Function ExecuteDelete(args As IDictionary(Of String, Object), runState As Global.SharedLibrary.Agents.ToolCallSequencing.ToolingRunState) As String
            Dim p = PathPolicy.Resolve(GetStr(args, "path"), PathAccess.Write)
            RequireWorkspaceDelete(p)
            Dim toTrash = GetBool(args, "to_trash", True)

            If File.Exists(p) Then
                FileSystem.DeleteFile(p, UIOption.OnlyErrorDialogs,
                    If(toTrash, RecycleOption.SendToRecycleBin, RecycleOption.DeletePermanently),
                    UICancelOption.ThrowException)
            ElseIf Directory.Exists(p) Then
                Return Err_("is_directory", "Path is a directory. Use " & ToolRemoveDir & ".")
            Else
                Return Err_("not_found", "Path not found.")
            End If

            ArtifactDelivery.RecordConfirmedFileDeletion(runState, p)
            Return JsonConvert.SerializeObject(New With {Key .path = p, Key .to_trash = toTrash})
        End Function

        Private Shared Function ExecuteMakeDir(args As IDictionary(Of String, Object)) As String
            Dim p = PathPolicy.Resolve(GetStr(args, "path"), PathAccess.Write)
            Directory.CreateDirectory(p)
            Return JsonConvert.SerializeObject(New With {Key .path = p, Key .created = True})
        End Function

        Private Shared Function ExecuteRemoveDir(args As IDictionary(Of String, Object)) As String
            Dim p = PathPolicy.Resolve(GetStr(args, "path"), PathAccess.Write)
            RequireWorkspaceDelete(p)
            Dim toTrash = GetBool(args, "to_trash", True)

            If Not Directory.Exists(p) Then Return Err_("not_found", "Directory not found.")

            FileSystem.DeleteDirectory(p, UIOption.OnlyErrorDialogs,
                If(toTrash, RecycleOption.SendToRecycleBin, RecycleOption.DeletePermanently),
                UICancelOption.ThrowException)

            Return JsonConvert.SerializeObject(New With {Key .path = p, Key .to_trash = toTrash, Key .removed = True})
        End Function

        Private Shared Function ExecuteList(args As IDictionary(Of String, Object)) As String
            Dim baseDir = PathPolicy.Resolve(GetStr(args, "path"), PathAccess.Read)
            If File.Exists(baseDir) Then Return Err_("not_directory", "Path is a file. " & ToolList & " requires a directory path.")
            If Not Directory.Exists(baseDir) Then Return Err_("not_found", "Directory not found.")

            Dim glob = GetStr(args, "glob")
            Dim recursive = GetBool(args, "recursive", False)
            Dim includeFiles = GetBool(args, "include_files", True)
            Dim includeDirectories = GetBool(args, "include_directories", True)
            Dim maxItems = Math.Min(Math.Max(GetInt(args, "max_items", 500), 1), 5000)

            If Not includeFiles AndAlso Not includeDirectories Then
                Return Err_("invalid_arguments", "At least one of include_files or include_directories must be true.")
            End If

            Dim pattern As String = If(String.IsNullOrWhiteSpace(glob), "*", glob)
            Dim searchOpt As System.IO.SearchOption =
                If(recursive, System.IO.SearchOption.AllDirectories, System.IO.SearchOption.TopDirectoryOnly)
            Dim items As New List(Of Object)()

            For Each entry As String In Directory.EnumerateFileSystemEntries(baseDir, pattern, searchOpt)
                If items.Count >= maxItems Then Exit For

                Try
                    Dim relativePath As String =
                        entry.Substring(baseDir.Length).TrimStart(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)

                    If Directory.Exists(entry) Then
                        If Not includeDirectories Then Continue For

                        Dim di As New DirectoryInfo(entry)
                        items.Add(New With {
                            Key .path = entry,
                            Key .relative_path = relativePath,
                            Key .kind = "dir",
                            Key .last_write_utc = di.LastWriteTimeUtc.ToString("yyyy-MM-ddTHH:mm:ssZ")
                        })
                    ElseIf File.Exists(entry) Then
                        If Not includeFiles Then Continue For

                        Dim fi As New FileInfo(entry)
                        items.Add(New With {
                            Key .path = entry,
                            Key .relative_path = relativePath,
                            Key .kind = "file",
                            Key .size = fi.Length,
                            Key .last_write_utc = fi.LastWriteTimeUtc.ToString("yyyy-MM-ddTHH:mm:ssZ")
                        })
                    End If
                Catch
                End Try
            Next

            Return JsonConvert.SerializeObject(New With {
                Key .base_path = baseDir,
                Key .glob = pattern,
                Key .recursive = recursive,
                Key .count = items.Count,
                Key .items = items
            })
        End Function

        ' --------------------------------------------------------------- permission helpers
        ''' <summary>
        ''' Enforces the user-configured workspace MoveCopyRename permission for a target
        ''' that resolves under the workspace root. Non-workspace roots (staging, skills,
        ''' Desktop) are governed by their own gates and are not restricted here.
        ''' </summary>
        Private Shared Sub RequireWorkspaceMoveCopyRename(fullPath As String)
            If IsUnderWorkspace(fullPath) AndAlso Not PathPolicy.WorkspaceAllowMoveCopyRename Then
                Throw New UnauthorizedAccessException("Workspace move/copy/rename is disabled.")
            End If
        End Sub

        Private Shared Sub RequireWorkspaceDelete(fullPath As String)
            If IsUnderWorkspace(fullPath) AndAlso Not PathPolicy.WorkspaceAllowDelete Then
                Throw New UnauthorizedAccessException("Workspace delete is disabled.")
            End If
        End Sub

        Private Shared Function IsUnderWorkspace(fullPath As String) As Boolean
            Dim ws = PathPolicy.WorkspaceRoot
            If String.IsNullOrWhiteSpace(ws) OrElse String.IsNullOrWhiteSpace(fullPath) Then Return False
            Dim root = Path.GetFullPath(ws).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
            Dim full = Path.GetFullPath(fullPath).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
            If String.Equals(full, root, StringComparison.OrdinalIgnoreCase) Then Return True
            Return full.StartsWith(root & Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)
        End Function

        ' --------------------------------------------------------------- shared helpers

        Private Shared Function SanitizeName(name As String) As String
            If String.IsNullOrWhiteSpace(name) Then Return ""
            Dim invalid = Path.GetInvalidFileNameChars()
            Dim sb As New System.Text.StringBuilder(name.Length)
            For Each c In name
                If Array.IndexOf(invalid, c) >= 0 Then sb.Append("_"c) Else sb.Append(c)
            Next
            Return sb.ToString()
        End Function

        Private Shared Function Err_(code As String, message As String) As String
            Return JsonConvert.SerializeObject(New With {Key .error = code, Key .message = message})
        End Function

        Private Shared Function GetStr(args As IDictionary(Of String, Object), name As String) As String
            If args Is Nothing Then Return ""
            Dim v As Object = Nothing
            If Not args.TryGetValue(name, v) OrElse v Is Nothing Then Return ""
            Return System.Convert.ToString(v)
        End Function

        Private Shared Function GetInt(args As IDictionary(Of String, Object), name As String, defaultValue As Integer) As Integer
            If args Is Nothing Then Return defaultValue
            Dim v As Object = Nothing
            If Not args.TryGetValue(name, v) OrElse v Is Nothing Then Return defaultValue
            Try
                Return System.Convert.ToInt32(v)
            Catch
                Dim parsed As Integer
                If Integer.TryParse(System.Convert.ToString(v), parsed) Then Return parsed
                Return defaultValue
            End Try
        End Function

        Private Shared Function GetBool(args As IDictionary(Of String, Object), name As String, defaultValue As Boolean) As Boolean
            If args Is Nothing Then Return defaultValue
            Dim v As Object = Nothing
            If Not args.TryGetValue(name, v) OrElse v Is Nothing Then Return defaultValue
            Try
                Return System.Convert.ToBoolean(v)
            Catch
                Select Case System.Convert.ToString(v).Trim().ToLowerInvariant()
                    Case "true", "1", "yes" : Return True
                    Case "false", "0", "no" : Return False
                    Case Else : Return defaultValue
                End Select
            End Try
        End Function

        ' --------------------------------------------------------------- factories

        Private Const RootsDescription As String =
            "Operates across the allowed roots: the agent workspace, the session staging/temp area, " &
            "and skill scripts/references. Reading skill files is always allowed; writing into a skill's " &
            "folder requires skill-author mode. Workspace operations honor the user's configured " &
            "read/write/move/delete permissions. Binary files are fully supported."

        Private Shared Function BuildList() As ModelConfig
            Dim def =
                "{""name"":""" & ToolList & """," &
                """description"":""List files and/or directories under a path. " & RootsDescription &
                " Use this to discover exact filenames under the allowed roots before reading, copying, moving, or deleting them. Prefer this over guessing filenames or probing the host filesystem through js_run or python_execute."",""parameters"":{""type"":""object""," &
                """properties"":{" &
                """path"":{""type"":""string"",""description"":""Directory path to enumerate.""}," &
                """glob"":{""type"":""string"",""description"":""Optional search pattern, for example '*.txt'. Default '*'.""}," &
                """recursive"":{""type"":""boolean"",""description"":""Recurse into subdirectories. Default false.""}," &
                """include_files"":{""type"":""boolean"",""description"":""Include files in the result. Default true.""}," &
                """include_directories"":{""type"":""boolean"",""description"":""Include directories in the result. Default true.""}," &
                """max_items"":{""type"":""integer"",""description"":""Maximum number of returned items (1..5000, default 500).""}}," &
                """required"":[""path""]}}"
            Return New ModelConfig() With {
                .ToolName = ToolList, .ToolDefinition = def, .Tool = True, .ToolPriority = 914, .ToolErrorHandling = "skip",
                .ModelDescription = "File/directory listing",
                .ToolInstructionsPrompt = ToolList & ": List files and/or directories under an allowed root. Use this to discover exact filenames before reading or modifying them. Prefer this over guessing filenames or attempting filesystem access through js_run or python_execute."
            }
        End Function

        Private Shared Function BuildCopy() As ModelConfig
            Dim def =
                "{""name"":""" & ToolCopy & """," &
                """description"":""Copy a file or directory (binary-safe). " & RootsDescription &
                " Use this (with file_make_dir and text_write) for PERSISTENT local Skill/Agent installation into the resource root - not workspace_write, which is temporary. Typical use: copy a template from a skill's references into the workspace or staging area, or copy a produced file into a skill's references (author mode)."",""parameters"":{""type"":""object""," &
                """properties"":{" &
                """source"":{""type"":""string"",""description"":""Source file or directory path.""}," &
                """destination"":{""type"":""string"",""description"":""Destination path.""}," &
                """overwrite"":{""type"":""boolean"",""description"":""Overwrite existing target. Default false.""}}," &
                """required"":[""source"",""destination""]}}"
            Return New ModelConfig() With {
                .ToolName = ToolCopy, .ToolDefinition = def, .Tool = True, .ToolPriority = 914, .ToolErrorHandling = "skip",
                .ModelDescription = "File copy (binary-safe)",
                .ToolInstructionsPrompt = ToolCopy & ": Copy a file or directory between the workspace, staging area, and skill references/scripts. Supports binary files. Writing into a skill folder requires author mode; workspace writes require workspace write permission."
            }
        End Function

        Private Shared Function BuildMove() As ModelConfig
            Dim def =
                "{""name"":""" & ToolMove & """," &
                """description"":""Move a file or directory (binary-safe). " & RootsDescription & """,""parameters"":{""type"":""object""," &
                """properties"":{" &
                """source"":{""type"":""string"",""description"":""Source file or directory path.""}," &
                """destination"":{""type"":""string"",""description"":""Destination path.""}}," &
                """required"":[""source"",""destination""]}}"
            Return New ModelConfig() With {
                .ToolName = ToolMove, .ToolDefinition = def, .Tool = True, .ToolPriority = 914, .ToolErrorHandling = "skip",
                .ModelDescription = "File move (binary-safe)",
                .ToolInstructionsPrompt = ToolMove & ": Move a file or directory between the allowed roots. Workspace moves require workspace move/copy/rename permission."
            }
        End Function

        Private Shared Function BuildRename() As ModelConfig
            Dim def =
                "{""name"":""" & ToolRename & """," &
                """description"":""Rename a file or directory in place. " & RootsDescription & """,""parameters"":{""type"":""object""," &
                """properties"":{" &
                """path"":{""type"":""string"",""description"":""Existing file or directory path.""}," &
                """new_name"":{""type"":""string"",""description"":""New leaf name (no directory separators).""}}," &
                """required"":[""path"",""new_name""]}}"
            Return New ModelConfig() With {
                .ToolName = ToolRename, .ToolDefinition = def, .Tool = True, .ToolPriority = 914, .ToolErrorHandling = "skip",
                .ModelDescription = "File rename",
                .ToolInstructionsPrompt = ToolRename & ": Rename a file or directory in place. Workspace renames require workspace move/copy/rename permission."
            }
        End Function

        Private Shared Function BuildDelete() As ModelConfig
            Dim def =
                "{""name"":""" & ToolDelete & """," &
                """description"":""Delete a single file (to the Recycle Bin by default). " & RootsDescription & """,""parameters"":{""type"":""object""," &
                """properties"":{" &
                """path"":{""type"":""string"",""description"":""File path to delete.""}," &
                """to_trash"":{""type"":""boolean"",""description"":""Send to Recycle Bin (true) or delete permanently (false). Default true.""}}," &
                """required"":[""path""]}}"
            Return New ModelConfig() With {
                .ToolName = ToolDelete, .ToolDefinition = def, .Tool = True, .ToolPriority = 914, .ToolErrorHandling = "skip",
                .ModelDescription = "File delete",
                .ToolInstructionsPrompt = ToolDelete & ": Delete a single file. Workspace deletes require workspace delete permission."
            }
        End Function

        Private Shared Function BuildMakeDir() As ModelConfig
            Dim def =
                "{""name"":""" & ToolMakeDir & """," &
                """description"":""Create a directory (including intermediate directories). " & RootsDescription &
                " Use this for PERSISTENT local Skill/Agent installation: create the skill/agent folder under the resource root, then write files with text_write/file_copy. Do not represent a Skill as a folder in the temporary workspace."",""parameters"":{""type"":""object""," &
                """properties"":{" &
                """path"":{""type"":""string"",""description"":""Directory path to create.""}}," &
                """required"":[""path""]}}"
            Return New ModelConfig() With {
                .ToolName = ToolMakeDir, .ToolDefinition = def, .Tool = True, .ToolPriority = 914, .ToolErrorHandling = "skip",
                .ModelDescription = "Create directory",
                .ToolInstructionsPrompt = ToolMakeDir & ": Create a directory. Workspace creation requires workspace write permission; skill folders require author mode."
            }
        End Function

        Private Shared Function BuildRemoveDir() As ModelConfig
            Dim def =
                "{""name"":""" & ToolRemoveDir & """," &
                """description"":""Remove a directory and its contents (to the Recycle Bin by default). " & RootsDescription & """,""parameters"":{""type"":""object""," &
                """properties"":{" &
                """path"":{""type"":""string"",""description"":""Directory path to remove.""}," &
                """to_trash"":{""type"":""boolean"",""description"":""Send to Recycle Bin (true) or delete permanently (false). Default true.""}}," &
                """required"":[""path""]}}"
            Return New ModelConfig() With {
                .ToolName = ToolRemoveDir, .ToolDefinition = def, .Tool = True, .ToolPriority = 914, .ToolErrorHandling = "skip",
                .ModelDescription = "Remove directory",
                .ToolInstructionsPrompt = ToolRemoveDir & ": Remove a directory and its contents. Workspace removal requires workspace delete permission."
            }
        End Function

    End Class

End Namespace
