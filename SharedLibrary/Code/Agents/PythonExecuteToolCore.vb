' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: PythonExecuteToolCore.vb
' Purpose:Implements the host-agnostic core of the `python_execute` tool:
'          schema/instructions, request validation, option handling, and broker
'          execution orchestration.
'
' Architecture:
'  - `PythonExecuteToolCoreOptions` defines execution policy, size/time limits,
'    allowed host operations, logging callbacks, and output publication hooks.
'  - `PythonExecuteToolCoreResult` is the normalized return shape used by host
'    adapters to convert execution outcomes into host-specific tool responses.
'  - `ToolInstructionsPrompt` and `ToolDefinitionJson` define the model-facing
'    contract for sandboxed Python execution and input/output handling.
'  - `ExecuteAsync()` validates arguments and configuration, delegates to the
'    Python agent client/broker, and converts failures into bounded safe result
'    payloads rather than leaking raw exceptions.
' =============================================================================


Option Explicit On
Option Strict On
Option Infer On

Namespace Agents
    Public NotInheritable Class PythonExecuteToolArgumentException
        Inherits System.Exception

        Public Sub New(message As System.String)
            MyBase.New(message)
        End Sub
    End Class

    ''' <summary>
    ''' Result of querying the installed Python Agent executable for its semantic version and comparing it
    ''' against the required and recommended minimums. Protocol compatibility is enforced separately through
    ''' the request/response contract and is therefore not part of this status.
    ''' </summary>
    Public NotInheritable Class PythonAgentVersionStatus
        Public Property Succeeded As System.Boolean
        Public Property Version As System.String
        Public Property MeetsRequired As System.Boolean
        Public Property MeetsRecommended As System.Boolean
        Public Property SupportsSessions As System.Boolean
        Public Property HasToolkit As System.Boolean
        Public Property SafeHyperlinks As System.Boolean
        Public Property DetailedDiagnostics As System.Boolean
        Public Property CapabilityNote As System.String
        Public Property ErrorMessage As System.String
    End Class

    Public NotInheritable Class PythonExecuteToolCoreOptions
        Public Property AgentConfiguration As RedInkPythonAgentConfiguration
        Public Property RootDirectory As System.String = System.String.Empty
        Public Property InputFileResolver As System.Func(Of System.String, RedInkPythonAgentInputFile)
        Public Property HostServiceHandler As IRedInkPythonAgentHostServiceHandler
        Public Property DefaultTimeoutSeconds As System.Int32 = 1800
        Public Property MinimumTimeoutSeconds As System.Int32 = 5
        Public Property MaximumTimeoutSeconds As System.Int32 = 14400
        Public Property MaximumCodeBytes As System.Int32 = 1048576
        Public Property MaximumStdinBytes As System.Int32 = 1048576
        Public Property MaximumInputFiles As System.Int32 = 100
        Public Property MaximumOutputBytes As System.Int64 = 67108864L
        Public Property MaximumOutputFiles As System.Int32 = 10
        Public Property MaximumWorkingBytes As System.Int64 = 2147483648L
        Public Property MaximumWorkingFiles As System.Int32 = 10000
        Public Property MaximumResultBytes As System.Int64 = 67108864L
        Public Property MaximumResultJsonDepth As System.Int32 = 128
        Public Property MaximumResultJsonNodes As System.Int32 = 1000000
        Public Property AllowedOperations As System.Collections.Generic.IList(Of System.String) = New System.Collections.Generic.List(Of System.String)(New System.String() {"llm.complete", "web.get", "web.search"})
        Public Property MaximumHostCalls As System.Int32 = 20
        Public Property MaximumConcurrentHostCalls As System.Int32 = 2
        Public Property MaximumHostRequestBytes As System.Int32 = 67108864
        Public Property MaximumHostResponseBytes As System.Int32 = 134217728
        Public Property DefaultHostCallTimeoutSeconds As System.Int32 = 300
        Public Property MaximumHostCallTimeoutSeconds As System.Int32 = 3600
        Public Property StartupWallTimeSeconds As System.Int32 = 300
        Public Property ExecutionInactivitySeconds As System.Int32 = 1800
        Public Property ValidatorWallTimeSeconds As System.Int32 = 300
        Public Property OverallCleanupMarginSeconds As System.Int32 = 60
        Public Property ProcessWaitShutdownMarginSeconds As System.Int32 = 30
        Public Property MemoryMiB As System.Int32 = 1536
        Public Property HeartbeatTimeout As System.TimeSpan = System.TimeSpan.FromSeconds(15)
        Public Property PollInterval As System.TimeSpan = System.TimeSpan.FromMilliseconds(100)
        Public Property CancellationGracePeriod As System.TimeSpan = System.TimeSpan.FromSeconds(3)
        Public Property HardKillWait As System.TimeSpan = System.TimeSpan.FromSeconds(5)
        Public Property LogAgentToolCall As System.Action(Of System.Object, System.Object)
        Public Property LogRawResponse As System.Action(Of System.String, System.String)
        <Newtonsoft.Json.JsonIgnoreAttribute()>
        Public Property PendingReads As System.Collections.Generic.List(Of ToolCallSequencing.InputReadRequirement)
        Public Property PublishOutputFile As System.Action(Of RedInkPythonAgentOutput)

        ''' <summary>
        ''' Creates a shallow copy so a single execution can apply per-call capability overrides
        ''' (allowed operations and host-service handler) without mutating the shared configured
        ''' options, which would otherwise race across concurrent tooling loops / sub-agents.
        ''' </summary>
        Public Function Clone() As PythonExecuteToolCoreOptions
            Dim copy As New PythonExecuteToolCoreOptions() With {
                .AgentConfiguration = Me.AgentConfiguration,
                .RootDirectory = Me.RootDirectory,
                .InputFileResolver = Me.InputFileResolver,
                .HostServiceHandler = Me.HostServiceHandler,
                .DefaultTimeoutSeconds = Me.DefaultTimeoutSeconds,
                .MinimumTimeoutSeconds = Me.MinimumTimeoutSeconds,
                .MaximumTimeoutSeconds = Me.MaximumTimeoutSeconds,
                .MaximumCodeBytes = Me.MaximumCodeBytes,
                .MaximumStdinBytes = Me.MaximumStdinBytes,
                .MaximumInputFiles = Me.MaximumInputFiles,
                .MaximumOutputBytes = Me.MaximumOutputBytes,
                .MaximumOutputFiles = Me.MaximumOutputFiles,
                .MaximumWorkingBytes = Me.MaximumWorkingBytes,
                .MaximumWorkingFiles = Me.MaximumWorkingFiles,
                .MaximumResultBytes = Me.MaximumResultBytes,
                .MaximumResultJsonDepth = Me.MaximumResultJsonDepth,
                .MaximumResultJsonNodes = Me.MaximumResultJsonNodes,
                .MaximumHostCalls = Me.MaximumHostCalls,
                .MaximumConcurrentHostCalls = Me.MaximumConcurrentHostCalls,
                .MaximumHostRequestBytes = Me.MaximumHostRequestBytes,
                .MaximumHostResponseBytes = Me.MaximumHostResponseBytes,
                .DefaultHostCallTimeoutSeconds = Me.DefaultHostCallTimeoutSeconds,
                .MaximumHostCallTimeoutSeconds = Me.MaximumHostCallTimeoutSeconds,
                .StartupWallTimeSeconds = Me.StartupWallTimeSeconds,
                .ExecutionInactivitySeconds = Me.ExecutionInactivitySeconds,
                .ValidatorWallTimeSeconds = Me.ValidatorWallTimeSeconds,
                .OverallCleanupMarginSeconds = Me.OverallCleanupMarginSeconds,
                .ProcessWaitShutdownMarginSeconds = Me.ProcessWaitShutdownMarginSeconds,
                .MemoryMiB = Me.MemoryMiB,
                .HeartbeatTimeout = Me.HeartbeatTimeout,
                .PollInterval = Me.PollInterval,
                .CancellationGracePeriod = Me.CancellationGracePeriod,
                .HardKillWait = Me.HardKillWait,
                .LogAgentToolCall = Me.LogAgentToolCall,
                .LogRawResponse = Me.LogRawResponse,
                .PublishOutputFile = Me.PublishOutputFile
            }
            copy.AllowedOperations = New System.Collections.Generic.List(Of System.String)(Me.AllowedOperations)
            Return copy
        End Function
    End Class

    Public NotInheritable Class PythonExecuteToolCoreResult
        Public Property Payload As System.String = System.String.Empty
        Public Property Success As System.Boolean
        Public Property Status As System.String = System.String.Empty
        Public Property ErrorCode As System.String = System.String.Empty
        Public Property ErrorMessage As System.String = System.String.Empty
        Public Property ExitCode As System.Int32
        Public Property DurationMilliseconds As System.Int64
        Public Property DiagnosticId As System.Guid
        Public Property HumanLogAvailable As System.Boolean
        <Newtonsoft.Json.JsonIgnoreAttribute()>
        Public Property VerifiedReads As System.Collections.Generic.List(Of ToolCallSequencing.InputReadRequirement)
        Public Property RunResult As RedInkPythonAgentRunResult
        <Newtonsoft.Json.JsonIgnoreAttribute()>
        Friend Property RepairInput As PythonExecuteRepairAdvisor.RepairSource
    End Class

    Public NotInheritable Class PythonExecuteToolCore
        Private Const PackageRelationshipsNamespace As System.String = "http://schemas.openxmlformats.org/package/2006/relationships"
        Private Const OfficeRelationshipsNamespace As System.String = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

        Private NotInheritable Class TrustedXlsxExternalRelationshipBaselineEntry
            Public Property RelationshipPart As System.String = System.String.Empty
            Public Property OwnerPart As System.String = System.String.Empty
            Public Property RelationshipId As System.String = System.String.Empty
            Public Property RelationshipType As System.String = System.String.Empty
            Public Property Target As System.String = System.String.Empty
            Public Property TargetMode As System.String = System.String.Empty
            Public Property RelationshipXml As System.String = System.String.Empty
            Public Property Placeholder As System.String
            Public Property HyperlinkRef As System.String = System.String.Empty
        End Class

        Private NotInheritable Class TrustedXlsxExternalRelationshipBaseline
            Public Property OriginalSourcePath As System.String = System.String.Empty
            Public Property AllowSafeHyperlinks As System.Boolean
            Public Property SanitizedSourcePath As System.String = System.String.Empty
            Public ReadOnly Property Entries As New System.Collections.Generic.List(Of TrustedXlsxExternalRelationshipBaselineEntry)()
        End Class

        ' Model-facing validation details contain host-selected codes and numeric output identities only.
        ' Raw failureReason, OOXML part names, relationship targets and exception text stay in diagnostics.
        Private NotInheritable Class OutputValidationFailure
            Public Property CheckCode As System.String = "BASELINE_RESTORATION_FAILED"
            Public Property OutputIndex As System.Int32 = -1
            Public Property MatchingOutputCount As System.Int32 = 0
        End Class

        Public Const ToolName As System.String = "python_execute"
        Private Const ReservedStdinRelativePath As System.String = "__redink_tool/stdin.txt"

        Public Shared ReadOnly Property ToolInstructionsPrompt As System.String
            Get
                Return "For input diagnostics use inspect_inputs when available. Keep every output and validation obligation on Python retries. Use python_execute for calculations, parsing, structured transformations, deterministic data processing, document editing, and generating output artifacts from self-contained Python code. When js_run is available and sufficient for the task, prefer js_run instead because it is usually faster; use python_execute when Python-specific libraries, richer file handling, or more complex processing are needed. For Word document modifications (.docx), native Word tools are usually more efficient and should normally be tried first, but their presence never disables python_execute: use Python whenever its libraries/file model are better suited, whenever a native tool is unsuitable, or after a native-tool limitation/failure. Combine related processing steps in one script when the declared output contract permits it. An explicit single-file artifact identity allows exactly one physical output; different required final files need their own declared output slots and calls with the matching identities. Never bundle, omit or replace required deliverables merely to satisfy a file-count check. Batching several files is appropriate only when the active contract explicitly permits multiple outputs. For each permitted output contract, put its complete processing into one self-contained program that inspects the document as needed, identifies the target, performs the modification, saves the final output, validates the result, and publishes the result/output, all in the same execution. Do not split a simple task into separate python_execute calls for discovery, editing, re-reading, verification, or publication; only make another call when information from the previous execution is genuinely required, to repair a genuinely failed execution, or to produce a separate required output slot under a single-file contract. After the current output slot has been produced and validated in a successful run, do not re-read or re-verify that result; continue with remaining required slots, or finalize when all requirements are fulfilled. Access every input file through redink_pythonagent.agent_api.input_path(name), passing the same relative name you listed in input_files (for example: from redink_pythonagent import agent_api; doc = docx.Document(agent_api.input_path('Schreiben.docx'))). Never open an input by a bare filename or absolute path; staged inputs are not in the working directory and a bare open will fail with a not-found error. Never shorten, rename, or invent aliases for input_files to work around host path lengths; input_files must remain real attachment/workspace references and the host handles any required physical staging aliases transparently. Write every produced document to a path obtained from agent_api.output_path(name); do not write to arbitrary or absolute paths. Anything written to stdout/stderr (for example via print(...)) is NOT returned to you; it is retained only as a human diagnostic. To make any value observable to you, publish a direct JSON result with agent_api.publish_result(...) or text with agent_api.publish_result_text(...); use output_path(...) for large or binary documents. A run that publishes neither a result nor an output file returns no observable outcome even when it exits successfully, so always publish a result or an output file for every task. The worker has no direct network access. Depending on how the host is configured for this task, it may additionally have access to host-mediated capabilities such as language-model assistance and web retrieval/search; when such a capability is not enabled, any attempt to use it fails with a typed host error, so treat these as optional and check availability at runtime rather than assuming them. Only explicitly supplied input files are visible. Do not use python_execute to inspect arbitrary host directories, search the resource tree, or discover files under `.inky`, `diagnostics`, Desktop, or other host-local paths; the sandbox can access only staged `input_files` and files created through `agent_api.output_path(...)`. Execution and all relays are time- and size-bounded. Raw stdout, stderr, tracebacks, and arbitrary exception text remain human diagnostics; structured safe errors are returned to the model. For OUTPUT_VALIDATION_FAILED, inspect the safe error fields and error.validation when present: check_code, stage, zero-based output_index and required_action describe the host check, not script success. Exit code 0 is not acceptance. Keep operation and output identities stable when repairing the same failed step; do not bypass validation or repeat unchanged code. If the worker does not identify its exact failed check, do not invent one. Each call executes a complete, standalone Python program from scratch; nothing persists between calls. Do not stall the process: do not sleep, poll, retry in a loop, or wait for a file, resource, or state to appear; if an expected input or condition is missing, publish that fact and return immediately instead of waiting. Host-mediated capabilities (such as language-model assistance or web retrieval/search) are comparatively slow and optional; only call them when the task requires them, and never rely on them completing quickly. A deterministic Python error (for example SyntaxError, NameError, AttributeError, TypeError, ValueError, ImportError, or ModuleNotFoundError) will fail identically if resubmitted unchanged, so fix the code instead of retrying the same script. After an AttributeError or an API mismatch, do not guess a similarly named attribute or method; first inspect the real object with type(value), type(value).__module__, type(value).__qualname__, and hasattr(value, 'name') (a filtered dir() is acceptable), then call the API that actually exists. Do not reuse an approach that already failed. agent_api.output_path(name) requires a non-empty relative path inside the output directory; an empty string, '.', absolute paths, and paths escaping the output directory are rejected. Never mask a failure with a broad try/except or by writing placeholder/dummy output; a repair must preserve the required behavior and produce the real result. Published results must be JSON-compatible: allowed values are dictionaries with string keys, lists, strings, integers, finite floating-point values, booleans, and null. The host defensively normalizes common boundary values such as tuples/sets, pathlib.Path, Decimal and date/time values before publication, but library objects or custom classes must still be reduced explicitly to dictionaries or primitive values. agent_api.output_path(name) returns a pathlib.Path; most modern APIs accept path-like objects, but if a third-party library rejects pathlib.Path or WindowsPath (for example reportlab.platypus.SimpleDocTemplate), convert it with str(path) only at that API boundary. python-docx header objects do not provide a universal .text property: read header text from section.header.paragraphs (joining each paragraph.text) and, when required, from section.header.tables. Do not pass a returned internal results path (for example results/<session-id>/file.docx) to input_files: published-result paths are informational only and are not reusable as inputs. Use only attachment references, workspace-relative paths, uniquely resolvable Skill reference files, or explicitly reusable published-file handles as input_files."
            End Get
        End Property

        Public Shared ReadOnly Property ToolDefinitionJson As System.String
            Get
                Dim definition As New Newtonsoft.Json.Linq.JObject(
                New Newtonsoft.Json.Linq.JProperty("name", ToolName),
                New Newtonsoft.Json.Linq.JProperty("description", "Executes a self-contained Python script in a sandboxed, network-isolated process. It may return an explicit bounded JSON/text result, create validated output documents, and, depending on host configuration for the task, may additionally have access to optional host-mediated capabilities such as language-model assistance and web retrieval/search. Use for calculations, parsing, transformations, document editing, and file generation. When js_run is available and sufficient for a deterministic task, prefer js_run because it is usually faster. For Word document edits (.docx), native Word tools are usually more efficient, but their presence never makes python_execute unavailable; use Python whenever it is better suited or a native path is unsuitable or fails. Consolidate an entire task into a SINGLE call: put all steps and all input files into one self-contained script that inspects, modifies, saves, validates, and publishes in one execution; do not issue multiple python_execute calls for one logical task, and do not make additional verification calls after a successful run has produced and validated the requested output. The worker has no direct network access and sees only files explicitly passed in. It cannot inspect arbitrary host directories, search the resource tree, or discover files under `.inky`, `diagnostics`, Desktop, or other host-local paths; use python_execute only on explicitly staged inputs and declared outputs. Values passed to agent_api.publish_result(...) must be JSON-compatible: convert tuples/sets to lists, pathlib.Path to str(path), and datetime to ISO 8601 strings. agent_api.output_path(...) returns a pathlib.Path; convert it with str(path) only when a library requires a string filename."),
                New Newtonsoft.Json.Linq.JProperty("parameters", New Newtonsoft.Json.Linq.JObject(
                    New Newtonsoft.Json.Linq.JProperty("type", "object"),
                    New Newtonsoft.Json.Linq.JProperty("properties", New Newtonsoft.Json.Linq.JObject(
                        New Newtonsoft.Json.Linq.JProperty("code", New Newtonsoft.Json.Linq.JObject(
                            New Newtonsoft.Json.Linq.JProperty("type", "string"),
                            New Newtonsoft.Json.Linq.JProperty("description", "The complete Python source to execute. Must be self-contained."))),
                        New Newtonsoft.Json.Linq.JProperty("stdin", New Newtonsoft.Json.Linq.JObject(
                            New Newtonsoft.Json.Linq.JProperty("type", "string"),
                            New Newtonsoft.Json.Linq.JProperty("description", "Optional text exposed to the script through sys.stdin."))),
                        New Newtonsoft.Json.Linq.JProperty("input_files", New Newtonsoft.Json.Linq.JObject(
                            New Newtonsoft.Json.Linq.JProperty("type", "array"),
                            New Newtonsoft.Json.Linq.JProperty("items", New Newtonsoft.Json.Linq.JObject(
                                New Newtonsoft.Json.Linq.JProperty("type", "string"))),
                            New Newtonsoft.Json.Linq.JProperty("description", "Optional relative names made available read-only inside the sandbox. Inside the script, open each one via redink_pythonagent.agent_api.input_path(name) using the same name listed here; do not open it by a bare filename or absolute path, because staged inputs are not in the working directory. Do not pass a returned internal results path (for example results/<session-id>/file.docx); published-result paths are not reusable as inputs. Use attachment references, workspace-relative paths, uniquely resolvable Skill reference files, or explicitly reusable published-file handles."))),
                        New Newtonsoft.Json.Linq.JProperty("timeout_seconds", New Newtonsoft.Json.Linq.JObject(
                            New Newtonsoft.Json.Linq.JProperty("type", "integer"),
                            New Newtonsoft.Json.Linq.JProperty("description", "Optional absolute wall-clock limit in seconds, clamped to host policy; default " & (New PythonExecuteToolCoreOptions()).DefaultTimeoutSeconds.ToString(System.Globalization.CultureInfo.InvariantCulture) & ". Keep the default unless the task genuinely needs long computation; do not raise it to accommodate waiting, polling, or slow optional host calls."))))),
                    New Newtonsoft.Json.Linq.JProperty("required", New Newtonsoft.Json.Linq.JArray("code")))))
                Return definition.ToString(Newtonsoft.Json.Formatting.None)
            End Get
        End Property

        Private Sub New()
        End Sub

        Public Shared Function ResolveAndValidateAvailability(options As PythonExecuteToolCoreOptions) As System.String
            ValidateOptions(options)
            Dim configuration As RedInkPythonAgentConfiguration = ResolveConfigurationRelativeToAssembly(options.AgentConfiguration)
            Dim executable As System.String = ValidateExecutableConfigurationCached(configuration)

            ' Gate exposure on the minimum required version. Below the required minimum the integration is
            ' deactivated for the whole session (the tool is never advertised). A version at or above the
            ' required minimum but below the recommended minimum is treated as a soft state: still available,
            ' with an update advisory surfaced elsewhere. The result is cached per executable
            ' (path + last-write-time + length), so the tooling loop pays no per-call process-launch cost.
            Dim status As PythonAgentVersionStatus = QueryVersionStatus(executable)
            If Not status.Succeeded Then Throw New RedInkPythonAgentConfigurationException(status.ErrorMessage)
            If Not status.MeetsRequired Then
                Throw New RedInkPythonAgentConfigurationException(
                    "The installed Python Agent version " & status.Version &
                    " is below the minimum required version " & SharedLibrary.SharedMethods.PythonAgentMinRequiredVersion &
                    ". The Python integration is deactivated until it is updated.")
            End If

            Return executable
        End Function

        Private Shared ReadOnly TrustCacheLock As New System.Object()
        Private Shared ReadOnly TrustCache As New System.Collections.Generic.Dictionary(Of System.String, System.String)(System.StringComparer.OrdinalIgnoreCase)

        ''' <summary>
        ''' Caches a successful executable trust validation (SHA-256 + Authenticode) keyed by full path,
        ''' last-write-time, length and the configured trust criteria, so the tooling-loop tool-registration
        ''' path does not repeat the hash/WinVerifyTrust cost on every run. A changed or updated executable
        ''' (or changed criteria) produces a new key and is therefore re-verified automatically.
        ''' </summary>
        Private Shared Function ValidateExecutableConfigurationCached(configuration As RedInkPythonAgentConfiguration) As System.String
            Dim cacheKey As System.String = Nothing
            Try
                Dim resolvedPath As System.String = System.IO.Path.GetFullPath(
                    System.Environment.ExpandEnvironmentVariables(configuration.ExecutablePath))
                Dim information As New System.IO.FileInfo(resolvedPath)
                cacheKey = resolvedPath & "|" &
                           information.LastWriteTimeUtc.Ticks.ToString(System.Globalization.CultureInfo.InvariantCulture) & "|" &
                           information.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) & "|" &
                           If(configuration.ExpectedSignerOrganization, System.String.Empty) & "|" &
                           If(configuration.ExpectedSha256, System.String.Empty)
            Catch ex As System.Exception
                cacheKey = Nothing
            End Try

            If cacheKey IsNot Nothing Then
                SyncLock TrustCacheLock
                    Dim cachedExecutable As System.String = Nothing
                    If TrustCache.TryGetValue(cacheKey, cachedExecutable) Then
                        Return cachedExecutable
                    End If
                End SyncLock
            End If

            Dim executable As System.String = RedInkPythonAgentClient.ValidateExecutableConfiguration(configuration)

            If cacheKey IsNot Nothing Then
                SyncLock TrustCacheLock
                    TrustCache(cacheKey) = executable
                End SyncLock
            End If

            Return executable
        End Function

        ''' <summary>
        ''' Warms the trust and version caches for the configured Python Agent executable off the hot path
        ''' (e.g. during add-in startup), so the first tooling run does not pay the SHA-256 + Authenticode
        ''' verification and version-probe cost. Never throws; on failure the on-demand path re-verifies.
        ''' </summary>
        Public Shared Sub PrimeAvailabilityCache(configuration As RedInkPythonAgentConfiguration)
            If configuration Is Nothing Then Return
            Try
                Dim resolved As RedInkPythonAgentConfiguration = ResolveConfigurationRelativeToAssembly(configuration)
                ValidateExecutableConfigurationCached(resolved)
                QueryVersionStatus(resolved.ExecutablePath)
            Catch ex As System.Exception
                ' Non-fatal: on-demand tool registration re-verifies.
            End Try
        End Sub

        Private Shared ReadOnly VersionCacheLock As New System.Object()
        Private Shared ReadOnly VersionCache As New System.Collections.Generic.Dictionary(Of System.String, PythonAgentVersionStatus)(System.StringComparer.OrdinalIgnoreCase)

        Private Shared ReadOnly PythonAgentVersionRegex As New System.Text.RegularExpressions.Regex(
            "^redink-pythonagent(?:\.exe)?\s+(?<version>\d+\.\d+\.\d+)$",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase Or System.Text.RegularExpressions.RegexOptions.CultureInvariant)

        ''' <summary>
        ''' Queries the Python Agent executable for its semantic version via "--version" and compares it against
        ''' the required and recommended minimums. The result is cached per executable, keyed by full path,
        ''' last-write-time and file length, so a changed or updated executable is automatically re-probed.
        ''' </summary>
        Public Shared Function QueryVersionStatus(executablePath As System.String) As PythonAgentVersionStatus
            If System.String.IsNullOrWhiteSpace(executablePath) OrElse Not System.IO.File.Exists(executablePath) Then
                Return New PythonAgentVersionStatus() With {
                    .Succeeded = False,
                    .ErrorMessage = "The Python Agent executable could not be found."
                }
            End If

            Dim cacheKey As System.String
            Try
                Dim information As New System.IO.FileInfo(executablePath)
                cacheKey = System.IO.Path.GetFullPath(executablePath) & "|" &
                           information.LastWriteTimeUtc.Ticks.ToString(System.Globalization.CultureInfo.InvariantCulture) & "|" &
                           information.Length.ToString(System.Globalization.CultureInfo.InvariantCulture)
            Catch ex As System.Exception
                cacheKey = System.IO.Path.GetFullPath(executablePath)
            End Try

            SyncLock VersionCacheLock
                Dim cached As PythonAgentVersionStatus = Nothing
                If VersionCache.TryGetValue(cacheKey, cached) Then
                    Return cached
                End If
            End SyncLock

            Dim status As PythonAgentVersionStatus = ProbeVersionStatus(executablePath)

            SyncLock VersionCacheLock
                If status.Succeeded Then VersionCache(cacheKey) = status
            End SyncLock

            Return status
        End Function

        Private Shared Function ProbeVersionStatus(executablePath As System.String) As PythonAgentVersionStatus
            Dim status As New PythonAgentVersionStatus()

            Dim rawVersion As System.String
            Try
                rawVersion = QueryPythonAgentVersion(executablePath)
            Catch ex As System.Exception
                status.Succeeded = False
                status.ErrorMessage = ex.Message
                Return status
            End Try

            Dim match As System.Text.RegularExpressions.Match = PythonAgentVersionRegex.Match(rawVersion.Trim())
            If Not match.Success Then
                status.Succeeded = False
                status.ErrorMessage = "The Python Agent returned an unrecognized version string: " & rawVersion
                Return status
            End If

            Dim versionText As System.String = match.Groups("version").Value
            Dim installedVersion As System.Version = Nothing
            Dim requiredVersion As System.Version = Nothing
            Dim recommendedVersion As System.Version = Nothing
            If Not System.Version.TryParse(versionText, installedVersion) OrElse
               Not System.Version.TryParse(SharedLibrary.SharedMethods.PythonAgentMinRequiredVersion, requiredVersion) OrElse
               Not System.Version.TryParse(SharedLibrary.SharedMethods.PythonAgentMinRecommendedVersion, recommendedVersion) Then
                status.Succeeded = False
                status.Version = versionText
                status.ErrorMessage = "The Python Agent version could not be compared against the configured minimums."
                Return status
            End If

            status.Succeeded = True
            status.Version = versionText
            status.MeetsRequired = installedVersion >= requiredVersion
            status.MeetsRecommended = installedVersion >= recommendedVersion
            If status.MeetsRequired AndAlso installedVersion > New System.Version(0, 5, 1) Then
                Try
                    Dim capabilities As Newtonsoft.Json.Linq.JObject = Newtonsoft.Json.Linq.JObject.Parse(QueryPythonAgentVersion(executablePath, "--capabilities"))
                    Dim features = TryCast(capabilities("features"), Newtonsoft.Json.Linq.JArray)
                    Dim protocols = TryCast(capabilities("protocols"), Newtonsoft.Json.Linq.JArray)
                    If CStr(capabilities("name")) <> "redink-pythonagent" OrElse CStr(capabilities("version")) <> versionText OrElse features Is Nothing OrElse protocols Is Nothing Then
                        Throw New System.FormatException("Unrecognized capabilities response.")
                    End If
                    Dim names As New System.Collections.Generic.HashSet(Of System.String)(features.Select(Function(item) CStr(item)), System.StringComparer.Ordinal)
                    status.SupportsSessions = protocols.Any(Function(item) item.Type = Newtonsoft.Json.Linq.JTokenType.Integer AndAlso CInt(item) = 3) AndAlso names.Contains("service") AndAlso names.Contains("sessions") AndAlso names.Contains("executionNamespace")
                    status.HasToolkit = names.Contains("toolkit")
                    status.SafeHyperlinks = names.Contains("safeHyperlinks")
                    status.DetailedDiagnostics = names.Contains("detailedDiagnostics")
                Catch ex As System.Exception
                    status.CapabilityNote = ex.Message
                End Try
            End If
            Return status
        End Function

        Private Shared Function QueryPythonAgentVersion(executablePath As System.String, Optional argument As System.String = "--version") As System.String
            Dim startInfo As New System.Diagnostics.ProcessStartInfo() With {
                .FileName = executablePath,
                .Arguments = argument,
                .UseShellExecute = False,
                .CreateNoWindow = True,
                .RedirectStandardOutput = True,
                .RedirectStandardError = True
            }

            Using process As New System.Diagnostics.Process()
                process.StartInfo = startInfo

                If Not process.Start() Then
                    Throw New System.InvalidOperationException("The Python Agent version process could not be started.")
                End If

                Dim outputTask As System.Threading.Tasks.Task(Of System.String) = process.StandardOutput.ReadToEndAsync()
                Dim errorTask As System.Threading.Tasks.Task(Of System.String) = process.StandardError.ReadToEndAsync()

                If Not process.WaitForExit(10000) Then
                    Try
                        process.Kill()
                    Catch ex As System.Exception
                        ' Preserve the original timeout outcome.
                    End Try

                    Throw New System.TimeoutException("The Python Agent version query timed out.")
                End If

                System.Threading.Tasks.Task.WaitAll(outputTask, errorTask)

                Dim standardOutput As System.String = outputTask.Result.Trim()
                Dim standardError As System.String = errorTask.Result.Trim()

                If process.ExitCode <> 0 Then
                    Throw New System.InvalidOperationException(
                        "The Python Agent version query failed with exit code " &
                        process.ExitCode.ToString(System.Globalization.CultureInfo.InvariantCulture) &
                        ". " & standardError)
                End If

                If System.String.IsNullOrWhiteSpace(standardOutput) Then
                    Throw New System.InvalidOperationException("The Python Agent returned an empty version string.")
                End If

                Return standardOutput
            End Using
        End Function

        Public Shared Async Function ExecuteAsync(
        options As PythonExecuteToolCoreOptions,
        arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object),
        cancellationToken As System.Threading.CancellationToken,
        Optional logStep As System.Action(Of System.String) = Nothing,
        Optional logInfo As System.Action(Of System.String) = Nothing,
        Optional logWarn As System.Action(Of System.String) = Nothing,
        Optional logDiag As System.Action(Of System.String) = Nothing
    ) As System.Threading.Tasks.Task(Of PythonExecuteToolCoreResult)
            Dim result As PythonExecuteToolCoreResult = Nothing
            Dim argumentFailure As PythonExecuteToolArgumentException = Nothing
            Dim configurationFailure As RedInkPythonAgentConfigurationException = Nothing
            Dim unexpectedFailure As System.Exception = Nothing
            Try
                result = Await ExecuteValidatedAsync(options, arguments, cancellationToken, logStep, logInfo, logWarn, logDiag).ConfigureAwait(False)
            Catch ex As PythonExecuteToolArgumentException
                argumentFailure = ex
            Catch ex As RedInkPythonAgentConfigurationException
                configurationFailure = ex
            Catch ex As System.OperationCanceledException
                Throw
            Catch ex As System.Exception
                unexpectedFailure = ex
            End Try
            If argumentFailure IsNot Nothing Then
                SafeLog(logDiag, argumentFailure.ToString())
                Return CreateLocalFailure("REQUEST_INVALID", "failed", "The Python execution request is invalid.")
            End If
            If configurationFailure IsNot Nothing Then
                SafeLog(logDiag, configurationFailure.ToString())
                Return CreateLocalFailure("CONFIGURATION_INVALID", "failed", FriendlyMessage("CONFIGURATION_INVALID", "failed"))
            End If
            If unexpectedFailure IsNot Nothing Then
                SafeLog(logDiag, unexpectedFailure.ToString())
                Return CreateLocalFailure("INTERNAL_BROKER_ERROR", "failed", FriendlyMessage("INTERNAL_BROKER_ERROR", "failed"))
            End If
            Return result
        End Function

        Private Shared Async Function ExecuteValidatedAsync(
        options As PythonExecuteToolCoreOptions,
        arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object),
        cancellationToken As System.Threading.CancellationToken,
        logStep As System.Action(Of System.String),
        logInfo As System.Action(Of System.String),
        logWarn As System.Action(Of System.String),
        logDiag As System.Action(Of System.String)
    ) As System.Threading.Tasks.Task(Of PythonExecuteToolCoreResult)

            ValidateOptions(options)
            If arguments Is Nothing Then
                Throw New System.ArgumentNullException(NameOf(arguments))
            End If
            cancellationToken.ThrowIfCancellationRequested()

            Dim code As System.String = GetRequiredString(arguments, "code")
            Dim codeBytes As System.Int32 = System.Text.Encoding.UTF8.GetByteCount(code)
            If codeBytes > options.MaximumCodeBytes Then
                Return CreateLocalFailure("REQUEST_INVALID", "failed", "Python source exceeds the configured limit.")
            End If

            Dim stdinText As System.String = GetOptionalString(arguments, "stdin")
            If System.Text.Encoding.UTF8.GetByteCount(stdinText) > options.MaximumStdinBytes Then
                Return CreateLocalFailure("REQUEST_INVALID", "failed", "Standard input exceeds the configured limit.")
            End If

            Dim requestedTimeout As System.Int32 = GetTimeoutSeconds(arguments, options.DefaultTimeoutSeconds)
            Dim effectiveTimeout As System.Int32 = Clamp(requestedTimeout, options.MinimumTimeoutSeconds, options.MaximumTimeoutSeconds)
            If effectiveTimeout <> requestedTimeout Then
                SafeLog(logWarn, "Python timeout was clamped to host policy.")
            End If

            Dim requestedInputFiles As System.Collections.Generic.List(Of System.String) = GetInputFiles(arguments, options.MaximumInputFiles)
            Dim resolvedInputFiles As New System.Collections.Generic.List(Of RedInkPythonAgentInputFile)()
            Dim seenInputFiles As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            For Each requested As System.String In requestedInputFiles
                cancellationToken.ThrowIfCancellationRequested()
                If IsInternalPublishedResultReference(requested) Then
                    ' The model passed a returned internal published-result path (results/<session-id>/...) as an
                    ' input. Published result paths are not reusable input references; report a specific,
                    ' repairable tool-argument error instead of the generic "input not found", so the model
                    ' corrects input_files rather than editing its Python code.
                    Return CreateInputReferenceFailure(requested)
                End If
                Dim relative As System.String = ValidateWorkspaceRelativePath(requested)
                If System.String.Equals(relative, ReservedStdinRelativePath, System.StringComparison.OrdinalIgnoreCase) Then
                    Return CreateLocalFailure("REQUEST_INVALID", "failed", "The requested input path is reserved.")
                End If
                If Not seenInputFiles.Add(relative) Then
                    Return CreateLocalFailure("REQUEST_INVALID", "failed", "Duplicate input file path.")
                End If
                If options.InputFileResolver Is Nothing Then
                    Return CreateLocalFailure("CONFIGURATION_INVALID", "failed", "Input-file resolution is not configured.")
                End If
                Dim resolved As RedInkPythonAgentInputFile = Nothing
                Try
                    resolved = options.InputFileResolver(relative)
                Catch ex As System.Exception
                    SafeLog(logDiag, ex.ToString())
                    Return CreateLocalFailure("REQUEST_INVALID", "failed", "Workspace input file could not be resolved.")
                End Try
                If resolved Is Nothing OrElse System.String.IsNullOrWhiteSpace(resolved.SourcePath) OrElse Not System.IO.File.Exists(System.IO.Path.GetFullPath(resolved.SourcePath)) Then
                    Return CreateLocalFailure("REQUEST_INVALID", "failed", "Workspace input file was not found.")
                End If
                Dim resolvedFullPath As System.String = System.IO.Path.GetFullPath(resolved.SourcePath)
                resolvedInputFiles.Add(New RedInkPythonAgentInputFile(resolvedFullPath, relative))
            Next

            Dim repairInput = PythonExecuteRepairAdvisor.CaptureInput(resolvedInputFiles, arguments)
            Dim executable As System.String = ResolveAndValidateAvailability(options)
            Dim status As PythonAgentVersionStatus = QueryVersionStatus(executable)
            If status.CapabilityNote IsNot Nothing Then SafeLog(logDiag, "Using protocol 2 after capability probe: " & status.CapabilityNote)
            Dim configuration As RedInkPythonAgentConfiguration = ResolveConfigurationRelativeToAssembly(options.AgentConfiguration)
            Dim scope As PythonAgentRunScope = If(status.SupportsSessions, PythonAgentRunScope.Current, Nothing)
            Dim callRoot As System.String = CreateCallRoot(options.RootDirectory)
            Dim service As PythonAgentRunScope = Nothing
            If scope IsNot Nothing Then Await scope.CallGate.WaitAsync(cancellationToken).ConfigureAwait(False)
            Try
                If scope IsNot Nothing Then
                    Dim candidateRoot As System.String = callRoot
                    Dim serviceCall As System.String = Await System.Threading.Tasks.Task.Run(
                        Function() scope.PrepareCall(configuration, executable, candidateRoot, cancellationToken, logDiag), cancellationToken).ConfigureAwait(False)
                    If serviceCall IsNot Nothing Then
                        callRoot = serviceCall
                        service = scope
                    End If
                End If
            Dim trustedBaselineDirectory As System.String = Nothing
            Dim trustedBaseline As TrustedXlsxExternalRelationshipBaseline = Nothing
            Dim trustedXlsxCandidates As System.Collections.Generic.List(Of RedInkPythonAgentInputFile) =
                resolvedInputFiles.Where(
                    Function(item As RedInkPythonAgentInputFile)
                        If item Is Nothing Then Return False
                        Dim itemExtension As System.String = System.IO.Path.GetExtension(System.IO.Path.GetFullPath(item.SourcePath))
                        Return System.String.Equals(itemExtension, ".xlsx", System.StringComparison.OrdinalIgnoreCase) OrElse
                               System.String.Equals(itemExtension, ".docx", System.StringComparison.OrdinalIgnoreCase) OrElse
                               System.String.Equals(itemExtension, ".pptx", System.StringComparison.OrdinalIgnoreCase)
                    End Function).ToList()

            If trustedXlsxCandidates.Count = 1 Then
                trustedBaselineDirectory = CreateTemporaryInputDirectory()
                Dim sanitizedSourcePath As System.String = FilePathBudget.UniqueCopyPath(
                    trustedBaselineDirectory, System.IO.Path.GetFileName(trustedXlsxCandidates(0).SourcePath))
                Dim candidateBaseline As TrustedXlsxExternalRelationshipBaseline = Nothing
                If TryCreateTrustedXlsxSanitizedBaseline(
                    trustedXlsxCandidates(0).SourcePath,
                    sanitizedSourcePath,
                    candidateBaseline,
                    logDiag, status.SafeHyperlinks) Then

                    trustedBaseline = candidateBaseline
                    For index As System.Int32 = 0 To resolvedInputFiles.Count - 1
                        If System.String.Equals(
                            System.IO.Path.GetFullPath(resolvedInputFiles(index).SourcePath),
                            System.IO.Path.GetFullPath(trustedXlsxCandidates(0).SourcePath),
                            System.StringComparison.OrdinalIgnoreCase) Then

                            resolvedInputFiles(index) = New RedInkPythonAgentInputFile(
                                sanitizedSourcePath,
                                resolvedInputFiles(index).RelativePath)
                            Exit For
                        End If
                    Next
                    SafeLog(logDiag, "python_execute trusted XLSX baseline sanitized for strict worker validation; external hyperlinks will be restored host-side only after a successful validated output.")
                Else
                    DeleteDirectoryBestEffort(trustedBaselineDirectory, logDiag)
                    trustedBaselineDirectory = Nothing
                End If
            ElseIf trustedXlsxCandidates.Count > 1 Then
                SafeLog(logDiag, "python_execute trusted XLSX baseline sanitization skipped because more than one trusted XLSX input makes output lineage ambiguous.")
            End If

            Dim temporaryInputDirectory As System.String = Nothing
            If stdinText.Length <> 0 Then
                temporaryInputDirectory = CreateTemporaryInputDirectory()
                Dim stdinSource As System.String = System.IO.Path.Combine(temporaryInputDirectory, "stdin.txt")
                System.IO.File.WriteAllText(stdinSource, stdinText, New System.Text.UTF8Encoding(False, True))
                resolvedInputFiles.Add(New RedInkPythonAgentInputFile(stdinSource, ReservedStdinRelativePath))
                code = WrapCodeForStandardInput(code)
            End If

            ' Decouple logical input names from physical staging paths only when the projected
            ' Windows path would approach the legacy path limit. The PythonAgent protocol and
            ' agent_api contract remain unchanged: user code still addresses the original logical
            ' name, while the host transparently maps it to a compact staged relative path.
            Dim stagedInputFiles As System.Collections.Generic.List(Of RedInkPythonAgentInputFile) = resolvedInputFiles
            Dim inputAliases As System.Collections.Generic.Dictionary(Of System.String, System.String) = Nothing
            PrepareCompactInputStaging(callRoot, resolvedInputFiles, stagedInputFiles, inputAliases)
            Dim witnessInput As RedInkPythonAgentInputFile = Nothing
            If options.PendingReads IsNot Nothing AndAlso options.PendingReads.Count > 0 AndAlso stagedInputFiles.Count = 1 AndAlso
               options.PendingReads.Any(Function(read) System.String.Equals(read.SourcePath, stagedInputFiles(0).SourcePath, System.StringComparison.OrdinalIgnoreCase)) Then
                witnessInput = stagedInputFiles(0)
                witnessInput.CaptureReadVersion = True
                witnessInput.ReadSourceLength = options.PendingReads.Where(Function(read) System.String.Equals(read.SourcePath, witnessInput.SourcePath,
                    System.StringComparison.OrdinalIgnoreCase)).Max(Function(read) read.SourceLength)
            End If
            If inputAliases IsNot Nothing AndAlso inputAliases.Count > 0 Then
                code = WrapCodeForInputAliases(code, inputAliases)
                SafeLog(logDiag, "Python input staging uses " & inputAliases.Count.ToString(System.Globalization.CultureInfo.InvariantCulture) & " compact physical alias(es); logical input names remain unchanged.")
            End If

            code = WrapCodeForJsonSafePublishedResults(code)

            Dim retainDiagnostics As System.Boolean = False
            Try
                Dim limits As RedInkPythonAgentLimits = CreateLimits(options, effectiveTimeout)
                Dim executionOptions As New RedInkPythonAgentExecutionOptions() With {
                .OverallTimeout = System.TimeSpan.FromSeconds(limits.OverallWallTimeSeconds) + System.TimeSpan.FromSeconds(options.ProcessWaitShutdownMarginSeconds),
                .HeartbeatTimeout = options.HeartbeatTimeout,
                .PollInterval = options.PollInterval,
                .CancellationGracePeriod = options.CancellationGracePeriod,
                .HardKillWait = options.HardKillWait,
                .HumanDiagnosticLog = logDiag
            }
                Dim client As New RedInkPythonAgentClient(executionOptions)
                Dim progress As System.IProgress(Of RedInkPythonAgentEvent) = New PythonExecuteProgressAdapter(logStep, logInfo, logWarn, logDiag)
                Dim execution As RedInkPythonAgentExecution = Nothing
                Dim runResult As RedInkPythonAgentRunResult = Nothing
                Dim started As System.DateTimeOffset = System.DateTimeOffset.UtcNow
                Dim cancelled As System.Boolean = False
                Dim unexpected As System.Exception = Nothing

                SafeLog(logStep, "Running secure Python script...")
                Try
                    SafeLog(logDiag, "Validating secure Python executable...")
                    RedInkPythonAgentClient.ValidateExecutableConfiguration(configuration)
                    SafeLog(logDiag, "Secure Python executable verified.")
                    SafeLog(logDiag, "Verified PythonAgent executable: " & executable)
                    SafeLog(logDiag, "Python request source bytes: " & codeBytes.ToString(System.Globalization.CultureInfo.InvariantCulture))
                    execution = client.CreateExecution(configuration, callRoot, code, stagedInputFiles, limits, options.HostServiceHandler, progress, service, status.DetailedDiagnostics)
                    Using registration As System.Threading.CancellationTokenRegistration = cancellationToken.Register(
                    Sub()
                        If execution IsNot Nothing Then
                            execution.CancelAsync().GetAwaiter().GetResult()
                        End If
                    End Sub)
                        runResult = Await execution.Completion.ConfigureAwait(False)
                    End Using
                Catch ex As System.OperationCanceledException
                    cancelled = True
                Catch ex As System.Exception
                    unexpected = ex
                Finally
                    DeleteDirectoryBestEffort(temporaryInputDirectory, logDiag)
                    DeleteDirectoryBestEffort(trustedBaselineDirectory, logDiag)
                End Try

                If cancelled OrElse cancellationToken.IsCancellationRequested Then
                    SafeLog(logWarn, "Python execution was cancelled.")
                    Return CreateLocalFailure("SESSION_CANCELLED", "cancelled", "Operation was cancelled.")
                End If
                If unexpected IsNot Nothing Then
                    retainDiagnostics = True
                    SafeLog(logDiag, unexpected.ToString())
                    ' Diagnostics keep the exception detail. Only a recognized protocol
                    ' code from the typed client exception may leave this boundary.
                    Dim clientFailure As RedInkPythonAgentExecutionException = TryCast(unexpected, RedInkPythonAgentExecutionException)
                    If clientFailure IsNot Nothing Then
                        Dim phase As System.String = Nothing
                        Select Case clientFailure.ErrorCode
                            Case "BROKER_START_FAILED"
                                phase = "execute_startup"
                            Case "BROKER_EXITED_WITHOUT_RESPONSE"
                                phase = "execute"
                            Case "BROKER_RESPONSE_INVALID"
                                phase = "validation"
                        End Select
                        If phase IsNot Nothing Then Return CreateLocalFailure(clientFailure.ErrorCode, "failed", FriendlyMessage(clientFailure.ErrorCode, "failed"), phase)
                    End If
                    Dim trustException As RedInkPythonAgentExecutableTrustException = TryCast(unexpected, RedInkPythonAgentExecutableTrustException)
                    If trustException IsNot Nothing Then
                        Return CreateLocalFailure(trustException.Code, "failed", FriendlyMessage(trustException.Code, "failed"))
                    End If
                    If TypeOf unexpected Is RedInkPythonAgentConfigurationException Then
                        Return CreateLocalFailure("CONFIGURATION_INVALID", "failed", FriendlyMessage("CONFIGURATION_INVALID", "failed"))
                    End If
                    If TypeOf unexpected Is System.IO.PathTooLongException Then
                        Return CreateLocalFailure("INPUT_STAGING_PATH_TOO_LONG", "failed", FriendlyMessage("INPUT_STAGING_PATH_TOO_LONG", "failed"))
                    End If
                    Return CreateLocalFailure("INTERNAL_BROKER_ERROR", "failed", FriendlyMessage("INTERNAL_BROKER_ERROR", "failed"))
                End If
                If runResult Is Nothing Then
                    retainDiagnostics = True
                    Return CreateLocalFailure("BROKER_EXITED_WITHOUT_RESPONSE", "failed", FriendlyMessage("BROKER_EXITED_WITHOUT_RESPONSE", "failed"))
                End If

                Dim duration As System.Int64 = System.Convert.ToInt64((System.DateTimeOffset.UtcNow - started).TotalMilliseconds)

                If System.String.Equals(runResult.Status, "success", System.StringComparison.Ordinal) AndAlso
                   trustedBaseline IsNot Nothing AndAlso
                   runResult.Outputs IsNot Nothing AndAlso
                   runResult.Outputs.Count > 0 Then

                    Dim restorationFailure As System.String = System.String.Empty
                    Dim validationFailure As New OutputValidationFailure()
                    If Not TryRestoreTrustedXlsxBaselineIntoOutputs(runResult.Outputs, trustedBaseline, restorationFailure, logDiag, validationFailure) Then
                        retainDiagnostics = True
                        SafeLog(logWarn, "Python output was validated by the worker but trusted XLSX baseline restoration failed host-side.")
                        If Not System.String.IsNullOrWhiteSpace(restorationFailure) Then SafeLog(logDiag, restorationFailure)
                        Dim failedOutput = CreateOutputValidationFailureResult(runResult, duration, validationFailure)
                        failedOutput.RepairInput = repairInput
                        Return failedOutput
                    End If
                End If

                Dim result As PythonExecuteToolCoreResult = CreateResultFromRun(runResult, duration)
                result.RepairInput = repairInput
                Dim publicationFailed As System.Boolean = False
                If runResult.Outputs IsNot Nothing AndAlso runResult.Outputs.Count > 0 Then
                    If options.PublishOutputFile Is Nothing Then
                        publicationFailed = True
                        SafeLog(logWarn, "Output files exist but no host publisher is configured.")
                    Else
                        Dim expectedResultsRoot As System.String = System.IO.Path.GetFullPath(System.IO.Path.Combine(callRoot, "results", runResult.SessionId.ToString("D")))
                        For Each output As RedInkPythonAgentOutput In runResult.Outputs
                            Try
                                If Not ValidatePublishedOutput(output, expectedResultsRoot, logDiag) Then
                                    publicationFailed = True
                                    Continue For
                                End If
                                options.PublishOutputFile.Invoke(output)
                            Catch ex As System.Exception
                                publicationFailed = True
                                SafeLog(logDiag, ex.ToString())
                            End Try
                        Next
                    End If
                End If
                If publicationFailed Then
                    retainDiagnostics = True
                    SafeLog(logWarn, "One or more output files failed validation/publication; execution is not a completed delivery.")
                    Return CreateLocalFailure("OUTPUT_PUBLICATION_FAILED", "failed", "One or more generated files could not be validated or published by the host. Inspect the diagnostic log and retry delivery; no complete delivery is claimed.")
                End If
                If Not result.Success Then
                    retainDiagnostics = True
                End If
                If result.Success AndAlso result.ExitCode = 0 AndAlso witnessInput IsNot Nothing AndAlso
                   (runResult.Outputs Is Nothing OrElse runResult.Outputs.Count = 0) AndAlso runResult.Result IsNot Nothing Then
                    Dim data = TryCast(runResult.Result.Value, Newtonsoft.Json.Linq.JObject)
                    If data IsNot Nothing Then result.VerifiedReads = ToolCallSequencing.ToolingRunState.VerifyReturnedRead(
                        options.PendingReads, witnessInput.SourcePath, witnessInput.StagedReadVersion, data)
                End If
                If options.PendingReads IsNot Nothing AndAlso options.PendingReads.Count > 0 Then
                    Dim verifiedCount As System.Int32 = If(result.VerifiedReads Is Nothing, 0, result.VerifiedReads.Count)
                    Dim proofOutcome As System.String
                    If Not result.Success OrElse result.ExitCode <> 0 Then
                        proofOutcome = "reader_failed"
                    ElseIf witnessInput Is Nothing Then
                        proofOutcome = "source_not_bound"
                    ElseIf runResult.Outputs IsNot Nothing AndAlso runResult.Outputs.Count > 0 Then
                        proofOutcome = "includes_outputs"
                    ElseIf runResult.Result Is Nothing OrElse Not TypeOf runResult.Result.Value Is Newtonsoft.Json.Linq.JObject Then
                        proofOutcome = "read_data_missing"
                    Else
                        proofOutcome = If(verifiedCount = 0, "version_or_coverage_mismatch", "verified_input_read")
                    End If
                    SafeLog(logDiag, "Recovery evidence; phase=read_proof; outcome=" & proofOutcome &
                        "; expectedCount=" & options.PendingReads.Count.ToString() & "; satisfiedCount=" & verifiedCount.ToString())
                End If
                If result.Success Then
                    SafeLog(logStep, "Python script finished (exit " & result.ExitCode.ToString(System.Globalization.CultureInfo.InvariantCulture) & ", " & duration.ToString(System.Globalization.CultureInfo.InvariantCulture) & " ms).")
                Else
                    SafeLog(logWarn, "Python script finished with status " & result.Status & ".")
                End If
                SafeLog(logDiag, "PythonAgent model-safe response bytes: " & System.Text.Encoding.UTF8.GetByteCount(result.Payload).ToString(System.Globalization.CultureInfo.InvariantCulture))
                Return result
            Finally
                If retainDiagnostics Then
                    RetainDiagnosticsBestEffort(callRoot, options.RootDirectory, logDiag)
                End If
                If service Is Nothing OrElse Not service.Stopping Then
                    DeleteDirectoryBestEffort(callRoot, logDiag, If(service Is Nothing, 1, 6))
                End If
            End Try
            Finally
                If scope IsNot Nothing Then scope.CallGate.Release()
            End Try
        End Function

        Private Shared Function TryCreateTrustedXlsxSanitizedBaseline(
            sourcePath As System.String,
            sanitizedPath As System.String,
            ByRef baseline As TrustedXlsxExternalRelationshipBaseline,
            logDiag As System.Action(Of System.String), allowSafeHyperlinks As System.Boolean) As System.Boolean

            baseline = Nothing
            Dim sourceExtension As System.String = System.IO.Path.GetExtension(If(sourcePath, System.String.Empty))
            If System.String.IsNullOrWhiteSpace(sourcePath) OrElse
               System.String.IsNullOrWhiteSpace(sanitizedPath) OrElse
               Not System.IO.File.Exists(sourcePath) OrElse
               Not (System.String.Equals(sourceExtension, ".xlsx", System.StringComparison.OrdinalIgnoreCase) OrElse
                    System.String.Equals(sourceExtension, ".docx", System.StringComparison.OrdinalIgnoreCase) OrElse
                    System.String.Equals(sourceExtension, ".pptx", System.StringComparison.OrdinalIgnoreCase)) Then

                Return False
            End If

            Try
                Dim relationshipDocuments As New System.Collections.Generic.Dictionary(Of System.String, System.Xml.Linq.XDocument)(System.StringComparer.OrdinalIgnoreCase)
                Dim ownerDocuments As New System.Collections.Generic.Dictionary(Of System.String, System.Xml.Linq.XDocument)(System.StringComparer.OrdinalIgnoreCase)
                Dim discovered As New TrustedXlsxExternalRelationshipBaseline() With {
                    .AllowSafeHyperlinks = allowSafeHyperlinks,
                    .OriginalSourcePath = System.IO.Path.GetFullPath(sourcePath),
                    .SanitizedSourcePath = System.IO.Path.GetFullPath(sanitizedPath)
                }

                Using input As New System.IO.FileStream(sourcePath, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.Read)
                    Using archive As New System.IO.Compression.ZipArchive(input, System.IO.Compression.ZipArchiveMode.Read, leaveOpen:=False)
                        Dim archiveEntries As New System.Collections.Generic.Dictionary(Of System.String, System.IO.Compression.ZipArchiveEntry)(System.StringComparer.OrdinalIgnoreCase)
                        For Each archiveEntry As System.IO.Compression.ZipArchiveEntry In archive.Entries
                            archiveEntries(archiveEntry.FullName) = archiveEntry
                        Next

                        For Each archiveEntry As System.IO.Compression.ZipArchiveEntry In archive.Entries
                            If Not archiveEntry.FullName.EndsWith(".rels", System.StringComparison.OrdinalIgnoreCase) Then Continue For

                            Dim relationshipDocument As System.Xml.Linq.XDocument
                            Using entryStream As System.IO.Stream = archiveEntry.Open()
                                relationshipDocument = System.Xml.Linq.XDocument.Load(entryStream, System.Xml.Linq.LoadOptions.PreserveWhitespace)
                            End Using

                            Dim externalRelationships As System.Collections.Generic.List(Of System.Xml.Linq.XElement) =
                                relationshipDocument.Descendants().Where(
                                    Function(element As System.Xml.Linq.XElement)
                                        If Not System.String.Equals(element.Name.LocalName, "Relationship", System.StringComparison.Ordinal) Then Return False
                                        Dim modeAttribute As System.Xml.Linq.XAttribute = element.Attribute("TargetMode")
                                        Return modeAttribute IsNot Nothing AndAlso
                                               System.String.Equals(modeAttribute.Value, "External", System.StringComparison.OrdinalIgnoreCase)
                                    End Function).ToList()

                            If externalRelationships.Count = 0 Then Continue For

                            Dim ownerPart As System.String = RelationshipPartToOwnerPart(archiveEntry.FullName)
                            Dim isWorksheetOwner As System.Boolean =
                                Not System.String.IsNullOrWhiteSpace(ownerPart) AndAlso
                                ownerPart.StartsWith("xl/worksheets/", System.StringComparison.OrdinalIgnoreCase) AndAlso
                                archiveEntries.ContainsKey(ownerPart)

                            Dim relationshipIdName As System.Xml.Linq.XName = System.Xml.Linq.XName.Get("id", OfficeRelationshipsNamespace)
                            Dim ownerDocument As System.Xml.Linq.XDocument = Nothing
                            If isWorksheetOwner Then
                                If Not ownerDocuments.TryGetValue(ownerPart, ownerDocument) Then
                                    Using ownerStream As System.IO.Stream = archiveEntries(ownerPart).Open()
                                        ownerDocument = System.Xml.Linq.XDocument.Load(ownerStream, System.Xml.Linq.LoadOptions.PreserveWhitespace)
                                    End Using
                                    ownerDocuments(ownerPart) = ownerDocument
                                End If
                            End If

                            For Each relationship As System.Xml.Linq.XElement In externalRelationships
                                Dim idAttribute As System.Xml.Linq.XAttribute = relationship.Attribute("Id")
                                Dim typeAttribute As System.Xml.Linq.XAttribute = relationship.Attribute("Type")
                                Dim targetAttribute As System.Xml.Linq.XAttribute = relationship.Attribute("Target")
                                Dim modeAttribute As System.Xml.Linq.XAttribute = relationship.Attribute("TargetMode")
                                If idAttribute Is Nothing OrElse typeAttribute Is Nothing OrElse targetAttribute Is Nothing OrElse modeAttribute Is Nothing Then
                                    SafeLog(logDiag, "Trusted OOXML baseline sanitization declined because an external relationship is incomplete in " & archiveEntry.FullName)
                                    Return False
                                End If
                                If Not typeAttribute.Value.EndsWith("/hyperlink", System.StringComparison.OrdinalIgnoreCase) Then
                                    SafeLog(logDiag, "Trusted OOXML baseline sanitization declined because a non-hyperlink external relationship is present: " & typeAttribute.Value)
                                    Return False
                                End If

                                Dim entry As New TrustedXlsxExternalRelationshipBaselineEntry() With {
                                    .RelationshipPart = archiveEntry.FullName,
                                    .OwnerPart = System.String.Empty,
                                    .RelationshipId = idAttribute.Value,
                                    .RelationshipType = typeAttribute.Value,
                                    .Target = targetAttribute.Value,
                                    .TargetMode = modeAttribute.Value,
                                    .RelationshipXml = relationship.ToString(System.Xml.Linq.SaveOptions.DisableFormatting),
                                    .HyperlinkRef = System.String.Empty
                                }

                                If allowSafeHyperlinks Then
                                    discovered.Entries.Add(entry)
                                    If Not IsSafeWebHyperlink(typeAttribute.Value, targetAttribute.Value) Then
                                        entry.Placeholder = "https://redink.invalid/" & System.Guid.NewGuid().ToString("N")
                                        targetAttribute.Value = entry.Placeholder
                                    End If
                                    Continue For
                                End If

                                If isWorksheetOwner Then
                                    ' Excel worksheets bind hyperlink relationships eagerly, so the body r:id must be
                                    ' removed to keep the sanitized workbook loadable; the worksheet cell/range ref is
                                    ' the stable anchor used to restore the relationship after a validated run.
                                    Dim matchingHyperlinks As System.Collections.Generic.List(Of System.Xml.Linq.XElement) =
                                        ownerDocument.Descendants().Where(
                                            Function(element As System.Xml.Linq.XElement)
                                                If Not System.String.Equals(element.Name.LocalName, "hyperlink", System.StringComparison.Ordinal) Then Return False
                                                Dim relationshipAttribute As System.Xml.Linq.XAttribute = element.Attribute(relationshipIdName)
                                                Return relationshipAttribute IsNot Nothing AndAlso
                                                       System.String.Equals(relationshipAttribute.Value, idAttribute.Value, System.StringComparison.Ordinal)
                                            End Function).ToList()

                                    If matchingHyperlinks.Count <> 1 Then
                                        SafeLog(logDiag, "Trusted OOXML baseline sanitization declined because the external hyperlink relationship does not resolve to exactly one worksheet hyperlink: " & archiveEntry.FullName & "#" & idAttribute.Value)
                                        Return False
                                    End If

                                    Dim refAttribute As System.Xml.Linq.XAttribute = matchingHyperlinks(0).Attribute("ref")
                                    If refAttribute Is Nothing OrElse System.String.IsNullOrWhiteSpace(refAttribute.Value) Then
                                        SafeLog(logDiag, "Trusted OOXML baseline sanitization declined because an external hyperlink has no stable cell/range ref: " & archiveEntry.FullName & "#" & idAttribute.Value)
                                        Return False
                                    End If

                                    entry.OwnerPart = ownerPart
                                    entry.HyperlinkRef = refAttribute.Value
                                    matchingHyperlinks(0).Attribute(relationshipIdName).Remove()
                                End If

                                ' Word/PowerPoint (and any non-worksheet) hyperlinks load lazily, so only the external
                                ' relationship is removed and the body r:id is intentionally left in place; the strict
                                ' worker does not enforce body-to-rels referential integrity, so this stays loadable.
                                discovered.Entries.Add(entry)
                                relationship.Remove()
                            Next

                            relationshipDocuments(archiveEntry.FullName) = relationshipDocument
                        Next
                    End Using
                End Using

                If discovered.Entries.Count = 0 Then Return False

                System.IO.Directory.CreateDirectory(System.IO.Path.GetDirectoryName(sanitizedPath))
                System.IO.File.Copy(sourcePath, sanitizedPath, overwrite:=True)
                Using updateStream As New System.IO.FileStream(sanitizedPath, System.IO.FileMode.Open, System.IO.FileAccess.ReadWrite, System.IO.FileShare.None)
                    Using archive As New System.IO.Compression.ZipArchive(updateStream, System.IO.Compression.ZipArchiveMode.Update, leaveOpen:=False)
                        For Each item As System.Collections.Generic.KeyValuePair(Of System.String, System.Xml.Linq.XDocument) In relationshipDocuments
                            ReplaceZipXmlEntry(archive, item.Key, item.Value)
                        Next
                        For Each item As System.Collections.Generic.KeyValuePair(Of System.String, System.Xml.Linq.XDocument) In ownerDocuments
                            ReplaceZipXmlEntry(archive, item.Key, item.Value)
                        Next
                    End Using
                End Using

                baseline = discovered
                SafeLog(logDiag, "Trusted OOXML baseline captured " & discovered.Entries.Count.ToString(System.Globalization.CultureInfo.InvariantCulture) & " pre-existing external hyperlink relationship(s).")
                Return True
            Catch ex As System.Exception
                SafeLog(logDiag, ex.ToString())
                baseline = Nothing
                Try
                    If System.IO.File.Exists(sanitizedPath) Then System.IO.File.Delete(sanitizedPath)
                Catch cleanupEx As System.Exception
                    SafeLog(logDiag, cleanupEx.ToString())
                End Try
                Return False
            End Try
        End Function

        Private Shared Function TryRestoreTrustedXlsxBaselineIntoOutputs(
            outputs As System.Collections.Generic.IReadOnlyList(Of RedInkPythonAgentOutput),
            baseline As TrustedXlsxExternalRelationshipBaseline,
            ByRef failureReason As System.String,
            logDiag As System.Action(Of System.String),
            validationFailure As OutputValidationFailure) As System.Boolean

            failureReason = System.String.Empty
            If baseline Is Nothing OrElse baseline.Entries.Count = 0 OrElse outputs Is Nothing Then Return True

            Dim baselineExtension As System.String = System.IO.Path.GetExtension(If(baseline.OriginalSourcePath, System.String.Empty))
            Dim matchingOutputs As System.Collections.Generic.List(Of RedInkPythonAgentOutput) =
                outputs.Where(
                    Function(output As RedInkPythonAgentOutput)
                        Return output IsNot Nothing AndAlso
                               Not System.String.IsNullOrWhiteSpace(output.FullPath) AndAlso
                               System.String.Equals(System.IO.Path.GetExtension(output.FullPath), baselineExtension, System.StringComparison.OrdinalIgnoreCase)
                    End Function).ToList()

            validationFailure.MatchingOutputCount = matchingOutputs.Count
            If matchingOutputs.Count = 0 Then Return True
            If matchingOutputs.Count > 1 Then
                If baseline.AllowSafeHyperlinks AndAlso Not baseline.Entries.Any(Function(entry) entry.Placeholder IsNot Nothing) Then
                    matchingOutputs = matchingOutputs.Where(Function(item) System.String.Equals(System.IO.Path.GetFileName(item.FullPath),
                        System.IO.Path.GetFileName(baseline.OriginalSourcePath), System.StringComparison.OrdinalIgnoreCase)).ToList()
                    If matchingOutputs.Count <> 1 Then
                        SafeLog(logDiag, "No unique same-name Office output for baseline restoration.")
                        Return True
                    End If
                End If
            End If
            If matchingOutputs.Count <> 1 Then
                validationFailure.CheckCode = "BASELINE_OUTPUT_AMBIGUOUS"
                failureReason = "Trusted OOXML baseline restoration is ambiguous because the Python run produced more than one matching Office output."
                Return False
            End If

            For Each output As RedInkPythonAgentOutput In matchingOutputs
                For outputIndex As System.Int32 = 0 To outputs.Count - 1
                    If System.Object.ReferenceEquals(outputs(outputIndex), output) Then
                        validationFailure.OutputIndex = outputIndex
                        Exit For
                    End If
                Next
                If Not TryRestoreTrustedXlsxBaseline(output.FullPath, baseline, failureReason, logDiag, validationFailure) Then Return False
                Try
                    Dim information As New System.IO.FileInfo(output.FullPath)
                    output.Size = information.Length
                    output.Sha256 = ComputeFileSha256Hex(output.FullPath)
                Catch ex As System.Exception
                    validationFailure.CheckCode = "BASELINE_OUTPUT_READBACK_FAILED"
                    failureReason = "Restored OOXML output could not be re-read for size and hash validation."
                    SafeLog(logDiag, ex.ToString())
                    Return False
                End Try
                SafeLog(logDiag, "python_execute restored trusted XLSX baseline hyperlinks after worker validation: " & output.RelativePath)
            Next

            Return True
        End Function

        Private Shared Function TryRestoreTrustedXlsxBaseline(
            outputPath As System.String,
            baseline As TrustedXlsxExternalRelationshipBaseline,
            ByRef failureReason As System.String,
            logDiag As System.Action(Of System.String),
            validationFailure As OutputValidationFailure) As System.Boolean

            failureReason = System.String.Empty
            Try
                Dim relationshipDocuments As New System.Collections.Generic.Dictionary(Of System.String, System.Xml.Linq.XDocument)(System.StringComparer.OrdinalIgnoreCase)
                Dim ownerDocuments As New System.Collections.Generic.Dictionary(Of System.String, System.Xml.Linq.XDocument)(System.StringComparer.OrdinalIgnoreCase)

                Using input As New System.IO.FileStream(outputPath, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.Read)
                    Using archive As New System.IO.Compression.ZipArchive(input, System.IO.Compression.ZipArchiveMode.Read, leaveOpen:=False)
                        For Each baselineEntry As TrustedXlsxExternalRelationshipBaselineEntry In baseline.Entries
                            Dim relationshipDocument As System.Xml.Linq.XDocument = Nothing
                            If Not relationshipDocuments.TryGetValue(baselineEntry.RelationshipPart, relationshipDocument) Then
                                Dim relationshipArchiveEntry As System.IO.Compression.ZipArchiveEntry = archive.GetEntry(baselineEntry.RelationshipPart)
                                If relationshipArchiveEntry Is Nothing Then
                                    relationshipDocument = New System.Xml.Linq.XDocument(
                                        New System.Xml.Linq.XElement(System.Xml.Linq.XName.Get("Relationships", PackageRelationshipsNamespace)))
                                Else
                                    Using relationshipStream As System.IO.Stream = relationshipArchiveEntry.Open()
                                        relationshipDocument = System.Xml.Linq.XDocument.Load(relationshipStream, System.Xml.Linq.LoadOptions.PreserveWhitespace)
                                    End Using
                                End If
                                relationshipDocuments(baselineEntry.RelationshipPart) = relationshipDocument
                            End If

                            If baseline.AllowSafeHyperlinks Then
                                If baselineEntry.Placeholder IsNot Nothing Then
                                    Dim matches = relationshipDocument.Descendants(System.Xml.Linq.XName.Get("Relationship", PackageRelationshipsNamespace)).
                                        Where(Function(rel) CStr(rel.Attribute("Target")) = baselineEntry.Placeholder AndAlso
                                              CStr(rel.Attribute("Id")) = baselineEntry.RelationshipId AndAlso
                                              CStr(rel.Attribute("Type")) = baselineEntry.RelationshipType AndAlso
                                              CStr(rel.Attribute("TargetMode")) = baselineEntry.TargetMode).ToList()
                                    If matches.Count <> 1 Then
                                        validationFailure.CheckCode = "BASELINE_RELATIONSHIP_ID_CONFLICT"
                                        failureReason = "The masked original hyperlink could not be matched uniquely."
                                        Return False
                                    End If
                                    matches(0).SetAttributeValue("Target", baselineEntry.Target)
                                End If
                                Continue For
                            End If

                            Dim isWorksheetAnchored As System.Boolean = Not System.String.IsNullOrWhiteSpace(baselineEntry.HyperlinkRef)

                            If isWorksheetAnchored Then
                                Dim restoredRelationshipId As System.String = AllocateUniqueRelationshipId(
                                    relationshipDocument,
                                    baselineEntry.RelationshipId)

                                Dim ownerDocument As System.Xml.Linq.XDocument = Nothing
                                If Not ownerDocuments.TryGetValue(baselineEntry.OwnerPart, ownerDocument) Then
                                    Dim ownerArchiveEntry As System.IO.Compression.ZipArchiveEntry = archive.GetEntry(baselineEntry.OwnerPart)
                                    If ownerArchiveEntry Is Nothing Then
                                        validationFailure.CheckCode = "BASELINE_OWNER_PART_MISSING"
                                        failureReason = "Trusted OOXML baseline restoration could not find the original worksheet part in the Python output: " & baselineEntry.OwnerPart
                                        Return False
                                    End If
                                    Using ownerStream As System.IO.Stream = ownerArchiveEntry.Open()
                                        ownerDocument = System.Xml.Linq.XDocument.Load(ownerStream, System.Xml.Linq.LoadOptions.PreserveWhitespace)
                                    End Using
                                    ownerDocuments(baselineEntry.OwnerPart) = ownerDocument
                                End If

                                Dim relationshipIdName As System.Xml.Linq.XName = System.Xml.Linq.XName.Get("id", OfficeRelationshipsNamespace)
                                Dim matchingHyperlinks As System.Collections.Generic.List(Of System.Xml.Linq.XElement) =
                                    ownerDocument.Descendants().Where(
                                        Function(element As System.Xml.Linq.XElement)
                                            If Not System.String.Equals(element.Name.LocalName, "hyperlink", System.StringComparison.Ordinal) Then Return False
                                            Dim refAttribute As System.Xml.Linq.XAttribute = element.Attribute("ref")
                                            Return refAttribute IsNot Nothing AndAlso
                                                   System.String.Equals(refAttribute.Value, baselineEntry.HyperlinkRef, System.StringComparison.Ordinal)
                                        End Function).ToList()
                                If matchingHyperlinks.Count <> 1 Then
                                    validationFailure.CheckCode = "BASELINE_ANCHOR_NOT_UNIQUE"
                                    failureReason = "Trusted OOXML baseline restoration could not uniquely locate the original hyperlink ref in the Python output: " & baselineEntry.OwnerPart & "!" & baselineEntry.HyperlinkRef
                                    Return False
                                End If

                                Dim existingIdAttribute As System.Xml.Linq.XAttribute = matchingHyperlinks(0).Attribute(relationshipIdName)
                                If existingIdAttribute IsNot Nothing Then
                                    validationFailure.CheckCode = "BASELINE_ANCHOR_RELATIONSHIP_CONFLICT"
                                    failureReason = "Trusted OOXML baseline restoration found a Python-created relationship id on an original external hyperlink: " & baselineEntry.OwnerPart & "!" & baselineEntry.HyperlinkRef
                                    Return False
                                End If

                                matchingHyperlinks(0).Add(New System.Xml.Linq.XAttribute(relationshipIdName, restoredRelationshipId))
                                Dim restoredRelationship As System.Xml.Linq.XElement =
                                    System.Xml.Linq.XElement.Parse(baselineEntry.RelationshipXml, System.Xml.Linq.LoadOptions.PreserveWhitespace)
                                restoredRelationship.SetAttributeValue("Id", restoredRelationshipId)
                                relationshipDocument.Root.Add(restoredRelationship)
                            Else
                                ' Word/PowerPoint keep their original body r:id, so the relationship is restored under
                                ' its exact original Id. A surviving relationship on that same Id means the Python output
                                ' introduced its own relationship there, which must fail closed.
                                Dim existingRelationship As System.Xml.Linq.XElement =
                                    relationshipDocument.Descendants().FirstOrDefault(
                                        Function(element As System.Xml.Linq.XElement)
                                            If Not System.String.Equals(element.Name.LocalName, "Relationship", System.StringComparison.Ordinal) Then Return False
                                            Dim idAttribute As System.Xml.Linq.XAttribute = element.Attribute("Id")
                                            Return idAttribute IsNot Nothing AndAlso
                                                   System.String.Equals(idAttribute.Value, baselineEntry.RelationshipId, System.StringComparison.Ordinal)
                                        End Function)
                                If existingRelationship IsNot Nothing Then
                                    validationFailure.CheckCode = "BASELINE_RELATIONSHIP_ID_CONFLICT"
                                    failureReason = "Trusted OOXML baseline restoration found a conflicting relationship id in the Python output: " & baselineEntry.RelationshipPart & "#" & baselineEntry.RelationshipId
                                    Return False
                                End If

                                Dim restoredRelationship As System.Xml.Linq.XElement =
                                    System.Xml.Linq.XElement.Parse(baselineEntry.RelationshipXml, System.Xml.Linq.LoadOptions.PreserveWhitespace)
                                restoredRelationship.SetAttributeValue("Id", baselineEntry.RelationshipId)
                                relationshipDocument.Root.Add(restoredRelationship)
                            End If
                        Next
                    End Using
                End Using

                Using updateStream As New System.IO.FileStream(outputPath, System.IO.FileMode.Open, System.IO.FileAccess.ReadWrite, System.IO.FileShare.None)
                    Using archive As New System.IO.Compression.ZipArchive(updateStream, System.IO.Compression.ZipArchiveMode.Update, leaveOpen:=False)
                        For Each item As System.Collections.Generic.KeyValuePair(Of System.String, System.Xml.Linq.XDocument) In relationshipDocuments
                            ReplaceZipXmlEntry(archive, item.Key, item.Value)
                        Next
                        For Each item As System.Collections.Generic.KeyValuePair(Of System.String, System.Xml.Linq.XDocument) In ownerDocuments
                            ReplaceZipXmlEntry(archive, item.Key, item.Value)
                        Next
                    End Using
                End Using

                If Not VerifyTrustedXlsxBaseline(outputPath, baseline, failureReason, validationFailure) Then Return False
                Return True
            Catch ex As System.Exception
                SafeLog(logDiag, ex.ToString())
                validationFailure.CheckCode = "BASELINE_RESTORATION_EXCEPTION"
                failureReason = "Trusted OOXML baseline restoration raised a host-side exception."
                Return False
            End Try
        End Function

        Private Shared Function VerifyTrustedXlsxBaseline(
            outputPath As System.String,
            baseline As TrustedXlsxExternalRelationshipBaseline,
            ByRef failureReason As System.String,
            validationFailure As OutputValidationFailure) As System.Boolean

            failureReason = System.String.Empty
            Dim expectedKeys As New System.Collections.Generic.List(Of System.String)()
            For Each entry As TrustedXlsxExternalRelationshipBaselineEntry In baseline.Entries
                expectedKeys.Add(TrustedRelationshipSemanticKey(
                    entry.RelationshipPart,
                    entry.RelationshipType,
                    entry.Target,
                    entry.TargetMode))
            Next

            Dim actualKeys As New System.Collections.Generic.List(Of System.String)()
            Using input As New System.IO.FileStream(outputPath, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.Read)
                Using archive As New System.IO.Compression.ZipArchive(input, System.IO.Compression.ZipArchiveMode.Read, leaveOpen:=False)
                    For Each archiveEntry As System.IO.Compression.ZipArchiveEntry In archive.Entries
                        If Not archiveEntry.FullName.EndsWith(".rels", System.StringComparison.OrdinalIgnoreCase) Then Continue For

                        Dim relationshipDocument As System.Xml.Linq.XDocument
                        Using entryStream As System.IO.Stream = archiveEntry.Open()
                            relationshipDocument = System.Xml.Linq.XDocument.Load(entryStream)
                        End Using

                        For Each relationship As System.Xml.Linq.XElement In relationshipDocument.Descendants().Where(Function(element As System.Xml.Linq.XElement) element.Name.LocalName = "Relationship")
                            Dim modeAttribute As System.Xml.Linq.XAttribute = relationship.Attribute("TargetMode")
                            If modeAttribute Is Nothing OrElse Not System.String.Equals(modeAttribute.Value, "External", System.StringComparison.OrdinalIgnoreCase) Then Continue For

                            Dim typeAttribute As System.Xml.Linq.XAttribute = relationship.Attribute("Type")
                            Dim targetAttribute As System.Xml.Linq.XAttribute = relationship.Attribute("Target")
                            If typeAttribute Is Nothing OrElse targetAttribute Is Nothing Then
                                validationFailure.CheckCode = "BASELINE_EXTERNAL_RELATIONSHIP_INCOMPLETE"
                                failureReason = "Restored OOXML contains an incomplete external relationship."
                                Return False
                            End If

                            Dim actualKey As System.String = TrustedRelationshipSemanticKey(
                                archiveEntry.FullName,
                                typeAttribute.Value,
                                targetAttribute.Value,
                                modeAttribute.Value)
                            If baseline.AllowSafeHyperlinks AndAlso IsSafeWebHyperlink(typeAttribute.Value, targetAttribute.Value) Then
                                expectedKeys.Remove(actualKey)
                            Else
                                actualKeys.Add(actualKey)
                            End If
                        Next
                    Next
                End Using
            End Using

            expectedKeys.Sort(System.StringComparer.Ordinal)
            actualKeys.Sort(System.StringComparer.Ordinal)
            If expectedKeys.Count <> actualKeys.Count Then
                validationFailure.CheckCode = "BASELINE_EXTERNAL_RELATIONSHIP_SET_MISMATCH"
                failureReason = "Restored OOXML external hyperlink set differs from the exact trusted input baseline."
                Return False
            End If
            For index As System.Int32 = 0 To expectedKeys.Count - 1
                If Not System.String.Equals(expectedKeys(index), actualKeys(index), System.StringComparison.Ordinal) Then
                    validationFailure.CheckCode = "BASELINE_EXTERNAL_RELATIONSHIP_SET_MISMATCH"
                    failureReason = "Restored OOXML external hyperlink set differs from the exact trusted input baseline."
                    Return False
                End If
            Next
            Return True
        End Function

        Private Shared Function IsSafeWebHyperlink(kind As System.String, target As System.String) As System.Boolean
            If Not kind.EndsWith("/hyperlink", System.StringComparison.Ordinal) OrElse target.Length > 2048 OrElse
               target <> target.Trim() OrElse target.Contains("\") OrElse target.Any(Function(ch) System.Char.IsControl(ch)) Then Return False
            Dim uri As System.Uri = Nothing
            If Not System.Uri.TryCreate(target, System.UriKind.Absolute, uri) Then Return False
            If uri.Scheme = "mailto" Then Return target.Split("?"c, "#"c)(0).Substring(7).Contains("@")
            Return (uri.Scheme = "http" OrElse uri.Scheme = "https") AndAlso uri.Host.Length > 0 AndAlso
                   Not uri.Host.StartsWith(".", System.StringComparison.Ordinal)
        End Function

        Private Shared Function TrustedRelationshipSemanticKey(
            relationshipPart As System.String,
            relationshipType As System.String,
            target As System.String,
            targetMode As System.String) As System.String

            Return relationshipPart & System.Convert.ToChar(0) & relationshipType & System.Convert.ToChar(0) & target & System.Convert.ToChar(0) & targetMode
        End Function

        Private Shared Function AllocateUniqueRelationshipId(
            relationshipDocument As System.Xml.Linq.XDocument,
            preferredId As System.String) As System.String

            Dim usedIds As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.Ordinal)
            If relationshipDocument IsNot Nothing Then
                For Each relationship As System.Xml.Linq.XElement In relationshipDocument.Descendants().Where(Function(element As System.Xml.Linq.XElement) element.Name.LocalName = "Relationship")
                    Dim idAttribute As System.Xml.Linq.XAttribute = relationship.Attribute("Id")
                    If idAttribute IsNot Nothing AndAlso Not System.String.IsNullOrWhiteSpace(idAttribute.Value) Then usedIds.Add(idAttribute.Value)
                Next
            End If

            If Not System.String.IsNullOrWhiteSpace(preferredId) AndAlso Not usedIds.Contains(preferredId) Then Return preferredId

            Dim index As System.Int32 = 1
            Do
                Dim candidate As System.String = "rId" & index.ToString(System.Globalization.CultureInfo.InvariantCulture)
                If Not usedIds.Contains(candidate) Then Return candidate
                index += 1
            Loop
        End Function

        Private Shared Function RelationshipPartToOwnerPart(relationshipPart As System.String) As System.String
            If System.String.IsNullOrWhiteSpace(relationshipPart) Then Return System.String.Empty
            Dim normalized As System.String = relationshipPart.Replace("\"c, "/"c)
            Dim marker As System.String = "/_rels/"
            Dim markerIndex As System.Int32 = normalized.LastIndexOf(marker, System.StringComparison.OrdinalIgnoreCase)
            If markerIndex < 0 OrElse Not normalized.EndsWith(".rels", System.StringComparison.OrdinalIgnoreCase) Then Return System.String.Empty
            Return normalized.Substring(0, markerIndex + 1) & normalized.Substring(markerIndex + marker.Length, normalized.Length - (markerIndex + marker.Length) - 5)
        End Function

        Private Shared Sub ReplaceZipXmlEntry(
            archive As System.IO.Compression.ZipArchive,
            entryName As System.String,
            document As System.Xml.Linq.XDocument)

            Dim existing As System.IO.Compression.ZipArchiveEntry = archive.GetEntry(entryName)
            If existing IsNot Nothing Then existing.Delete()
            Dim replacement As System.IO.Compression.ZipArchiveEntry = archive.CreateEntry(entryName, System.IO.Compression.CompressionLevel.Optimal)
            Using output As System.IO.Stream = replacement.Open()
                Using writer As System.Xml.XmlWriter = System.Xml.XmlWriter.Create(output, New System.Xml.XmlWriterSettings() With {
                    .Encoding = New System.Text.UTF8Encoding(False),
                    .Indent = False,
                    .OmitXmlDeclaration = False,
                    .CloseOutput = False
                })
                    document.Save(writer)
                End Using
            End Using
        End Sub

        Private Shared Function ComputeFileSha256Hex(fullPath As System.String) As System.String
            Using stream As New System.IO.FileStream(fullPath, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.Read)
                Using sha As System.Security.Cryptography.SHA256 = System.Security.Cryptography.SHA256.Create()
                    Dim hashBytes As System.Byte() = sha.ComputeHash(stream)
                    Dim builder As New System.Text.StringBuilder(hashBytes.Length * 2)
                    For Each value As System.Byte In hashBytes
                        builder.Append(value.ToString("x2", System.Globalization.CultureInfo.InvariantCulture))
                    Next
                    Return builder.ToString()
                End Using
            End Using
        End Function

        Private Shared Function ValidatePublishedOutput(output As RedInkPythonAgentOutput, expectedResultsRoot As System.String, logDiag As System.Action(Of System.String)) As System.Boolean
            If output Is Nothing Then Return False
            Dim relative As System.String = If(output.RelativePath, System.String.Empty)
            If relative.Length = 0 Then
                SafeLog(logDiag, "Rejected python_execute output with an empty relative path.")
                Return False
            End If
            If System.IO.Path.IsPathRooted(relative) Then
                SafeLog(logDiag, "Rejected rooted python_execute output path: " & relative)
                Return False
            End If
            For Each part As System.String In relative.Replace("\"c, "/"c).Split("/"c)
                If part = "." OrElse part = ".." Then
                    SafeLog(logDiag, "Rejected python_execute output path with relative navigation: " & relative)
                    Return False
                End If
            Next
            Dim fullPath As System.String
            Try
                fullPath = System.IO.Path.GetFullPath(output.FullPath)
            Catch ex As System.Exception
                SafeLog(logDiag, ex.ToString())
                Return False
            End Try
            Dim containmentPrefix As System.String = expectedResultsRoot.TrimEnd(System.IO.Path.DirectorySeparatorChar, System.IO.Path.AltDirectorySeparatorChar) & System.IO.Path.DirectorySeparatorChar
            If Not fullPath.StartsWith(containmentPrefix, System.StringComparison.OrdinalIgnoreCase) Then
                SafeLog(logDiag, "Rejected python_execute output outside the results directory: " & fullPath)
                Return False
            End If
            Dim information As System.IO.FileInfo
            Try
                information = New System.IO.FileInfo(fullPath)
            Catch ex As System.Exception
                SafeLog(logDiag, ex.ToString())
                Return False
            End Try
            If Not information.Exists Then
                SafeLog(logDiag, "python_execute output file is missing: " & fullPath)
                Return False
            End If
            If (information.Attributes And System.IO.FileAttributes.Directory) = System.IO.FileAttributes.Directory OrElse
               (information.Attributes And System.IO.FileAttributes.ReparsePoint) = System.IO.FileAttributes.ReparsePoint Then
                SafeLog(logDiag, "python_execute output is not a regular file: " & fullPath)
                Return False
            End If
            If information.Length <> output.Size Then
                SafeLog(logDiag, "python_execute output size mismatch: " & fullPath)
                Return False
            End If
            If Not VerifyFileSha256(fullPath, output.Sha256, logDiag) Then
                SafeLog(logDiag, "python_execute output SHA-256 mismatch: " & fullPath)
                Return False
            End If
            output.PublishedSubPath = fullPath.Substring(containmentPrefix.Length).Replace(System.IO.Path.DirectorySeparatorChar, "/"c)
            Return True
        End Function

        Private Shared Function VerifyFileSha256(fullPath As System.String, expectedHex As System.String, logDiag As System.Action(Of System.String)) As System.Boolean
            If System.String.IsNullOrWhiteSpace(expectedHex) Then Return False
            Try
                Using stream As New System.IO.FileStream(fullPath, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.Read)
                    Using sha As System.Security.Cryptography.SHA256 = System.Security.Cryptography.SHA256.Create()
                        Dim hashBytes As System.Byte() = sha.ComputeHash(stream)
                        Dim builder As New System.Text.StringBuilder(hashBytes.Length * 2)
                        For Each value As System.Byte In hashBytes
                            builder.Append(value.ToString("x2", System.Globalization.CultureInfo.InvariantCulture))
                        Next
                        Return System.String.Equals(builder.ToString(), expectedHex.Trim(), System.StringComparison.OrdinalIgnoreCase)
                    End Using
                End Using
            Catch ex As System.Exception
                SafeLog(logDiag, ex.ToString())
                Return False
            End Try
        End Function

        Private Shared Sub RetainDiagnosticsBestEffort(callRoot As System.String, baseRoot As System.String, logDiag As System.Action(Of System.String))
            Try
                If System.String.IsNullOrWhiteSpace(callRoot) OrElse Not System.IO.Directory.Exists(callRoot) Then Return
                Dim diagnosticsRoot As System.String = System.IO.Path.Combine(System.IO.Path.GetFullPath(System.Environment.ExpandEnvironmentVariables(baseRoot)), "diagnostics")
                System.IO.Directory.CreateDirectory(diagnosticsRoot)
                PruneDiagnostics(diagnosticsRoot, 20, logDiag)
                Dim target As System.String = System.IO.Path.Combine(diagnosticsRoot, System.DateTime.UtcNow.ToString("yyyyMMdd'T'HHmmss'Z'", System.Globalization.CultureInfo.InvariantCulture) & "_" & System.Guid.NewGuid().ToString("N"))
                System.IO.Directory.CreateDirectory(target)
                Dim responsePath As System.String = System.IO.Path.Combine(callRoot, "response.json")
                If System.IO.File.Exists(responsePath) Then
                    CopyFileSharedRead(responsePath, System.IO.Path.Combine(target, "response.json"), logDiag)
                End If
                For Each logPath As System.String In System.IO.Directory.EnumerateFiles(callRoot, "*.log", System.IO.SearchOption.AllDirectories)
                    CopyFileSharedRead(logPath, System.IO.Path.Combine(target, System.IO.Path.GetFileName(logPath)), logDiag)
                Next
                SafeLog(logDiag, "python_execute diagnostics retained under: " & target)
            Catch ex As System.Exception
                SafeLog(logDiag, ex.ToString())
            End Try
        End Sub

        Private Shared Sub CopyFileSharedRead(sourcePath As System.String, destinationPath As System.String, logDiag As System.Action(Of System.String))
            Try
                Using source As New System.IO.FileStream(sourcePath, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.ReadWrite Or System.IO.FileShare.Delete)
                    Using destination As New System.IO.FileStream(destinationPath, System.IO.FileMode.Create, System.IO.FileAccess.Write, System.IO.FileShare.None)
                        source.CopyTo(destination)
                    End Using
                End Using
            Catch ex As System.Exception
                SafeLog(logDiag, ex.ToString())
            End Try
        End Sub

        Private Shared Sub PruneDiagnostics(diagnosticsRoot As System.String, maximumEntries As System.Int32, logDiag As System.Action(Of System.String))
            Try
                Dim directories As New System.Collections.Generic.List(Of System.String)(System.IO.Directory.EnumerateDirectories(diagnosticsRoot))
                If directories.Count < maximumEntries Then Return
                directories.Sort(Function(a, b) System.IO.Directory.GetCreationTimeUtc(a).CompareTo(System.IO.Directory.GetCreationTimeUtc(b)))
                Dim removeCount As System.Int32 = directories.Count - maximumEntries + 1
                For index As System.Int32 = 0 To removeCount - 1
                    DeleteDirectoryBestEffort(directories(index), logDiag)
                Next
            Catch ex As System.Exception
                SafeLog(logDiag, ex.ToString())
            End Try
        End Sub

        Private Shared Function CreateLimits(options As PythonExecuteToolCoreOptions, executeSeconds As System.Int32) As RedInkPythonAgentLimits
            Dim startupSeconds As System.Int32 = System.Math.Max(1, options.StartupWallTimeSeconds)
            Dim inactivitySeconds As System.Int32 = System.Math.Min(executeSeconds, System.Math.Max(1, options.ExecutionInactivitySeconds))
            Dim validatorSeconds As System.Int32 = System.Math.Max(1, options.ValidatorWallTimeSeconds)
            Dim cleanupMarginSeconds As System.Int32 = System.Math.Max(0, options.OverallCleanupMarginSeconds)
            Dim overallSeconds As System.Int32 = startupSeconds + executeSeconds + validatorSeconds + cleanupMarginSeconds
            Dim operations As New System.Collections.Generic.List(Of System.String)()
            If options.HostServiceHandler IsNot Nothing Then
                For Each operation As System.String In options.AllowedOperations
                    operations.Add(operation)
                Next
            End If
            Return New RedInkPythonAgentLimits() With {
            .OverallWallTimeSeconds = overallSeconds,
            .StartupWallTimeSeconds = startupSeconds,
            .ExecuteWallTimeSeconds = executeSeconds,
            .ExecutionInactivitySeconds = inactivitySeconds,
            .ValidatorWallTimeSeconds = validatorSeconds,
            .MemoryMiB = options.MemoryMiB,
            .MaxOutputBytes = options.MaximumOutputBytes,
            .MaxOutputFiles = options.MaximumOutputFiles,
            .MaxWorkingBytes = options.MaximumWorkingBytes,
            .MaxWorkingFiles = options.MaximumWorkingFiles,
            .MaxResultBytes = options.MaximumResultBytes,
            .MaxResultJsonDepth = options.MaximumResultJsonDepth,
            .MaxResultJsonNodes = options.MaximumResultJsonNodes,
            .AllowedOperations = operations,
            .MaximumCalls = If(operations.Count = 0, 0, options.MaximumHostCalls),
            .MaximumConcurrentCalls = If(operations.Count = 0, 0, options.MaximumConcurrentHostCalls),
            .MaximumRequestBytes = options.MaximumHostRequestBytes,
            .MaximumResponseBytes = options.MaximumHostResponseBytes,
            .DefaultCallTimeoutSeconds = options.DefaultHostCallTimeoutSeconds,
            .MaximumCallTimeoutSeconds = options.MaximumHostCallTimeoutSeconds
        }
        End Function

        Private Shared Function CreateResultFromRun(runResult As RedInkPythonAgentRunResult, durationMilliseconds As System.Int64) As PythonExecuteToolCoreResult
            Dim success As System.Boolean = System.String.Equals(runResult.Status, "success", System.StringComparison.Ordinal)
            Dim code As System.String = If(runResult.Error Is Nothing, System.String.Empty, runResult.Error.Code)
            Dim payload As New Newtonsoft.Json.Linq.JObject(
            New Newtonsoft.Json.Linq.JProperty("status", runResult.Status),
            New Newtonsoft.Json.Linq.JProperty("exit_code", runResult.ExitCode),
            New Newtonsoft.Json.Linq.JProperty("duration_ms", durationMilliseconds),
            New Newtonsoft.Json.Linq.JProperty("diagnostic_id", runResult.DiagnosticId.ToString("D")),
            New Newtonsoft.Json.Linq.JProperty("human_log_available", runResult.HumanLogAvailable))
            If runResult.Result IsNot Nothing Then
                payload.Add("result", New Newtonsoft.Json.Linq.JObject(
                New Newtonsoft.Json.Linq.JProperty("kind", runResult.Result.Kind),
                New Newtonsoft.Json.Linq.JProperty("value", runResult.Result.Value.DeepClone())))
            Else
                payload.Add("result", Newtonsoft.Json.Linq.JValue.CreateNull())
            End If
            Dim outputs As New Newtonsoft.Json.Linq.JArray()
            For Each output As RedInkPythonAgentOutput In runResult.Outputs
                outputs.Add(New Newtonsoft.Json.Linq.JObject(
                New Newtonsoft.Json.Linq.JProperty("name", output.RelativePath),
                New Newtonsoft.Json.Linq.JProperty("media_type", output.MediaType),
                New Newtonsoft.Json.Linq.JProperty("bytes", output.Size),
                New Newtonsoft.Json.Linq.JProperty("sha256", output.Sha256)))
            Next
            payload.Add("output_files", outputs)
            If runResult.Error IsNot Nothing Then
                payload.Add("error", CreateSafeErrorJson(runResult.Error))
            Else
                payload.Add("error", Newtonsoft.Json.Linq.JValue.CreateNull())
            End If
            Return New PythonExecuteToolCoreResult() With {
            .Payload = payload.ToString(Newtonsoft.Json.Formatting.None),
            .Success = success,
            .Status = runResult.Status,
            .ErrorCode = code,
            .ErrorMessage = If(success, System.String.Empty, FriendlyMessage(code, runResult.Status)),
            .ExitCode = runResult.ExitCode,
            .DurationMilliseconds = durationMilliseconds,
            .DiagnosticId = runResult.DiagnosticId,
            .HumanLogAvailable = runResult.HumanLogAvailable,
            .RunResult = runResult
        }
        End Function

        Private Shared Function CreateSafeErrorJson(errorValue As RedInkPythonAgentSafeError) As Newtonsoft.Json.Linq.JObject
            Dim sourceToken As Newtonsoft.Json.Linq.JToken = Newtonsoft.Json.Linq.JValue.CreateNull()
            If errorValue.Source IsNot Nothing Then
                sourceToken = New Newtonsoft.Json.Linq.JObject(
                New Newtonsoft.Json.Linq.JProperty("file", errorValue.Source.File),
                New Newtonsoft.Json.Linq.JProperty("line", errorValue.Source.Line),
                New Newtonsoft.Json.Linq.JProperty("column", If(errorValue.Source.Column.HasValue, New Newtonsoft.Json.Linq.JValue(errorValue.Source.Column.Value), Newtonsoft.Json.Linq.JValue.CreateNull())),
                New Newtonsoft.Json.Linq.JProperty("function", If(errorValue.Source.Function Is Nothing, Newtonsoft.Json.Linq.JValue.CreateNull(), New Newtonsoft.Json.Linq.JValue(errorValue.Source.Function))),
                New Newtonsoft.Json.Linq.JProperty("symbol", If(errorValue.Source.Symbol Is Nothing, Newtonsoft.Json.Linq.JValue.CreateNull(), New Newtonsoft.Json.Linq.JValue(errorValue.Source.Symbol))))
            End If
            Dim stack As New Newtonsoft.Json.Linq.JArray()
            For Each frame As RedInkPythonAgentSafeStackFrame In errorValue.Stack
                stack.Add(New Newtonsoft.Json.Linq.JObject(
                New Newtonsoft.Json.Linq.JProperty("file", frame.File),
                New Newtonsoft.Json.Linq.JProperty("line", frame.Line),
                New Newtonsoft.Json.Linq.JProperty("function", If(frame.Function Is Nothing, Newtonsoft.Json.Linq.JValue.CreateNull(), New Newtonsoft.Json.Linq.JValue(frame.Function)))))
            Next
            Dim json As New Newtonsoft.Json.Linq.JObject(
            New Newtonsoft.Json.Linq.JProperty("code", errorValue.Code),
            New Newtonsoft.Json.Linq.JProperty("phase", errorValue.Phase),
            New Newtonsoft.Json.Linq.JProperty("retryable", errorValue.Retryable),
            New Newtonsoft.Json.Linq.JProperty("source", sourceToken),
            New Newtonsoft.Json.Linq.JProperty("host_operation", If(errorValue.HostOperation Is Nothing, Newtonsoft.Json.Linq.JValue.CreateNull(), New Newtonsoft.Json.Linq.JValue(errorValue.HostOperation))),
            New Newtonsoft.Json.Linq.JProperty("limit", If(errorValue.Limit.HasValue, New Newtonsoft.Json.Linq.JValue(errorValue.Limit.Value), Newtonsoft.Json.Linq.JValue.CreateNull())),
            New Newtonsoft.Json.Linq.JProperty("observed", If(errorValue.Observed.HasValue, New Newtonsoft.Json.Linq.JValue(errorValue.Observed.Value), Newtonsoft.Json.Linq.JValue.CreateNull())),
            New Newtonsoft.Json.Linq.JProperty("exceptionType", If(errorValue.ExceptionType Is Nothing, Newtonsoft.Json.Linq.JValue.CreateNull(), New Newtonsoft.Json.Linq.JValue(errorValue.ExceptionType))),
            New Newtonsoft.Json.Linq.JProperty("objectType", If(errorValue.ObjectType Is Nothing, Newtonsoft.Json.Linq.JValue.CreateNull(), New Newtonsoft.Json.Linq.JValue(errorValue.ObjectType))),
            New Newtonsoft.Json.Linq.JProperty("missingAttribute", If(errorValue.MissingAttribute Is Nothing, Newtonsoft.Json.Linq.JValue.CreateNull(), New Newtonsoft.Json.Linq.JValue(errorValue.MissingAttribute))),
            New Newtonsoft.Json.Linq.JProperty("message", If(errorValue.Message Is Nothing, Newtonsoft.Json.Linq.JValue.CreateNull(), New Newtonsoft.Json.Linq.JValue(errorValue.Message))),
            New Newtonsoft.Json.Linq.JProperty("stack", stack))
            If errorValue.Detail IsNot Nothing Then json("detail") = errorValue.Detail
            If errorValue.Hint IsNot Nothing Then json("hint") = errorValue.Hint
            If errorValue.Reason IsNot Nothing Then json("reason") = errorValue.Reason
            If errorValue.FailedFile IsNot Nothing Then json("file") = errorValue.FailedFile
            Return json
        End Function

        Private Shared Function CreateOutputValidationFailureResult(
            runResult As RedInkPythonAgentRunResult,
            durationMilliseconds As System.Int64,
            validationFailure As OutputValidationFailure) As PythonExecuteToolCoreResult

            Dim reason As System.String
            Dim remediation As System.String
            Select Case validationFailure.CheckCode
                Case "BASELINE_OUTPUT_AMBIGUOUS"
                    reason = "More than one Office output matches the trusted input baseline."
                    remediation = "The host cannot assign one trusted baseline to several outputs. Produce the intended single modified Office output for this baseline, keeping unrelated requested deliverables in their own valid calls/slots."
                Case "BASELINE_OWNER_PART_MISSING"
                    reason = "An original worksheet part needed to restore a trusted link is missing."
                    remediation = "Modify the staged input without deleting or rebuilding the affected worksheet structure; preserve the original hyperlink anchors. An available native editing tool is an alternative."
                Case "BASELINE_ANCHOR_NOT_UNIQUE"
                    reason = "An original hyperlink anchor is missing or no longer unique."
                    remediation = "Preserve the original worksheet hyperlink anchors while applying the requested content changes. Do not replace them with placeholder data."
                Case "BASELINE_ANCHOR_RELATIONSHIP_CONFLICT", "BASELINE_RELATIONSHIP_ID_CONFLICT"
                    reason = "A generated relationship conflicts with a trusted original hyperlink."
                    remediation = "Preserve the sanitized input structure. Do not recreate or invent external relationships; the host restores the trusted originals."
                Case "BASELINE_EXTERNAL_RELATIONSHIP_INCOMPLETE", "BASELINE_EXTERNAL_RELATIONSHIP_SET_MISMATCH"
                    reason = "The restored external relationships do not match the trusted input baseline."
                    remediation = "Preserve the trusted relationship structure and do not add or remove external targets. Use a permitted alternative editor when this transformation cannot retain it."
                Case "BASELINE_OUTPUT_READBACK_FAILED"
                    reason = "The restored output could not be re-read for final size and hash validation."
                    remediation = "No output is accepted from this attempt. Inspect host diagnostics for a staging/access problem before retrying; changing document content may not resolve it."
                Case Else
                    reason = "The host could not safely restore and verify the trusted Office baseline."
                    remediation = "The exact cause is available only in host diagnostics. Do not repeat an unchanged script, bypass validation or publish placeholder output; use a permitted alternative or report the block."
            End Select
            Dim message As System.String = "Python output validation failed: " & reason
            Dim result As PythonExecuteToolCoreResult = CreateLocalFailure("OUTPUT_VALIDATION_FAILED", "failed", message)
            Dim payload As Newtonsoft.Json.Linq.JObject = Newtonsoft.Json.Linq.JObject.Parse(result.Payload)
            Dim errorPayload As Newtonsoft.Json.Linq.JObject = DirectCast(payload("error"), Newtonsoft.Json.Linq.JObject)
            errorPayload("phase") = "validating"
            errorPayload("message") = message
            errorPayload("validation") = New Newtonsoft.Json.Linq.JObject(
                New Newtonsoft.Json.Linq.JProperty("stage", "host_trusted_ooxml_baseline"),
                New Newtonsoft.Json.Linq.JProperty("check_code", validationFailure.CheckCode),
                New Newtonsoft.Json.Linq.JProperty("output_index", If(validationFailure.OutputIndex < 0,
                    Newtonsoft.Json.Linq.JValue.CreateNull(), New Newtonsoft.Json.Linq.JValue(validationFailure.OutputIndex))),
                New Newtonsoft.Json.Linq.JProperty("output_index_base", 0),
                New Newtonsoft.Json.Linq.JProperty("matching_output_count", validationFailure.MatchingOutputCount),
                New Newtonsoft.Json.Linq.JProperty("required_action", remediation))
            payload("exit_code") = runResult.ExitCode
            payload("duration_ms") = durationMilliseconds
            payload("diagnostic_id") = runResult.DiagnosticId.ToString("D")
            payload("human_log_available") = runResult.HumanLogAvailable
            result.ExitCode = runResult.ExitCode
            result.DurationMilliseconds = durationMilliseconds
            result.DiagnosticId = runResult.DiagnosticId
            result.HumanLogAvailable = runResult.HumanLogAvailable
            result.Payload = payload.ToString(Newtonsoft.Json.Formatting.None)
            ' Remain failed, non-retryable without correction, with no published output_files.
            Return result
        End Function

        Private Shared Function CreateLocalFailure(code As System.String, status As System.String, message As System.String,
                                                   Optional phase As System.String = "initializing") As PythonExecuteToolCoreResult
            Dim diagnosticId As System.Guid = System.Guid.NewGuid()
            Dim payload As New Newtonsoft.Json.Linq.JObject(
            New Newtonsoft.Json.Linq.JProperty("status", status),
            New Newtonsoft.Json.Linq.JProperty("exit_code", 1),
            New Newtonsoft.Json.Linq.JProperty("duration_ms", 0),
            New Newtonsoft.Json.Linq.JProperty("diagnostic_id", diagnosticId.ToString("D")),
            New Newtonsoft.Json.Linq.JProperty("human_log_available", False),
            New Newtonsoft.Json.Linq.JProperty("result", Newtonsoft.Json.Linq.JValue.CreateNull()),
            New Newtonsoft.Json.Linq.JProperty("output_files", New Newtonsoft.Json.Linq.JArray()),
            New Newtonsoft.Json.Linq.JProperty("error", New Newtonsoft.Json.Linq.JObject(
                New Newtonsoft.Json.Linq.JProperty("code", code),
                New Newtonsoft.Json.Linq.JProperty("phase", phase),
                New Newtonsoft.Json.Linq.JProperty("retryable", False),
                New Newtonsoft.Json.Linq.JProperty("source", Newtonsoft.Json.Linq.JValue.CreateNull()),
                New Newtonsoft.Json.Linq.JProperty("host_operation", Newtonsoft.Json.Linq.JValue.CreateNull()),
                New Newtonsoft.Json.Linq.JProperty("limit", Newtonsoft.Json.Linq.JValue.CreateNull()),
                New Newtonsoft.Json.Linq.JProperty("observed", Newtonsoft.Json.Linq.JValue.CreateNull()),
                New Newtonsoft.Json.Linq.JProperty("stack", New Newtonsoft.Json.Linq.JArray()))))
            Return New PythonExecuteToolCoreResult() With {
            .Payload = payload.ToString(Newtonsoft.Json.Formatting.None),
            .Success = False,
            .Status = status,
            .ErrorCode = code,
            .ErrorMessage = message,
            .ExitCode = 1,
            .DurationMilliseconds = 0,
            .DiagnosticId = diagnosticId,
            .HumanLogAvailable = False
        }
        End Function

        Public Shared Function FriendlyMessage(code As System.String, status As System.String) As System.String
            Select Case code
                Case "SESSION_CANCELLED"
                    Return "Operation was cancelled."
                Case "SESSION_TIMEOUT", "WORKER_TIMEOUT", "HOST_CALL_TIMEOUT"
                    Return "Python execution timed out."
                Case "EXECUTABLE_NOT_FOUND", "BROKER_START_FAILED"
                    Return "The secure Python executor is unavailable."
                Case "BROKER_EXITED_WITHOUT_RESPONSE"
                    Return "The secure Python executor stopped without a response."
                Case "BROKER_RESPONSE_INVALID"
                    Return "The secure Python executor returned an invalid response."
                Case "EXECUTABLE_HASH_MISMATCH", "EXECUTABLE_SIGNATURE_INVALID", "EXECUTABLE_SIGNER_MISMATCH"
                    Return "The secure Python executor failed authenticity verification."
                Case "WORKER_MEMORY_LIMIT"
                    Return "Python reached the memory limit. Process the input in smaller parts."
                Case "CONFIGURATION_INVALID", "REQUEST_INVALID"
                    Return "The Python execution request is invalid."
                Case "INPUT_REFERENCE_INVALID"
                    Return "An input reference is invalid: an internal published-result path cannot be used as an input file."
                Case "INPUT_STAGING_PATH_TOO_LONG"
                    Return "The internal Python staging path exceeds the Windows path limit even after host-side compaction. Python was not started. Do not rename or invent input_files aliases; keep exact input references and correct the configured staging root/path environment."
                Case "PYTHON_RESULT_TOO_LARGE"
                    Return "The direct Python result exceeded the configured byte limit; write large content to an output file instead."
                Case "PYTHON_RESULT_TOO_DEEP", "PYTHON_RESULT_TOO_COMPLEX", "PYTHON_RESULT_INVALID"
                    Return "The direct Python result was not valid within the configured JSON limits."
                Case "OUTPUT_VALIDATION_FAILED", "OUTPUT_PUBLICATION_FAILED"
                    Return "Python output validation failed."
                Case "BROKER_HEARTBEAT_LOST", "BROKER_EXITED_WITHOUT_RESPONSE", "BROKER_START_FAILED"
                    Return "The secure Python executor stopped unexpectedly."
                Case Else
                    If System.String.Equals(status, "cancelled", System.StringComparison.Ordinal) Then
                        Return "Operation was cancelled."
                    End If
                    If System.String.Equals(status, "timeout", System.StringComparison.Ordinal) Then
                        Return "Python execution timed out."
                    End If
                    Return "Python execution failed."
            End Select
        End Function

        Private Shared Function ResolveConfigurationRelativeToAssembly(configuration As RedInkPythonAgentConfiguration) As RedInkPythonAgentConfiguration
            If configuration Is Nothing Then
                Throw New RedInkPythonAgentConfigurationException("PythonAgent configuration is required.")
            End If
            Dim executablePath As System.String = configuration.ExecutablePath
            If System.String.IsNullOrWhiteSpace(executablePath) Then
                Throw New RedInkPythonAgentConfigurationException("PythonAgent executable path is required.")
            End If
            executablePath = System.Environment.ExpandEnvironmentVariables(executablePath)
            If Not System.IO.Path.IsPathRooted(executablePath) Then
                Dim assemblyPath As System.String = System.Reflection.Assembly.GetExecutingAssembly().Location
                Dim assemblyDirectory As System.String = System.IO.Path.GetDirectoryName(assemblyPath)
                executablePath = System.IO.Path.Combine(assemblyDirectory, executablePath)
            End If
            Return New RedInkPythonAgentConfiguration() With {
            .executablePath = System.IO.Path.GetFullPath(executablePath),
            .ExpectedSignerOrganization = configuration.ExpectedSignerOrganization,
            .ExpectedSha256 = configuration.ExpectedSha256
        }
        End Function

        Private Shared Sub ValidateOptions(options As PythonExecuteToolCoreOptions)
            If options Is Nothing Then
                Throw New System.ArgumentNullException(NameOf(options))
            End If
            If options.AgentConfiguration Is Nothing Then
                Throw New RedInkPythonAgentConfigurationException("PythonAgent configuration is required.")
            End If
            If System.String.IsNullOrWhiteSpace(options.RootDirectory) Then
                options.RootDirectory = System.IO.Path.Combine(System.Environment.GetFolderPath(System.Environment.SpecialFolder.LocalApplicationData), "RedInk", "PythonAgent")
            End If
            If options.MinimumTimeoutSeconds < 1 OrElse options.MaximumTimeoutSeconds < options.MinimumTimeoutSeconds OrElse options.DefaultTimeoutSeconds < options.MinimumTimeoutSeconds OrElse options.DefaultTimeoutSeconds > options.MaximumTimeoutSeconds Then
                Throw New RedInkPythonAgentConfigurationException("Python execute timeout policy is invalid.")
            End If
            If options.MaximumCodeBytes < 1 OrElse options.MaximumStdinBytes < 0 OrElse options.MaximumInputFiles < 0 OrElse options.MaximumOutputBytes < 1 OrElse options.MaximumOutputFiles < 1 Then
                Throw New RedInkPythonAgentConfigurationException("Python execute size policy is invalid.")
            End If
            If options.MaximumResultBytes < 1L OrElse options.MaximumResultBytes > 134217728L OrElse options.MaximumResultJsonDepth < 1 OrElse options.MaximumResultJsonDepth > 256 OrElse options.MaximumResultJsonNodes < 1 OrElse options.MaximumResultJsonNodes > 4000000 Then
                Throw New RedInkPythonAgentConfigurationException("Python execute result policy is invalid.")
            End If
            If options.AllowedOperations Is Nothing Then Throw New RedInkPythonAgentConfigurationException("Python host-service policy is invalid.")
            Dim seenOperations As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.Ordinal)
            For Each operation As System.String In options.AllowedOperations
                If operation <> "llm.complete" AndAlso operation <> "web.get" AndAlso operation <> "web.search" Then Throw New RedInkPythonAgentConfigurationException("Python host-service operation is invalid.")
                If Not seenOperations.Add(operation) Then Throw New RedInkPythonAgentConfigurationException("Python host-service operations contain duplicates.")
            Next
            If options.MaximumHostCalls < 0 OrElse options.MaximumHostCalls > 100 OrElse options.MaximumConcurrentHostCalls < 0 OrElse options.MaximumConcurrentHostCalls > 4 OrElse options.MaximumConcurrentHostCalls > options.MaximumHostCalls Then
                Throw New RedInkPythonAgentConfigurationException("Python host-service call limits are invalid.")
            End If
            If options.MaximumHostRequestBytes < 1 OrElse options.MaximumHostRequestBytes > 67108864 OrElse options.MaximumHostResponseBytes < 1 OrElse options.MaximumHostResponseBytes > 134217728 Then
                Throw New RedInkPythonAgentConfigurationException("Python host-service size limits are invalid.")
            End If
            If options.DefaultHostCallTimeoutSeconds < 1 OrElse options.MaximumHostCallTimeoutSeconds < options.DefaultHostCallTimeoutSeconds OrElse options.MaximumHostCallTimeoutSeconds > 3600 Then
                Throw New RedInkPythonAgentConfigurationException("Python host-service timeout policy is invalid.")
            End If
        End Sub

        Private Shared Function GetRequiredString(arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object), name As System.String) As System.String
            Dim raw As System.Object = Nothing
            If Not arguments.TryGetValue(name, raw) Then
                Throw New PythonExecuteToolArgumentException("Missing required argument: " & name)
            End If
            Dim value As System.String = TryCast(raw, System.String)
            If System.String.IsNullOrWhiteSpace(value) Then
                Throw New PythonExecuteToolArgumentException("Missing required argument: " & name)
            End If
            Return value
        End Function

        Private Shared Function GetOptionalString(arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object), name As System.String) As System.String
            Dim raw As System.Object = Nothing
            If Not arguments.TryGetValue(name, raw) OrElse raw Is Nothing Then
                Return System.String.Empty
            End If
            Dim value As System.String = TryCast(raw, System.String)
            If value Is Nothing Then
                Throw New PythonExecuteToolArgumentException("Invalid " & name & " value.")
            End If
            Return value
        End Function

        Private Shared Function GetTimeoutSeconds(arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object), defaultValue As System.Int32) As System.Int32
            Dim raw As System.Object = Nothing
            If Not arguments.TryGetValue("timeout_seconds", raw) OrElse raw Is Nothing Then
                Return defaultValue
            End If
            If TypeOf raw Is System.Boolean Then
                Throw New PythonExecuteToolArgumentException("Invalid timeout_seconds value.")
            End If
            Dim token As Newtonsoft.Json.Linq.JValue = TryCast(raw, Newtonsoft.Json.Linq.JValue)
            If token IsNot Nothing Then
                raw = token.Value
            End If
            Try
                Dim converted As System.Int64 = System.Convert.ToInt64(raw, System.Globalization.CultureInfo.InvariantCulture)
                If converted < System.Int32.MinValue OrElse converted > System.Int32.MaxValue Then
                    Throw New System.OverflowException()
                End If
                Return System.Convert.ToInt32(converted)
            Catch ex As System.Exception
                Throw New PythonExecuteToolArgumentException("Invalid timeout_seconds value.")
            End Try
        End Function

        ''' <summary>
        ''' Returns the logical input_files references for host-side postcondition verification.
        ''' Parsing is identical to normal python_execute argument parsing; no filesystem access occurs here.
        ''' </summary>
        Public Shared Function GetDeclaredInputFilesForHostVerification(
            arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object)) As System.Collections.Generic.List(Of System.String)

            If arguments Is Nothing Then Return New System.Collections.Generic.List(Of System.String)()
            Return GetInputFiles(arguments, 1024)
        End Function

        Private Shared Function GetInputFiles(arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object), maximumCount As System.Int32) As System.Collections.Generic.List(Of System.String)
            Dim result As New System.Collections.Generic.List(Of System.String)()
            Dim raw As System.Object = Nothing
            If Not arguments.TryGetValue("input_files", raw) OrElse raw Is Nothing Then
                Return result
            End If
            If TypeOf raw Is System.String Then
                Throw New PythonExecuteToolArgumentException("Invalid input_files value.")
            End If
            Dim enumerable As System.Collections.IEnumerable = TryCast(raw, System.Collections.IEnumerable)
            If enumerable Is Nothing Then
                Throw New PythonExecuteToolArgumentException("Invalid input_files value.")
            End If
            For Each item As System.Object In enumerable
                If result.Count >= maximumCount Then
                    Throw New PythonExecuteToolArgumentException("Too many input files.")
                End If
                Dim token As Newtonsoft.Json.Linq.JValue = TryCast(item, Newtonsoft.Json.Linq.JValue)
                Dim value As System.String = If(token Is Nothing, TryCast(item, System.String), TryCast(token.Value, System.String))
                If System.String.IsNullOrWhiteSpace(value) Then
                    Throw New PythonExecuteToolArgumentException("Invalid input_files value.")
                End If
                result.Add(value)
            Next
            Return result
        End Function

        ''' <summary>
        ''' Detects whether a supplied input reference is actually an internal published-result path of the form
        ''' "results/&lt;session-id&gt;/...". Such paths are returned informationally after a successful run and are
        ''' NOT reusable as input_files; the model must use an attachment reference or a workspace-relative path
        ''' instead. Detection is intentionally conservative: it only matches a leading "results" segment.
        ''' </summary>
        Private Shared Function IsInternalPublishedResultReference(value As System.String) As System.Boolean
            If System.String.IsNullOrWhiteSpace(value) Then Return False
            Dim normalized As System.String = value.Replace("\"c, "/"c).Trim().TrimStart("/"c)
            Return normalized.StartsWith("results/", System.StringComparison.OrdinalIgnoreCase)
        End Function

        ''' <summary>
        ''' Builds a specific, repairable failure for an internal published-result path supplied as an input.
        ''' Backward compatible: it carries the same error shape as CreateLocalFailure (code/phase/retryable/
        ''' source/host_operation/limit/observed/stack) and additively adds "repairable" and "guidance" so the
        ''' model corrects its tool arguments rather than its Python program.
        ''' </summary>
        Private Shared Function CreateInputReferenceFailure(suppliedReference As System.String) As PythonExecuteToolCoreResult
            Dim result As PythonExecuteToolCoreResult = CreateLocalFailure(
                "INPUT_REFERENCE_INVALID",
                "failed",
                "The supplied path is an internal published-result path and cannot be used directly as input_files.")
            Try
                Dim payload As Newtonsoft.Json.Linq.JObject = Newtonsoft.Json.Linq.JObject.Parse(result.Payload)
                Dim errorObj As Newtonsoft.Json.Linq.JObject = TryCast(payload("error"), Newtonsoft.Json.Linq.JObject)
                If errorObj IsNot Nothing Then
                    errorObj("repairable") = New Newtonsoft.Json.Linq.JValue(True)
                    errorObj("guidance") = New Newtonsoft.Json.Linq.JValue(
                        "Use an attachment reference, a workspace-relative path, or an explicitly reusable published-file handle. Do not pass a returned internal results path to input_files.")
                    result.Payload = payload.ToString(Newtonsoft.Json.Formatting.None)
                End If
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine(ex.ToString())
            End Try
            Return result
        End Function

        Private Shared Function ValidateWorkspaceRelativePath(value As System.String) As System.String
            Dim normalized As System.String = value.Replace("\"c, "/"c).Trim()
            If normalized.Length = 0 OrElse System.IO.Path.IsPathRooted(normalized) OrElse normalized.IndexOf(":"c) >= 0 Then
                Throw New PythonExecuteToolArgumentException("Invalid workspace path.")
            End If
            Dim parts As System.String() = normalized.Split("/"c)
            For Each part As System.String In parts
                If part.Length = 0 OrElse part = "." OrElse part = ".." OrElse part.EndsWith(".", System.StringComparison.Ordinal) OrElse part.EndsWith(" ", System.StringComparison.Ordinal) Then
                    Throw New PythonExecuteToolArgumentException("Invalid workspace path.")
                End If
                If part.IndexOfAny(System.IO.Path.GetInvalidFileNameChars()) >= 0 Then
                    Throw New PythonExecuteToolArgumentException("Invalid workspace path.")
                End If
            Next
            Return System.String.Join("/", parts)
        End Function

        Private Shared Sub PrepareCompactInputStaging(
            callRoot As System.String,
            logicalInputs As System.Collections.Generic.List(Of RedInkPythonAgentInputFile),
            ByRef stagedInputs As System.Collections.Generic.List(Of RedInkPythonAgentInputFile),
            ByRef aliases As System.Collections.Generic.Dictionary(Of System.String, System.String))

            If logicalInputs Is Nothing OrElse logicalInputs.Count = 0 Then Return

            ' RedInkPythonAgentClient creates requests\<36-char-session-guid>\input below callRoot.
            ' Keep a conservative reserve below MAX_PATH so directory creation and file open do not
            ' depend on exact boundary behavior of the running .NET/Windows configuration.
            Const projectedSafePathLength As System.Int32 = 220
            Const sessionDirectoryLength As System.Int32 = 36
            Dim projectedPrefix As System.String = System.IO.Path.Combine(
                callRoot, "requests", New System.String("0"c, sessionDirectoryLength), "input")

            Dim occupied As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            For Each item As RedInkPythonAgentInputFile In logicalInputs
                occupied.Add(item.RelativePath.Replace("\"c, "/"c).Split("/"c)(0))
            Next

            Dim replacements As New System.Collections.Generic.Dictionary(Of System.String, System.String)(System.StringComparer.OrdinalIgnoreCase)
            Dim physicalInputs As New System.Collections.Generic.List(Of RedInkPythonAgentInputFile)(logicalInputs.Count)
            Dim stageFolder As System.String = "__ri_stage"
            Dim folderIndex As System.Int32 = 0
            While occupied.Contains(stageFolder)
                folderIndex += 1
                stageFolder = "__ri_stage" & folderIndex.ToString(System.Globalization.CultureInfo.InvariantCulture)
            End While
            Dim aliasIndex As System.Int32 = 0

            For Each item As RedInkPythonAgentInputFile In logicalInputs
                Dim logicalRelative As System.String = item.RelativePath.Replace("\"c, "/"c)
                If CLng(projectedPrefix.Length) + 1L + logicalRelative.Length < projectedSafePathLength Then
                    physicalInputs.Add(item)
                    Continue For
                End If

                Dim extension As System.String = System.IO.Path.GetExtension(logicalRelative)
                aliasIndex += 1
                Dim compactRelative As System.String = stageFolder & "/i" & aliasIndex.ToString("D4", System.Globalization.CultureInfo.InvariantCulture) & extension

                physicalInputs.Add(New RedInkPythonAgentInputFile(item.SourcePath, compactRelative))
                replacements(logicalRelative) = compactRelative
            Next

            If replacements.Count > 0 Then
                stagedInputs = physicalInputs
                aliases = replacements
            End If
        End Sub

        Private Shared Function WrapCodeForInputAliases(
            code As System.String,
            aliases As System.Collections.Generic.IDictionary(Of System.String, System.String)) As System.String

            If aliases Is Nothing OrElse aliases.Count = 0 Then Return code

            Dim normalizedAliases As New System.Collections.Generic.Dictionary(Of System.String, System.String)(System.StringComparer.Ordinal)
            For Each pair As System.Collections.Generic.KeyValuePair(Of System.String, System.String) In aliases
                normalizedAliases(pair.Key.Replace("\"c, "/"c)) = pair.Value.Replace("\"c, "/"c)
            Next

            Dim aliasJson As System.String = Newtonsoft.Json.JsonConvert.SerializeObject(normalizedAliases)
            Dim encodedAliases As System.String = System.Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(aliasJson))
            Dim encodedSource As System.String = System.Convert.ToBase64String(New System.Text.UTF8Encoding(False, True).GetBytes(code))
            Dim builder As New System.Text.StringBuilder()
            builder.AppendLine("import base64 as __redink_base64")
            builder.AppendLine("import os as __redink_os")
            builder.AppendLine("from redink_pythonagent import agent_api as __redink_agent_api")
            builder.AppendLine("import json as __redink_alias_json")
            builder.Append("__redink_input_aliases = __redink_alias_json.loads(__redink_base64.b64decode('")
            builder.Append(encodedAliases)
            builder.AppendLine("').decode('utf-8'))")
            builder.AppendLine("__redink_input_aliases = {k.lower(): v for k, v in __redink_input_aliases.items()}")
            builder.AppendLine("__redink_original_input_path = __redink_agent_api.input_path")
            builder.AppendLine("def __redink_mapped_input_path(name):")
            builder.AppendLine("    try:")
            builder.AppendLine("        __redink_key = __redink_os.fspath(name).replace('\\', '/').lower()")
            builder.AppendLine("    except (TypeError, AttributeError):")
            builder.AppendLine("        return __redink_original_input_path(name)")
            builder.AppendLine("    __redink_alias = __redink_input_aliases.get(__redink_key)")
            builder.AppendLine("    if __redink_alias is None:")
            builder.AppendLine("        return __redink_original_input_path(name)")
            builder.AppendLine("    return __redink_original_input_path(__redink_alias)")
            builder.AppendLine("__redink_agent_api.input_path = __redink_mapped_input_path")
            builder.Append("__redink_source = __redink_base64.b64decode('")
            builder.Append(encodedSource)
            builder.AppendLine("').decode('utf-8')")
            builder.AppendLine("__redink_globals = {'__name__': '__main__', '__file__': 'code.py', '__package__': None, '__cached__': None}")
            builder.AppendLine("try:")
            builder.AppendLine("    exec(compile(__redink_source, 'code.py', 'exec'), __redink_globals, __redink_globals)")
            builder.AppendLine("finally:")
            builder.AppendLine("    __redink_agent_api.input_path = __redink_original_input_path")
            Return builder.ToString()
        End Function

        ''' <summary>
        ''' Wraps agent_api.publish_result so common deterministic Python/library boundary values are converted
        ''' to the JSON-safe forms already required by the public python_execute contract. This is intentionally
        ''' narrow: unknown custom objects are left unchanged so the PythonAgent validator can still reject them
        ''' instead of the host silently stringifying arbitrary values.
        ''' </summary>
        Private Shared Function WrapCodeForJsonSafePublishedResults(code As System.String) As System.String
            Dim encoded As System.String = System.Convert.ToBase64String(New System.Text.UTF8Encoding(False, True).GetBytes(code))
            Dim builder As New System.Text.StringBuilder()
            builder.AppendLine("import base64 as __redink_base64")
            builder.AppendLine("import datetime as __redink_datetime")
            builder.AppendLine("import decimal as __redink_decimal")
            builder.AppendLine("import enum as __redink_enum")
            builder.AppendLine("import math as __redink_math")
            builder.AppendLine("import os as __redink_os")
            builder.AppendLine("from redink_pythonagent import agent_api as __redink_agent_api")
            builder.AppendLine("__redink_original_publish_result = __redink_agent_api.publish_result")
            builder.AppendLine("def __redink_json_safe(value, _seen=None):")
            builder.AppendLine("    if value is None or isinstance(value, (str, bool, int)):")
            builder.AppendLine("        return value")
            builder.AppendLine("    if isinstance(value, float):")
            builder.AppendLine("        return value if __redink_math.isfinite(value) else str(value)")
            builder.AppendLine("    if isinstance(value, (__redink_datetime.datetime, __redink_datetime.date, __redink_datetime.time)):")
            builder.AppendLine("        return value.isoformat()")
            builder.AppendLine("    if isinstance(value, __redink_decimal.Decimal):")
            builder.AppendLine("        return str(value)")
            builder.AppendLine("    if isinstance(value, __redink_enum.Enum):")
            builder.AppendLine("        return __redink_json_safe(value.value, _seen)")
            builder.AppendLine("    if isinstance(value, __redink_os.PathLike):")
            builder.AppendLine("        return __redink_os.fspath(value)")
            builder.AppendLine("    if isinstance(value, (list, tuple, set, frozenset, dict)):")
            builder.AppendLine("        if _seen is None:")
            builder.AppendLine("            _seen = set()")
            builder.AppendLine("        marker = id(value)")
            builder.AppendLine("        if marker in _seen:")
            builder.AppendLine("            raise TypeError('Cyclic container cannot be published as JSON')")
            builder.AppendLine("        _seen.add(marker)")
            builder.AppendLine("        try:")
            builder.AppendLine("            if isinstance(value, dict):")
            builder.AppendLine("                return {str(k): __redink_json_safe(v, _seen) for k, v in value.items()}")
            builder.AppendLine("            if isinstance(value, (set, frozenset)):")
            builder.AppendLine("                return [__redink_json_safe(v, _seen) for v in sorted(value, key=lambda item: repr(item))]")
            builder.AppendLine("            return [__redink_json_safe(v, _seen) for v in value]")
            builder.AppendLine("        finally:")
            builder.AppendLine("            _seen.remove(marker)")
            builder.AppendLine("    return value")
            builder.AppendLine("def __redink_publish_result_json_safe(value):")
            builder.AppendLine("    return __redink_original_publish_result(__redink_json_safe(value))")
            builder.AppendLine("__redink_agent_api.publish_result = __redink_publish_result_json_safe")
            builder.Append("__redink_source = __redink_base64.b64decode('")
            builder.Append(encoded)
            builder.AppendLine("').decode('utf-8')")
            builder.AppendLine("__redink_globals = {'__name__': '__main__', '__file__': 'code.py', '__package__': None, '__cached__': None}")
            builder.AppendLine("try:")
            builder.AppendLine("    exec(compile(__redink_source, 'code.py', 'exec'), __redink_globals, __redink_globals)")
            builder.AppendLine("finally:")
            builder.AppendLine("    __redink_agent_api.publish_result = __redink_original_publish_result")
            Return builder.ToString()
        End Function

        Private Shared Function WrapCodeForStandardInput(code As System.String) As System.String
            Dim encoded As System.String = System.Convert.ToBase64String(New System.Text.UTF8Encoding(False, True).GetBytes(code))
            Dim builder As New System.Text.StringBuilder()
            builder.AppendLine("import base64 as __redink_base64")
            builder.AppendLine("import io as __redink_io")
            builder.AppendLine("import sys as __redink_sys")
            builder.AppendLine("from redink_pythonagent import agent_api as __redink_agent_api")
            builder.AppendLine("__redink_sys.stdin = __redink_io.StringIO(__redink_agent_api.input_path('__redink_tool/stdin.txt').read_text(encoding='utf-8'))")
            builder.Append("__redink_source = __redink_base64.b64decode('")
            builder.Append(encoded)
            builder.AppendLine("').decode('utf-8')")
            builder.AppendLine("__redink_globals = {'__name__': '__main__', '__file__': 'code.py', '__package__': None, '__cached__': None}")
            builder.AppendLine("exec(compile(__redink_source, 'code.py', 'exec'), __redink_globals, __redink_globals)")
            Return builder.ToString()
        End Function

        Private Shared Function CreateCallRoot(baseRoot As System.String) As System.String
            Dim fullBase As System.String = System.IO.Path.GetFullPath(System.Environment.ExpandEnvironmentVariables(baseRoot))
            System.IO.Directory.CreateDirectory(fullBase)

            ' Keep the configured PythonAgent root as the path authority. The worker already creates
            ' a unique session GUID below requests/control, so the host-side call folder only needs a
            ' compact collision-resistant name. This deliberately saves path budget for user-supplied
            ' input filenames without changing the agent protocol, request layout, diagnostics root,
            ' cleanup semantics, or the logical names exposed through agent_api.input_path(...).
            Dim legacyCallParent As System.String = System.IO.Path.Combine(fullBase, "python_execute")
            If System.IO.Directory.Exists(legacyCallParent) Then
                PruneStaleCallRoots(legacyCallParent)
            End If

            Dim callParent As System.String = System.IO.Path.Combine(fullBase, "p")
            System.IO.Directory.CreateDirectory(callParent)

            ' Best-effort sweep of stale per-call roots left behind when a prior broker process
            ' crashed or was force-killed with locked files (the normal Finally cleanup could not
            ' delete them). These transient folders are never needed after their run completes.
            PruneStaleCallRoots(callParent)

            For attempt As System.Int32 = 1 To 20
                Dim compactId As System.String = System.Guid.NewGuid().ToString("N").Substring(0, 10)
                Dim candidate As System.String = System.IO.Path.Combine(callParent, compactId)
                If Not System.IO.Directory.Exists(candidate) AndAlso Not System.IO.File.Exists(candidate) Then
                    Return candidate
                End If
            Next

            Throw New System.IO.IOException("Could not allocate a unique Python execution staging directory.")
        End Function

        Private Shared Sub PruneStaleCallRoots(callParent As System.String)
            Try
                Dim cutoff As System.DateTime = System.DateTime.UtcNow.AddHours(-1)
                For Each directory As System.String In System.IO.Directory.EnumerateDirectories(callParent)
                    Try
                        If System.IO.Directory.GetLastWriteTimeUtc(directory) < cutoff Then
                            System.IO.Directory.Delete(directory, True)
                        End If
                    Catch
                        ' Still locked or in use; skip and retry on a later run.
                    End Try
                Next
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine(ex.ToString())
            End Try
        End Sub

        Private Shared Function CreateTemporaryInputDirectory() As System.String
            Dim directory As System.String = System.IO.Path.Combine(FilePathBudget.TemporaryWorkingRoot("RedInkPythonExecute" & System.IO.Path.DirectorySeparatorChar), "RedInkPythonExecute", System.Guid.NewGuid().ToString("D"))
            System.IO.Directory.CreateDirectory(directory)
            Return directory
        End Function

        Private Shared Sub DeleteDirectoryBestEffort(path As System.String, logDiag As System.Action(Of System.String), Optional attempts As System.Int32 = 1)
            If System.String.IsNullOrWhiteSpace(path) Then Return
            For attempt As System.Int32 = 1 To attempts
                Try
                    If System.IO.Directory.Exists(path) Then System.IO.Directory.Delete(path, True)
                    Return
                Catch ex As System.IO.IOException When attempt < attempts
                    System.Threading.Thread.Sleep(50)
                Catch ex As System.Exception
                    SafeLog(logDiag, ex.ToString())
                    Return
                End Try
            Next
        End Sub

        Private Shared Function Clamp(value As System.Int32, minimum As System.Int32, maximum As System.Int32) As System.Int32
            If value < minimum Then
                Return minimum
            End If
            If value > maximum Then
                Return maximum
            End If
            Return value
        End Function

        Private Shared Sub SafeLog(logger As System.Action(Of System.String), message As System.String)
            If logger Is Nothing Then
                Return
            End If
            Try
                logger(message)
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine(ex.ToString())
            End Try
        End Sub

        Private NotInheritable Class PythonExecuteProgressAdapter
            Implements System.IProgress(Of RedInkPythonAgentEvent)

            Private ReadOnly LogStepValue As System.Action(Of System.String)
            Private ReadOnly LogInfoValue As System.Action(Of System.String)
            Private ReadOnly LogWarnValue As System.Action(Of System.String)
            Private ReadOnly LogDiagValue As System.Action(Of System.String)

            Public Sub New(logStep As System.Action(Of System.String), logInfo As System.Action(Of System.String), logWarn As System.Action(Of System.String), logDiag As System.Action(Of System.String))
                Me.LogStepValue = logStep
                Me.LogInfoValue = logInfo
                Me.LogWarnValue = logWarn
                Me.LogDiagValue = logDiag
            End Sub

            Public Sub Report(value As RedInkPythonAgentEvent) Implements System.IProgress(Of RedInkPythonAgentEvent).Report
                If value Is Nothing Then
                    Return
                End If
                Select Case value.EventCode
                    Case "BROKER_STARTED"
                        SafeLog(Me.LogDiagValue, "Preparing secure Python execution...")
                    Case "REQUEST_VALIDATED"
                        SafeLog(Me.LogDiagValue, "Python request validated.")
                    Case "INPUT_STAGING_STARTED"
                        SafeLog(Me.LogDiagValue, "Preparing sandbox input files...")
                    Case "INPUT_STAGING_COMPLETED"
                        SafeLog(Me.LogDiagValue, "Sandbox input files prepared.")
                    Case "RUNTIME_VERIFICATION_STARTED"
                        SafeLog(Me.LogDiagValue, "Verifying secure Python runtime...")
                    Case "RUNTIME_VERIFICATION_COMPLETED"
                        SafeLog(Me.LogDiagValue, "Secure Python runtime verified.")
                    Case "EXECUTE_SANDBOX_STARTING", "EXECUTE_SANDBOX_RUNNING"
                        SafeLog(Me.LogDiagValue, "Running Python script...")
                    Case "PYTHON_PROGRESS"
                        SafeLog(Me.LogDiagValue, FormatProgress(value))
                    Case "VALIDATION_STARTED"
                        SafeLog(Me.LogDiagValue, "Validating Python output files...")
                    Case "VALIDATION_COMPLETED"
                        SafeLog(Me.LogDiagValue, "Python output files validated.")
                    Case "PUBLICATION_STARTED"
                        SafeLog(Me.LogDiagValue, "Publishing Python output files...")
                    Case "PUBLICATION_COMPLETED"
                        SafeLog(Me.LogDiagValue, "Python output files published.")
                    Case "CANCELLATION_REQUESTED", "SESSION_CANCELLED"
                        SafeLog(Me.LogWarnValue, "Python execution cancellation requested.")
                    Case "SESSION_TIMED_OUT"
                        SafeLog(Me.LogWarnValue, "Python execution timed out.")
                    Case "SESSION_FAILED"
                        SafeLog(Me.LogWarnValue, "Python execution failed.")
                    Case "LOG_TRUNCATED"
                        SafeLog(Me.LogWarnValue, "Python diagnostic logging was truncated by policy.")
                    Case Else
                        SafeLog(Me.LogDiagValue, "PythonAgent event: " & value.EventCode)
                End Select
            End Sub

            Private Shared Function FormatProgress(value As RedInkPythonAgentEvent) As System.String
                Dim builder As New System.Text.StringBuilder("Python progress")
                If value.Current.HasValue AndAlso value.Total.HasValue Then
                    builder.Append(": ")
                    builder.Append(value.Current.Value.ToString(System.Globalization.CultureInfo.InvariantCulture))
                    builder.Append("/")
                    builder.Append(value.Total.Value.ToString(System.Globalization.CultureInfo.InvariantCulture))
                End If
                If Not System.String.IsNullOrWhiteSpace(value.StepId) Then
                    builder.Append(" (")
                    builder.Append(value.StepId)
                    builder.Append(")")
                End If
                builder.Append(".")
                Return builder.ToString()
            End Function
        End Class
    End Class

End Namespace
