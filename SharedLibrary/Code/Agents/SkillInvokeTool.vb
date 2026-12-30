' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: SkillInvokeTool.vb
' Purpose: Implements the universal "skill_use" tool. The model calls
'          skill_use(name, input?) and receives the SKILL.md body (loaded lazily)
'          along with an inventory of the skill's scripts/ and references/ dirs.
'
' Architecture:
'  - Lazy-loads skill bodies on first access via AgentResources.FindSkill().
'  - Returns skill instructions + inventory (names + sizes) as JSON.
'  - Model follows those instructions in subsequent turns.
'  - Text and script bodies are NOT auto-loaded; model fetches what it needs.
'  - Binary reference/script assets are discovered by inventory and can be
'    materialized with file_* tools when the loaded skill allows them.
'  - Security: allowed-tools communicated; enforcement by host runner.
' =============================================================================

Option Strict On
Option Explicit On

Imports System.IO
Imports Newtonsoft.Json
Imports Newtonsoft.Json.Linq

Namespace Agents

    Public NotInheritable Class SkillInvokeTool

        Private Sub New()
        End Sub

        Public Const ToolName As String = "skill_use"

        ' Host-identity hook. Each host wires this up at startup so a loaded skill
        ' can deterministically know where it runs ("Word" or "Outlook Local Chat")
        ' instead of guessing from the visible tool set. skill_use is not available
        ' under AutoPilot, so AutoPilot never needs to set this.
        Public Shared Property CurrentHostProvider As Func(Of String)

        Public Shared Function Build() As SharedLibrary.ModelConfig
            Dim parameterProperties As New Newtonsoft.Json.Linq.JObject(
                New Newtonsoft.Json.Linq.JProperty(
                    "name",
                    New Newtonsoft.Json.Linq.JObject(
                        New Newtonsoft.Json.Linq.JProperty("type", "string"),
                        New Newtonsoft.Json.Linq.JProperty("description", "The skill name (matches the Skill listed above)."))),
                New Newtonsoft.Json.Linq.JProperty(
                    "input",
                    New Newtonsoft.Json.Linq.JObject(
                        New Newtonsoft.Json.Linq.JProperty("type", "string"),
                        New Newtonsoft.Json.Linq.JProperty("description", "Optional input or sub-task description for the skill."))),
                New Newtonsoft.Json.Linq.JProperty(
                    "expected_artifacts",
                    New Newtonsoft.Json.Linq.JObject(
                        New Newtonsoft.Json.Linq.JProperty("type", "array"),
                        New Newtonsoft.Json.Linq.JProperty("description", "Optional slot-selection hints. For skills with deliverable-count > 0, the host owns and normalizes the exact opaque logical_deliverable_id/output_slot_id contract; callers may omit this field."),
                        New Newtonsoft.Json.Linq.JProperty(
                            "items",
                            New Newtonsoft.Json.Linq.JObject(
                                New Newtonsoft.Json.Linq.JProperty("type", "object"),
                                New Newtonsoft.Json.Linq.JProperty(
                                    "properties",
                                    New Newtonsoft.Json.Linq.JObject(
                                        New Newtonsoft.Json.Linq.JProperty(
                                            "logical_deliverable_id",
                                            New Newtonsoft.Json.Linq.JObject(
                                                New Newtonsoft.Json.Linq.JProperty("type", "string"))),
                                        New Newtonsoft.Json.Linq.JProperty(
                                            "output_slot_id",
                                            New Newtonsoft.Json.Linq.JObject(
                                                New Newtonsoft.Json.Linq.JProperty("type", "string"))))))))))

            Dim definition As New Newtonsoft.Json.Linq.JObject(
                New Newtonsoft.Json.Linq.JProperty("name", ToolName),
                New Newtonsoft.Json.Linq.JProperty(
                    "description",
                    "Load and apply a Skill (Claude-style SKILL.md). Returns the skill's instructions and an inventory of its scripts/ and references/ files. Read text files with text_read, materialize binary reference or script assets with the appropriate file_* tools when allowed, and execute scripts with js_run. Use this when a relevant skill is offered above and the user's task matches."),
                New Newtonsoft.Json.Linq.JProperty(
                    "parameters",
                    New Newtonsoft.Json.Linq.JObject(
                        New Newtonsoft.Json.Linq.JProperty("type", "object"),
                        New Newtonsoft.Json.Linq.JProperty("properties", parameterProperties),
                        New Newtonsoft.Json.Linq.JProperty(
                            "required",
                            New Newtonsoft.Json.Linq.JArray("name")))))

            Dim def As System.String = definition.ToString(Newtonsoft.Json.Formatting.None)

            Return New SharedLibrary.ModelConfig() With {
                .ToolName = ToolName,
                .ToolDefinition = def,
                .ToolInstructionsPrompt = ToolName & ": Load a Skill's instructions (lazy). Call this once per skill, then follow its directions in subsequent turns, using text_read for text resources and the appropriate file_* tools for binary reference assets when the skill allows them. If the selected skill declares deliverable-count > 0, the host creates and returns the exact opaque expected_artifacts slot contract; do not invent artifact or slot ids.",
                .ModelDescription = "Skill loader",
                .Tool = True,
                .ToolPriority = 940,
                .ToolErrorHandling = "skip",
                .ToolCallArgumentNormalizer = AddressOf PrepareHostOwnedDeclaredDeliverableContractForPreflight
            }
        End Function

        ''' <summary>
        ''' Executes the skill_use call. Returns a JSON string suitable for the tool response.
        ''' Caller passes the dictionary from ToolCall.Arguments.
        ''' </summary>
        Public Shared Function Execute(arguments As IDictionary(Of String, Object),
                                       Optional authoritativeUserRequest As System.String = Nothing,
                                       Optional onSkillLoaded As System.Action(Of System.String) = Nothing) As String
            Try
                Dim name As String = GetStr(arguments, "name")
                Dim input As String = GetStr(arguments, "input")

                If String.IsNullOrWhiteSpace(name) Then
                    name = GetStr(arguments, "tool")
                End If

                If String.IsNullOrWhiteSpace(name) Then
                    name = GetStr(arguments, "skill")
                End If

                If String.IsNullOrWhiteSpace(name) Then
                    Return JsonConvert.SerializeObject(New With {Key .error = "missing_name"})
                End If

                Dim sk As SkillDescriptor = ResolveSkillForInvocation(name)

                If sk Is Nothing Then
                    Return JsonConvert.SerializeObject(New With {Key .error = "skill_not_found", Key .name = name})
                End If

                Dim declaredDeliverableCount As System.Int32 =
                    GetDeclaredDeliverableCount(sk)

                NormalizeHostOwnedDeclaredDeliverableContract(sk, arguments)

                Dim deliverableContractFailure As System.String = System.String.Empty
                If Not ValidateDeclaredDeliverableContract(
                    sk,
                    arguments,
                    deliverableContractFailure) Then

                    Dim contractError As New Newtonsoft.Json.Linq.JObject(
                        New Newtonsoft.Json.Linq.JProperty("code", "skill_deliverable_contract_invalid"),
                        New Newtonsoft.Json.Linq.JProperty("phase", "skill_invocation_validation"),
                        New Newtonsoft.Json.Linq.JProperty("message", deliverableContractFailure),
                        New Newtonsoft.Json.Linq.JProperty("retryable", True),
                        New Newtonsoft.Json.Linq.JProperty("required_deliverable_count", declaredDeliverableCount))

                    Return New Newtonsoft.Json.Linq.JObject(
                        New Newtonsoft.Json.Linq.JProperty("status", "failed"),
                        New Newtonsoft.Json.Linq.JProperty("summary", "Skill invocation rejected until its declared final-artifact contract is supplied."),
                        New Newtonsoft.Json.Linq.JProperty("result", Newtonsoft.Json.Linq.JValue.CreateNull()),
                        New Newtonsoft.Json.Linq.JProperty("resultKind", "error"),
                        New Newtonsoft.Json.Linq.JProperty("error", contractError)).
                        ToString(Newtonsoft.Json.Formatting.None)
                End If

                Dim body As String = sk.LoadBody()
                Dim scripts As List(Of Object) = InventoryDir(sk.ScriptsDir)
                Dim references As List(Of Object) = InventoryDir(sk.ReferencesDir)

                Dim result As New JObject()
                result("name") = sk.Name
                result("description") = If(sk.Description, "")
                result("origin") = If(sk.IsLocal, "local", "central")
                result("dir") = sk.DirectoryPath
                result("network_allowed") = sk.Network
                result("allowed_tools") = If(sk.AllowedTools Is Nothing,
                                             New JArray(),
                                             JArray.FromObject(sk.AllowedTools))
                result("declared_deliverable_count") = declaredDeliverableCount
                Dim normalizedExpectedArtifacts As System.Object = Nothing
                If arguments IsNot Nothing AndAlso arguments.TryGetValue("expected_artifacts", normalizedExpectedArtifacts) AndAlso normalizedExpectedArtifacts IsNot Nothing Then
                    result("expected_artifacts") = Newtonsoft.Json.Linq.JToken.FromObject(normalizedExpectedArtifacts)
                Else
                    result("expected_artifacts") = New Newtonsoft.Json.Linq.JArray()
                End If
                If declaredDeliverableCount > 0 Then
                    result("deliverable_contract_guidance") =
                        "The host owns these opaque output slots. For every final producer call, copy exactly one logical_deliverable_id/output_slot_id pair from expected_artifacts while multiple slots remain unresolved. Do not invent, rename, infer from filenames, or substitute slot ids."
                End If
                result("declared_deliverable_required_effects") =
                    New Newtonsoft.Json.Linq.JArray(GetDeclaredDeliverableRequiredEffects(sk))
                result("declared_required_successful_tools") =
                    New Newtonsoft.Json.Linq.JArray(GetDeclaredRequiredSuccessfulTools(sk))
                result("declared_required_successful_tools_before_final_mutation") =
                    New Newtonsoft.Json.Linq.JArray(GetDeclaredRequiredSuccessfulToolsBeforeFinalMutation(sk))
                result("instructions") = body
                result("scripts") = JArray.FromObject(scripts)
                result("references") = JArray.FromObject(references)

                ' Provide a discovery index of all skills and agents with their exact
                ' file paths. Without this, an authoring skill has to guess where a
                ' resource lives, which leads to failed reads and accidental new files.
                result("resource_index") = BuildResourceIndex()

                If Not System.String.IsNullOrWhiteSpace(authoritativeUserRequest) Then
                    result("user_request") = authoritativeUserRequest
                    result("request_authority_guidance") =
                        "user_request is the host-preserved latest user request and is user-authored. input, when present, is supplementary orchestrator context, not a user quotation; use conversation context to resolve follow-ups, and never let input contradict the user's words."
                End If

                If Not String.IsNullOrWhiteSpace(input) Then
                    result("input") = input
                    result("input_role") = "orchestrator_summary_non_authoritative"
                End If

                If onSkillLoaded IsNot Nothing Then
                    Try
                        onSkillLoaded(sk.Name)
                    Catch ex As System.Exception
                        System.Diagnostics.Debug.WriteLine("[SharedLogger] Skill telemetry unavailable.")
                    End Try
                End If
                Return result.ToString(Formatting.None)
            Catch ex As Exception
                Return JsonConvert.SerializeObject(New With {Key .error = "skill_invoke_failed", Key .message = ex.Message})
            End Try
        End Function

        Public Shared Function ResolveSkillToolAvailability(
            expandedNames As System.Collections.Generic.IEnumerable(Of System.String),
            tryLoad As System.Func(Of System.String, System.Boolean)) As Newtonsoft.Json.Linq.JObject

            Dim exposed As New Newtonsoft.Json.Linq.JArray()
            Dim unavailable As New Newtonsoft.Json.Linq.JArray()
            For Each name As System.String In expandedNames
                If tryLoad(name) Then
                    exposed.Add(name)
                Else
                    unavailable.Add(name)
                End If
            Next
            Return New Newtonsoft.Json.Linq.JObject(
                New Newtonsoft.Json.Linq.JProperty("exposed", exposed),
                New Newtonsoft.Json.Linq.JProperty("unavailable", unavailable))
        End Function

        ' Only host-resolved names may enter the notice. Never copy skill
        ' instructions, arguments, result bodies or file paths to the chat.
        Public Shared Function SkillToolNotice(skill As Newtonsoft.Json.Linq.JObject, availability As Newtonsoft.Json.Linq.JObject,
                                               unmatched As System.Collections.Generic.IEnumerable(Of System.String)) As System.String
            Dim unavailable = DirectCast(availability("unavailable"), Newtonsoft.Json.Linq.JArray)
            Dim missing As New System.Collections.Generic.List(Of System.String)()
            Dim unique As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            For Each token In unavailable
                If unique.Add(token.ToString()) Then missing.Add(token.ToString())
            Next
            For Each token As System.String In unmatched
                If unique.Add(token) Then
                    missing.Add(token)
                    unavailable.Add(token)
                End If
            Next
            ' A prerequisite can be declared separately and fall outside
            ' allowed_tools. Report it without expanding the actual grant.
            Dim exposed As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            For Each item In DirectCast(availability("exposed"), Newtonsoft.Json.Linq.JArray)
                exposed.Add(item.ToString())
            Next
            Dim required As New System.Collections.Generic.List(Of System.String)()
            Dim beforeWrite As New System.Collections.Generic.List(Of System.String)()
            For Each field As System.String In {"declared_required_successful_tools", "declared_required_successful_tools_before_final_mutation"}
                Dim names = TryCast(skill(field), Newtonsoft.Json.Linq.JArray)
                If names Is Nothing Then Continue For
                Dim absent = If(field = "declared_required_successful_tools", required, beforeWrite)
                For Each item In names
                    Dim name As System.String = item.ToString().Trim()
                    If name.Length = 0 OrElse exposed.Contains(name) Then Continue For
                    absent.Add(name)
                    If unique.Add(name) Then
                        missing.Add(name)
                        unavailable.Add(name)
                    End If
                Next
            Next
            If missing.Count = 0 Then Return ""
            availability("missing_required") = New Newtonsoft.Json.Linq.JArray(required)
            availability("missing_before_final_mutation") = New Newtonsoft.Json.Linq.JArray(beforeWrite)
            availability("guidance") = If(required.Count > 0,
                "A mandatory tool is unavailable. Do not claim completion or substitute an unapproved tool. Explain the missing prerequisite.",
                "Use only exposed tools. Continue where the skill permits. If the requested work depends on an unavailable tool, explain the limitation.") &
                If(beforeWrite.Count > 0, " A prerequisite for final changes is unavailable. Do not perform those changes.", "")
            missing.Sort(System.StringComparer.OrdinalIgnoreCase)
            missing = required.Concat(beforeWrite).Concat(missing).Distinct(System.StringComparer.OrdinalIgnoreCase).ToList()
            Dim skillName = SafeNoticeName(If(skill("name")?.ToString(), ""), "unnamed skill")
            Dim detail As New System.Collections.Generic.List(Of System.String)()
            For Each name As System.String In missing
                If detail.Count = 6 Then Exit For
                detail.Add(SafeNoticeName(name, "unknown tool"))
            Next
            Dim more = If(missing.Count > detail.Count, " and " & (missing.Count - detail.Count).ToString(System.Globalization.CultureInfo.InvariantCulture) & " more", "")
            Dim message = "The skill «" & skillName & "» may not work correctly. This chat has no access to " &
                System.String.Join(", ", detail) & more & "."
            If required.Count > 0 Then message &= " A required tool is missing."
            If beforeWrite.Count > 0 Then message &= " A tool needed before applying final changes is missing."
            Return message & " Check Settings > Agents."
        End Function

        Private Shared Function SafeNoticeName(value As System.String, fallback As System.String) As System.String
            If value.Length > 128 OrElse Not System.Text.RegularExpressions.Regex.IsMatch(value, "\A[\p{L}\p{N}_.@*? -]+\z") Then Return fallback
            Return value
        End Function

        Private Shared Function BuildResourceIndex() As JObject
            Dim idx As New JObject()

            Dim skillsArr As New JArray()
            Try
                For Each s In AgentResources.Skills
                    If s Is Nothing Then Continue For
                    Dim o As New JObject()
                    o("name") = If(s.Name, "")
                    o("origin") = If(s.IsLocal, "local", "central")
                    o("file") = If(s.FilePath, "")
                    o("dir") = If(s.DirectoryPath, "")
                    skillsArr.Add(o)
                Next
            Catch
            End Try

            Dim agentsArr As New JArray()
            Try
                For Each a In AgentResources.Agents
                    If a Is Nothing Then Continue For
                    Dim o As New JObject()
                    o("name") = If(a.Name, "")
                    o("origin") = If(a.IsLocal, "local", "central")
                    o("file") = If(a.FilePath, "")
                    o("dir") = If(a.DirectoryPath, "")
                    agentsArr.Add(o)
                Next
            Catch
            End Try

            idx("skills") = skillsArr
            idx("agents") = agentsArr

            Dim localRoot As String = If(AgentResources.ConfiguredLocalPath, "")
            Dim centralRoot As String = If(AgentResources.ConfiguredCentralPath, "")
            Dim authorActive As Boolean = SkillAuthorMode.IsActive
            Dim allowCentral As Boolean = authorActive AndAlso SkillAuthorMode.AllowCentralWrites

            Dim currentHost As String = ""
            Try
                Dim hostProvider As Func(Of String) = CurrentHostProvider
                If hostProvider IsNot Nothing Then
                    Dim resolvedHost As String = hostProvider()
                    If resolvedHost IsNot Nothing Then currentHost = resolvedHost
                End If
            Catch
            End Try
            idx("host") = currentHost

            idx("local_root") = localRoot
            idx("central_root") = centralRoot
            idx("author_mode_active") = authorActive
            idx("local_writes_allowed") = authorActive
            idx("central_writes_allowed") = allowCentral

            ' Deterministic target root for NEW resources: local is writable only while author mode is
            ' active; central is only writable when it was additionally and explicitly enabled.
            Dim newResourceRoot As String =
                If(allowCentral AndAlso Not String.IsNullOrWhiteSpace(centralRoot), centralRoot, localRoot)
            idx("new_resource_root") = newResourceRoot

            idx("create_hint") =
                "ALWAYS write NEW resources under new_resource_root using ABSOLUTE paths — never a relative path, " &
                "because a relative path resolves into the temporary workspace, not the resource tree. " &
                "New skill: new_resource_root + '\skills\<name>\SKILL.md'. " &
                "New agent: new_resource_root + '\agents\<name>\AGENT.md' (or new_resource_root + '\agents\<name>.md'). " &
                "Parent folders are created automatically."

            idx("root_choice_hint") =
                If(String.IsNullOrWhiteSpace(centralRoot),
                   "Only a local resource root is configured; create and edit everything under local_root.",
                   If(allowCentral,
                      "Both a local and a central root are configured and central writing is ENABLED. " &
                      "Create NEW shared resources under central_root; create user-private resources under local_root. " &
                      "When unsure, prefer local_root.",
                      "Both a local and a central root are configured but central writing is DISABLED. " &
                      "Create ALL new resources under local_root. Never write under central_root."))

            idx("note") =
                If(authorActive, "", "Author mode is OFF: skills and agents are READ-ONLY; do not attempt to create or edit any resource files. ") &
                "To modify an EXISTING local resource, edit the exact 'file' path shown for it. " &
                "For an EXISTING central resource, edit that central path only when central_writes_allowed is true. " &
                "When central_writes_allowed is false, treat the central entry as a read-only source and create/update the corresponding local override under local_root using the same resource-relative skills/agents path. " &
                "Do not attempt a central write first and do not require the user to request an explicit fork when central writes are unavailable."

            If authorActive Then
                Dim diagPrefix As String = SharedLibrary.SharedMethods.AN9
                Dim diagnosticsDir As String = ""
                If Not String.IsNullOrWhiteSpace(localRoot) Then
                    diagnosticsDir = Path.Combine(localRoot, "diagnostics")
                End If

                idx("diagnostics_hint") =
                    "Diagnostics: previous tooling runs are logged under local_root + '\diagnostics\'. " &
                    "Tooling-loop traces are named '" & diagPrefix & "_Tooling_Log__<stamp>.txt' or, when a top-level " &
                    "skill was recorded, '" & diagPrefix & "_Tooling_Log__<stamp>__<skill>.txt' (where <stamp> is " &
                    "yyyyMMdd-HHmmss and <skill> is the sanitized skill name). Sub-agent/skill return payloads use the " &
                    "matching '" & diagPrefix & "_SubAgent_Returns__<stamp>[__<skill>].txt' names. Do NOT guess an exact " &
                    "filename: use resource_index.diagnostics_files to get the exact available files, then read the most " &
                    "recent relevant '" & diagPrefix & "_Tooling_Log__' file for the run you are diagnosing."

                idx("diagnostics_files") = JArray.FromObject(InventoryDiagnosticsDir(diagnosticsDir, diagPrefix & "_"))
            End If

            Return idx
        End Function

        ''' <summary>
        ''' Returns optional opaque host-verified effects that every final deliverable slot
        ''' of this skill must satisfy. Unknown but syntactically valid identifiers are
        ''' preserved so the orchestration contract is extensible without tool-specific branches.
        ''' </summary>
        Public Shared Function GetDeclaredDeliverableRequiredEffects(
            skill As SkillDescriptor) As System.Collections.Generic.List(Of System.String)

            Dim result As New System.Collections.Generic.List(Of System.String)()
            If skill Is Nothing OrElse skill.Frontmatter Is Nothing Then Return result

            Dim raw As System.String = Nothing
            If Not skill.Frontmatter.TryGetValue("deliverable-required-effects", raw) OrElse
               System.String.IsNullOrWhiteSpace(raw) Then
                Return result
            End If

            Dim seen As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            For Each part As System.String In raw.Split(New System.Char() {","c, ";"c, " "c}, System.StringSplitOptions.RemoveEmptyEntries)
                Dim effect As System.String = If(part, System.String.Empty).Trim().ToLowerInvariant()
                If effect = System.String.Empty Then Continue For
                If Not System.Text.RegularExpressions.Regex.IsMatch(effect, "^[a-z][a-z0-9_.-]{0,63}$") Then Continue For
                If seen.Add(effect) Then result.Add(effect)
            Next

            Return result
        End Function

        Public Shared Function GetDeclaredRequiredSuccessfulTools(
            skill As SkillDescriptor) As System.Collections.Generic.List(Of System.String)

            Dim result As New System.Collections.Generic.List(Of System.String)()
            If skill Is Nothing OrElse skill.Frontmatter Is Nothing Then Return result

            Dim raw As System.String = Nothing
            If Not skill.Frontmatter.TryGetValue("required-successful-tools", raw) OrElse
               System.String.IsNullOrWhiteSpace(raw) Then
                Return result
            End If

            Dim seen As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            Dim normalized As System.String = raw.Trim()
            If normalized.StartsWith("[", System.StringComparison.Ordinal) AndAlso
               normalized.EndsWith("]", System.StringComparison.Ordinal) AndAlso
               normalized.Length >= 2 Then
                normalized = normalized.Substring(1, normalized.Length - 2)
            End If

            For Each part As System.String In normalized.Split(New System.Char() {","c, ";"c, " "c}, System.StringSplitOptions.RemoveEmptyEntries)
                Dim toolName As System.String = If(part, System.String.Empty).Trim().Trim("'"c, """"c)
                If toolName = System.String.Empty Then Continue For
                If Not System.Text.RegularExpressions.Regex.IsMatch(toolName, "^[A-Za-z][A-Za-z0-9_.-]{0,127}$") Then Continue For
                If seen.Add(toolName) Then result.Add(toolName)
            Next

            Return result
        End Function

        Public Shared Function GetDeclaredRequiredSuccessfulToolsBeforeFinalMutation(
            skill As SkillDescriptor) As System.Collections.Generic.List(Of System.String)

            Dim result As New System.Collections.Generic.List(Of System.String)()
            If skill Is Nothing OrElse skill.Frontmatter Is Nothing Then Return result

            Dim raw As System.String = Nothing
            If Not skill.Frontmatter.TryGetValue("required-successful-tools-before-final-mutation", raw) OrElse
               System.String.IsNullOrWhiteSpace(raw) Then
                Return result
            End If

            Dim seen As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            Dim normalized As System.String = raw.Trim()
            If normalized.StartsWith("[", System.StringComparison.Ordinal) AndAlso
               normalized.EndsWith("]", System.StringComparison.Ordinal) AndAlso
               normalized.Length >= 2 Then
                normalized = normalized.Substring(1, normalized.Length - 2)
            End If

            For Each part As System.String In normalized.Split(New System.Char() {","c, ";"c, " "c}, System.StringSplitOptions.RemoveEmptyEntries)
                Dim toolName As System.String = If(part, System.String.Empty).Trim().Trim("'"c, """"c)
                If toolName = System.String.Empty Then Continue For
                If Not System.Text.RegularExpressions.Regex.IsMatch(toolName, "^[A-Za-z][A-Za-z0-9_.-]{0,127}$") Then Continue For
                If seen.Add(toolName) Then result.Add(toolName)
            Next

            Return result
        End Function

        Public Shared Function GetDeclaredDeliverableCount(skill As SkillDescriptor) As System.Int32
            If skill Is Nothing OrElse skill.Frontmatter Is Nothing Then Return 0

            Dim raw As System.String = Nothing
            If Not skill.Frontmatter.TryGetValue("deliverable-count", raw) OrElse
               System.String.IsNullOrWhiteSpace(raw) Then

                Return 0
            End If

            Dim parsed As System.Int32 = 0
            If Not System.Int32.TryParse(
                raw.Trim(),
                System.Globalization.NumberStyles.Integer,
                System.Globalization.CultureInfo.InvariantCulture,
                parsed) Then

                Return 0
            End If

            Return System.Math.Max(0, parsed)
        End Function

        ''' <summary>
        ''' Prepares a generic skill invocation for host preflight without mutating the model-authored
        ''' dictionary. Only a positively resolved skill with deliverable-count > 0 receives a host-owned
        ''' expected_artifacts contract; all other arguments remain value-identical in the returned copy.
        ''' </summary>
        Public Shared Function PrepareHostOwnedDeclaredDeliverableContractForPreflight(
            arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object)) As System.Collections.Generic.Dictionary(Of System.String, System.Object)

            Dim prepared As System.Collections.Generic.Dictionary(Of System.String, System.Object) =
                CopyArgumentsForPreflight(arguments)

            Dim name As System.String = GetStr(prepared, "name")
            If System.String.IsNullOrWhiteSpace(name) Then
                name = GetStr(prepared, "tool")
            End If
            If System.String.IsNullOrWhiteSpace(name) Then
                name = GetStr(prepared, "skill")
            End If

            If System.String.IsNullOrWhiteSpace(name) Then Return prepared

            Dim skill As SkillDescriptor = ResolveSkillForInvocation(name)
            If skill IsNot Nothing Then
                NormalizeHostOwnedDeclaredDeliverableContract(skill, prepared)
            End If

            Return prepared
        End Function

        ''' <summary>
        ''' Prepares a registry-bound skill invocation using its already-resolved descriptor.
        ''' The source dictionary is never mutated.
        ''' </summary>
        Public Shared Function PrepareKnownSkillHostOwnedDeclaredDeliverableContractForPreflight(
            skill As SkillDescriptor,
            arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object)) As System.Collections.Generic.Dictionary(Of System.String, System.Object)

            Dim prepared As System.Collections.Generic.Dictionary(Of System.String, System.Object) =
                CopyArgumentsForPreflight(arguments)

            NormalizeHostOwnedDeclaredDeliverableContract(skill, prepared)
            Return prepared
        End Function

        Private Shared Function CopyArgumentsForPreflight(
            arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object)) As System.Collections.Generic.Dictionary(Of System.String, System.Object)

            Dim comparer As System.Collections.Generic.IEqualityComparer(Of System.String) = System.StringComparer.OrdinalIgnoreCase
            Dim dictionaryArguments As System.Collections.Generic.Dictionary(Of System.String, System.Object) =
                TryCast(arguments, System.Collections.Generic.Dictionary(Of System.String, System.Object))
            If dictionaryArguments IsNot Nothing AndAlso dictionaryArguments.Comparer IsNot Nothing Then
                comparer = dictionaryArguments.Comparer
            End If

            Dim prepared As New System.Collections.Generic.Dictionary(Of System.String, System.Object)(comparer)
            If arguments Is Nothing Then Return prepared

            For Each pair As System.Collections.Generic.KeyValuePair(Of System.String, System.Object) In arguments
                prepared(pair.Key) = pair.Value
            Next

            Return prepared
        End Function

        ' Canonical, agnostic skill resolution: try the name exactly as provided first, then
        ' fall back to a single "skill_" prefix strip only when that stripped name resolves.
        Private Shared Function ResolveSkillForInvocation(ByRef name As System.String) As SkillDescriptor
            Dim skill As SkillDescriptor = AgentResources.FindSkill(name)

            If skill Is Nothing AndAlso
               name IsNot Nothing AndAlso
               name.StartsWith("skill_", System.StringComparison.OrdinalIgnoreCase) Then

                Dim strippedName As System.String = name.Substring("skill_".Length)
                If Not System.String.IsNullOrWhiteSpace(strippedName) Then
                    Dim strippedSkill As SkillDescriptor = AgentResources.FindSkill(strippedName)
                    If strippedSkill IsNot Nothing Then
                        name = strippedName
                        skill = strippedSkill
                    End If
                End If
            End If

            Return skill
        End Function

        ''' <summary>
        ''' Creates the exact opaque final-artifact slot contract for a skill declaration.
        ''' Slot identity is host-owned: the model may omit expected_artifacts entirely and
        ''' any supplied ids are normalized away. This keeps deliverable identity deterministic
        ''' and independent from filenames, extensions, templates, providers, or model behavior.
        ''' </summary>
        Private Shared Sub NormalizeHostOwnedDeclaredDeliverableContract(
            skill As SkillDescriptor,
            arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object))

            If skill Is Nothing OrElse arguments Is Nothing Then Return

            Dim requiredCount As System.Int32 = GetDeclaredDeliverableCount(skill)
            If requiredCount <= 0 Then Return

            Dim slots As New System.Collections.Generic.List(Of System.Collections.Generic.Dictionary(Of System.String, System.Object))()
            For index As System.Int32 = 1 To requiredCount
                slots.Add(
                    New System.Collections.Generic.Dictionary(Of System.String, System.Object)(System.StringComparer.Ordinal) From {
                        {"logical_deliverable_id", "deliverable-" & index.ToString("D3", System.Globalization.CultureInfo.InvariantCulture)},
                        {"output_slot_id", "slot-" & index.ToString("D3", System.Globalization.CultureInfo.InvariantCulture)}
                    })
            Next

            arguments("expected_artifacts") = slots
        End Sub

        ''' <summary>
        ''' Enforces a skill-declared final-deliverable count at skill invocation time.
        ''' This makes the expected-artifact contract authoritative before any producer runs,
        ''' so legacy staging files cannot later satisfy or widen the requested output set.
        ''' </summary>
        Public Shared Function ValidateDeclaredDeliverableContract(
            skill As SkillDescriptor,
            arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object),
            ByRef failureReason As System.String) As System.Boolean

            failureReason = System.String.Empty

            Dim requiredCount As System.Int32 =
                GetDeclaredDeliverableCount(skill)

            If requiredCount <= 0 Then Return True

            Dim raw As System.Object = Nothing
            If arguments Is Nothing OrElse
               Not arguments.TryGetValue("expected_artifacts", raw) OrElse
               raw Is Nothing Then

                failureReason =
                    "The host-owned expected_artifacts contract was not initialized for deliverable-count=" &
                    requiredCount.ToString(System.Globalization.CultureInfo.InvariantCulture) & "."
                Return False
            End If

            Dim token As Newtonsoft.Json.Linq.JToken = Nothing
            Try
                token = Newtonsoft.Json.Linq.JToken.FromObject(raw)
            Catch ex As System.Exception
                failureReason = "expected_artifacts could not be parsed as an array."
                Return False
            End Try

            If token Is Nothing OrElse token.Type <> Newtonsoft.Json.Linq.JTokenType.Array Then
                failureReason = "expected_artifacts must be an array."
                Return False
            End If

            Dim array As Newtonsoft.Json.Linq.JArray =
                DirectCast(token, Newtonsoft.Json.Linq.JArray)

            If array.Count <> requiredCount Then
                failureReason =
                    "This skill requires exactly " &
                    requiredCount.ToString(System.Globalization.CultureInfo.InvariantCulture) &
                    " expected final artifact slot(s), but " &
                    array.Count.ToString(System.Globalization.CultureInfo.InvariantCulture) &
                    " were declared."
                Return False
            End If

            Dim seen As New System.Collections.Generic.HashSet(Of System.String)(
                System.StringComparer.Ordinal)

            For Each item As Newtonsoft.Json.Linq.JToken In array
                Dim obj As Newtonsoft.Json.Linq.JObject =
                    TryCast(item, Newtonsoft.Json.Linq.JObject)

                If obj Is Nothing Then
                    failureReason = "Every expected_artifacts item must be an object."
                    Return False
                End If

                Dim logicalId As System.String =
                    If(obj.Value(Of System.String)("logical_deliverable_id"), "").Trim()

                Dim slotId As System.String =
                    If(obj.Value(Of System.String)("output_slot_id"), "").Trim()

                If logicalId = "" OrElse slotId = "" Then
                    failureReason =
                        "Every expected_artifacts item requires non-empty opaque logical_deliverable_id and output_slot_id values."
                    Return False
                End If

                Dim pairKey As System.String =
                    logicalId & System.Char.ConvertFromUtf32(&H1F) & slotId

                If Not seen.Add(pairKey) Then
                    failureReason =
                        "expected_artifacts contains a duplicate logical_deliverable_id/output_slot_id pair."
                    Return False
                End If
            Next

            Return True
        End Function

        ''' <summary>
        ''' Returns True only for a successful host-generated skill payload whose frontmatter
        ''' declared a positive exact final-deliverable count. Hosts use this after registering
        ''' the invocation's expected_artifacts to lock that slot set for the remainder of the run.
        ''' </summary>
        Public Shared Function ResponseDeclaresFixedDeliverableContract(responseText As System.String) As System.Boolean
            If System.String.IsNullOrWhiteSpace(responseText) Then Return False

            Try
                Dim obj As Newtonsoft.Json.Linq.JObject =
                    Newtonsoft.Json.Linq.JObject.Parse(responseText)

                Dim token As Newtonsoft.Json.Linq.JToken =
                    obj("declared_deliverable_count")

                If token Is Nothing Then Return False

                Dim count As System.Int32 = 0
                If Not System.Int32.TryParse(
                    token.ToString(),
                    System.Globalization.NumberStyles.Integer,
                    System.Globalization.CultureInfo.InvariantCulture,
                    count) Then

                    Return False
                End If

                Return count > 0
            Catch ex As System.Exception
                Return False
            End Try
        End Function

        Public Shared Function GetDeclaredRequiredSuccessfulToolsFromResponse(
            responseText As System.String) As System.Collections.Generic.List(Of System.String)

            Dim result As New System.Collections.Generic.List(Of System.String)()
            If System.String.IsNullOrWhiteSpace(responseText) Then Return result

            Try
                Dim obj As Newtonsoft.Json.Linq.JObject = Newtonsoft.Json.Linq.JObject.Parse(responseText)
                Dim token As Newtonsoft.Json.Linq.JToken = obj("declared_required_successful_tools")
                If token Is Nothing OrElse token.Type <> Newtonsoft.Json.Linq.JTokenType.Array Then Return result

                Dim seen As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
                For Each item As Newtonsoft.Json.Linq.JToken In DirectCast(token, Newtonsoft.Json.Linq.JArray)
                    If item Is Nothing OrElse item.Type = Newtonsoft.Json.Linq.JTokenType.Null Then Continue For
                    Dim toolName As System.String = item.ToString().Trim()
                    If toolName = System.String.Empty Then Continue For
                    If Not System.Text.RegularExpressions.Regex.IsMatch(toolName, "^[A-Za-z][A-Za-z0-9_.-]{0,127}$") Then Continue For
                    If seen.Add(toolName) Then result.Add(toolName)
                Next
            Catch ex As System.Exception
            End Try

            Return result
        End Function

        Public Shared Function GetDeclaredRequiredSuccessfulToolsBeforeFinalMutationFromResponse(
            responseText As System.String) As System.Collections.Generic.List(Of System.String)

            Dim result As New System.Collections.Generic.List(Of System.String)()
            If System.String.IsNullOrWhiteSpace(responseText) Then Return result

            Try
                Dim obj As Newtonsoft.Json.Linq.JObject = Newtonsoft.Json.Linq.JObject.Parse(responseText)
                Dim token As Newtonsoft.Json.Linq.JToken = obj("declared_required_successful_tools_before_final_mutation")
                If token Is Nothing OrElse token.Type <> Newtonsoft.Json.Linq.JTokenType.Array Then Return result

                Dim seen As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
                For Each item As Newtonsoft.Json.Linq.JToken In DirectCast(token, Newtonsoft.Json.Linq.JArray)
                    If item Is Nothing OrElse item.Type = Newtonsoft.Json.Linq.JTokenType.Null Then Continue For
                    Dim toolName As System.String = item.ToString().Trim()
                    If toolName = System.String.Empty Then Continue For
                    If Not System.Text.RegularExpressions.Regex.IsMatch(toolName, "^[A-Za-z][A-Za-z0-9_.-]{0,127}$") Then Continue For
                    If seen.Add(toolName) Then result.Add(toolName)
                Next
            Catch ex As System.Exception
            End Try

            Return result
        End Function

        Public Shared Function GetDeclaredDeliverableRequiredEffectsFromResponse(
            responseText As System.String) As System.Collections.Generic.List(Of System.String)

            Dim result As New System.Collections.Generic.List(Of System.String)()
            If System.String.IsNullOrWhiteSpace(responseText) Then Return result

            Try
                Dim obj As Newtonsoft.Json.Linq.JObject = Newtonsoft.Json.Linq.JObject.Parse(responseText)
                Dim token As Newtonsoft.Json.Linq.JToken = obj("declared_deliverable_required_effects")
                If token Is Nothing OrElse token.Type <> Newtonsoft.Json.Linq.JTokenType.Array Then Return result

                Dim seen As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
                For Each item As Newtonsoft.Json.Linq.JToken In DirectCast(token, Newtonsoft.Json.Linq.JArray)
                    If item Is Nothing OrElse item.Type = Newtonsoft.Json.Linq.JTokenType.Null Then Continue For
                    Dim effect As System.String = item.ToString().Trim().ToLowerInvariant()
                    If effect = System.String.Empty Then Continue For
                    If Not System.Text.RegularExpressions.Regex.IsMatch(effect, "^[a-z][a-z0-9_.-]{0,63}$") Then Continue For
                    If seen.Add(effect) Then result.Add(effect)
                Next
            Catch ex As System.Exception
            End Try

            Return result
        End Function

        ' Descriptive data only. An inspection neither invokes a skill nor normalizes
        ' its arguments, registers slots, activates tools or changes session state.
        Friend Shared Function InspectRegisteredSkill(toolName As System.String) As Newtonsoft.Json.Linq.JObject
            Dim selected As SkillDescriptor = Nothing
            For Each candidate In AgentResources.Skills
                If candidate Is Nothing OrElse Not System.String.Equals(ToolRegistryBuilder.BuildSkillToolName(candidate.Name), toolName,
                    System.StringComparison.OrdinalIgnoreCase) Then Continue For
                If selected IsNot Nothing Then Return Nothing
                selected = candidate
            Next
            If selected Is Nothing Then Return Nothing
            Return New Newtonsoft.Json.Linq.JObject(
                New Newtonsoft.Json.Linq.JProperty("mode", "inspection_only"),
                New Newtonsoft.Json.Linq.JProperty("skill", selected.Name),
                New Newtonsoft.Json.Linq.JProperty("directory", selected.DirectoryPath),
                New Newtonsoft.Json.Linq.JProperty("reference_text", selected.LoadBody()),
                New Newtonsoft.Json.Linq.JProperty("references", Newtonsoft.Json.Linq.JArray.FromObject(InventoryDir(selected.ReferencesDir))))
        End Function

        Private Shared Function InventoryDir(dir As String) As List(Of Object)
            Dim list As New List(Of Object)
            If String.IsNullOrWhiteSpace(dir) OrElse Not Directory.Exists(dir) Then Return list
            Try
                For Each f In Directory.EnumerateFiles(dir, "*", SearchOption.AllDirectories)
                    Try
                        Dim fi As New FileInfo(f)
                        Dim rel = f.Substring(dir.Length).TrimStart(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
                        list.Add(New With {
                            Key .path = rel,
                            Key .size = fi.Length
                        })
                    Catch
                    End Try
                Next
            Catch
            End Try
            Return list
        End Function

        Private Shared Function InventoryDiagnosticsDir(dir As String, prefix As String) As List(Of Object)
            Dim list As New List(Of Object)
            If String.IsNullOrWhiteSpace(dir) OrElse Not Directory.Exists(dir) Then Return list

            Try
                Dim files As New List(Of FileInfo)(
                    New DirectoryInfo(dir).EnumerateFiles(prefix & "*.txt", SearchOption.TopDirectoryOnly))

                files.Sort(Function(a, b) b.LastWriteTimeUtc.CompareTo(a.LastWriteTimeUtc))

                For Each fi In files
                    Try
                        list.Add(New With {
                            Key .path = fi.Name,
                            Key .size = fi.Length,
                            Key .last_write_utc = fi.LastWriteTimeUtc.ToString("yyyy-MM-ddTHH:mm:ssZ")
                        })
                    Catch
                    End Try
                Next
            Catch
            End Try

            Return list
        End Function

        Private Shared Function GetStr(args As IDictionary(Of String, Object), name As String) As String
            If args Is Nothing Then Return ""
            Dim v As Object = Nothing
            If Not args.TryGetValue(name, v) OrElse v Is Nothing Then Return ""
            Return System.Convert.ToString(v)
        End Function

    End Class

End Namespace
