' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: ArtifactDelivery.vb
'
' Purpose:
'   Provides the shared, host-agnostic artifact registry and delivery-selection
'   semantics used by Word, Outlook Local Agent, and Outlook AutoPilot.
'
'   The class separates three independent concerns:
'
'     1. Storage location
'        Where an artifact physically exists, for example:
'          - session / staging area
'          - connected persistent workspace
'          - another host-managed location
'
'     2. Artifact lifecycle
'        What role the artifact currently has:
'          - Working
'          - Intermediate
'          - Final
'          - Superseded
'
'     3. Delivery intent
'        Whether the artifact is intended to be surfaced to the user:
'          - None
'          - DeliverToUser
'          - PersistOnly
'          - DeliverAndPersist
'
' Architecture:
'   Design rules:
'   - Storage location does NOT determine whether a file is a deliverable.
'   - Files may be created temporarily in both staging and a connected workspace.
'   - Multiple files may legitimately belong to one logical deliverable.
'   - Logical deliverables therefore support multiple opaque output slots.
'   - Supersession is evaluated per explicitly identified output slot, not per
'     filename or per logical deliverable as a whole.
'   - Different output slots remain simultaneously deliverable.
'   - Legacy path-only outputs may be tracked as Intermediate state, but they
'     can never establish user-final delivery without explicit opaque IDs.
'
' No-heuristics contract:
'   This implementation MUST NOT infer logical identity, output roles, finality,
'   supersession, or equivalence from:
'
'     - filenames
'     - extensions
'     - directory names
'     - "(2)" or other collision suffixes
'     - "_final", "_markup", "_v2", etc.
'     - source-path similarity
'     - tool names
'     - prompt similarity
'     - semantic similarity of file contents
'
'   Supersession is allowed only from explicit machine-readable identity:
'
'     - LogicalDeliverableId + OutputSlotId
'       and/or
'     - SupersedesArtifactId
'
' Explicit artifact contract for tool authors:
'   File-producing tools SHOULD return an optional `artifacts` array when they
'   can describe their outputs precisely.
'
'   Example:
'
'     {
'       "artifacts": [
'         {
'           "artifact_id": "review-clean-2",
'           "logical_deliverable_id": "review-1",
'           "output_slot_id": "clean",
'           "path": "...",
'           "state": "final",
'           "delivery_intent": "deliver_to_user",
'           "storage_kind": "connected_workspace",
'           "supersedes_artifact_id": "review-clean-1"
'         },
'         {
'           "artifact_id": "review-markup-1",
'           "logical_deliverable_id": "review-1",
'           "output_slot_id": "markup",
'           "path": "...",
'           "state": "final",
'           "delivery_intent": "deliver_to_user",
'           "storage_kind": "session_staging"
'         }
'       ]
'     }
'
' Tool-author guidance:
'   - artifact_id:
'       Opaque identifier for one physical artifact/version.
'       Do not derive it from the filename unless that is already the tool's
'       explicit identity model.
'
'   - logical_deliverable_id:
'       Opaque identifier for the user-level logical result.
'       Several output slots may belong to the same logical deliverable.
'
'   - output_slot_id:
'       Opaque identifier for one independently deliverable output position.
'       Examples such as "clean" or "markup" are allowed, but SharedLibrary
'       treats the value as opaque and never interprets its meaning.
'
'   - supersedes_artifact_id:
'       Optional exact artifact id replaced by the new artifact.
'
'   - state:
'       working | intermediate | final | superseded
'
'   - delivery_intent:
'       none | deliver_to_user | persist_only | deliver_and_persist
'
'   - storage_kind:
'       session_staging | connected_workspace | host_managed | unknown
'
'   A tool that creates several legitimate outputs SHOULD emit one artifact
'   entry per output. It MUST NOT combine them into one slot merely because they
'   share a source or basename.
'
'   A tool that creates temporary files SHOULD register them as Working or
'   Intermediate with no delivery intent if explicit registration is useful.
'   Temporary files are permitted in both staging and connected workspaces.
'
' Legacy compatibility:
'   Tools that do not yet implement the explicit `artifacts` contract may
'   continue returning existing fields such as:
'
'       output_file_path
'       output_files
'       created
'       saved
'       exported
'
'   Legacy outputs may be preserved conservatively as non-deliverable
'   Intermediate state. SharedLibrary never promotes them to user Finals and
'   never infers identity from their paths.
'
' Delivery boundary:
'   ArtifactDelivery decides WHICH artifacts are current user deliverables.
'   It does not perform host-specific transport.
'
'   - Word may copy selected artifacts to Desktop.
'   - Outlook Local Agent may surface/copy selected artifacts.
'   - AutoPilot may materialize selected workspace artifacts into its secure
'     per-mail staging directory and attach them to the reply.
'
'   Host-specific copying, attachment creation, security boundaries, and UI
'   presentation remain outside this class.
'
' Security:
'   Artifact registration does not weaken host path/security policies.
'   A registered workspace artifact may still require host-side materialization
'   into a permitted delivery area before transport.
'
' =============================================================================

Option Strict On
Option Explicit On

Imports System.IO
Imports System.Collections.Generic
Imports System.Linq
Imports Newtonsoft.Json.Linq

Namespace Agents

    Public Enum ArtifactLifecycleState
        Working = 0
        Intermediate = 1
        Final = 2
        Superseded = 3
    End Enum

    Public Enum ArtifactDeliveryIntent
        None = 0
        DeliverToUser = 1
        PersistOnly = 2
        DeliverAndPersist = 3
    End Enum

    Public Enum ArtifactStorageKind
        Unknown = 0
        SessionStaging = 1
        ConnectedWorkspace = 2
        HostManaged = 3
    End Enum

    Public NotInheritable Class ArtifactRegistration
        Public Property ArtifactId As String = ""
        Public Property LogicalDeliverableId As String = ""
        Public Property OutputSlotId As String = ""
        Public Property Path As String = ""
        Public Property LifecycleState As ArtifactLifecycleState = ArtifactLifecycleState.Intermediate
        Public Property DeliveryIntent As ArtifactDeliveryIntent = ArtifactDeliveryIntent.None
        Public Property StorageKind As ArtifactStorageKind = ArtifactStorageKind.Unknown
        Public Property SupersedesArtifactId As String = ""
        Public Property IsExplicitContract As Boolean = True
    End Class


    ' <summary>
    ' Validated optional explicit artifact metadata supplied to a legacy-compatible
    ' single-file producer. A Nothing instance means the call intentionally uses the
    ' existing legacy protocol. No identity is ever inferred from the output path.
    ' </summary>
    Public NotInheritable Class OptionalToolArtifactMetadata
        Public Property ArtifactId As String = ""
        Public Property LogicalDeliverableId As String = ""
        Public Property OutputSlotId As String = ""
        Public Property SupersedesArtifactId As String = ""
        Public Property State As String = ""
        Public Property DeliveryIntent As String = ""
        Public Property StorageKind As String = ""

        Public Function BuildArtifact(outputPath As String) As JObject
            Return New JObject From {
                {"artifact_id", ArtifactId},
                {"logical_deliverable_id", LogicalDeliverableId},
                {"output_slot_id", OutputSlotId},
                {"path", If(outputPath, "")},
                {"state", State},
                {"delivery_intent", DeliveryIntent},
                {"storage_kind", StorageKind},
                {"supersedes_artifact_id", SupersedesArtifactId}
            }
        End Function

        Public ReadOnly Property ProducesUserDeliverable As Boolean
            Get
                Return System.String.Equals(State, "final", System.StringComparison.Ordinal) AndAlso
                       (System.String.Equals(DeliveryIntent, "deliver_to_user", System.StringComparison.Ordinal) OrElse
                        System.String.Equals(DeliveryIntent, "deliver_and_persist", System.StringComparison.Ordinal))
            End Get
        End Property

        Public ReadOnly Property ProducesIntermediateData As Boolean
            Get
                Return System.String.Equals(State, "working", System.StringComparison.Ordinal) OrElse
                       System.String.Equals(State, "intermediate", System.StringComparison.Ordinal)
            End Get
        End Property
    End Class

    Public NotInheritable Class ArtifactDelivery

        Public NotInheritable Class IncompleteExpectedOutputsException
            Inherits System.InvalidOperationException

            Public Sub New()
                MyBase.New("At least one requested result file is missing a verified final version. The output set is incomplete.")
            End Sub
        End Class

        ''' <summary>
        ''' Returns True when a caller supplied any explicit artifact-identity field.
        ''' This is intentionally broader than a complete identity check: a partial identity
        ''' still crosses the explicit-contract boundary and must be normalized or validated.
        ''' </summary>
        Public Shared Function HasExplicitArtifactIdentityArguments(
            arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object)) As System.Boolean

            If arguments Is Nothing Then Return False

            Return arguments.ContainsKey("artifact_id") OrElse
                   arguments.ContainsKey("logical_deliverable_id") OrElse
                   arguments.ContainsKey("output_slot_id") OrElse
                   arguments.ContainsKey("supersedes_artifact_id")
        End Function
        Private Sub New()
        End Sub


        ' <summary>
        ' Returns True when a structured tool result explicitly declares an artifacts
        ' property, even when that property is malformed or empty. Once declared, the
        ' explicit protocol is authoritative and callers must not downgrade the same
        ' physical side effect to legacy path-only delivery.
        ' </summary>
        Public Shared Function DeclaresExplicitArtifacts(rootObject As JObject,
                                                         resultObject As JObject) As Boolean
            Return ObjectDeclaresArtifacts(rootObject) OrElse ObjectDeclaresArtifacts(resultObject)
        End Function

        Public Shared Function ResponseDeclaresExplicitArtifacts(responseText As String) As Boolean
            If String.IsNullOrWhiteSpace(responseText) Then Return False

            Try
                Dim token As JToken = JToken.Parse(responseText)
                Dim rootObject As JObject = TryCast(token, JObject)
                If rootObject Is Nothing Then Return False

                Dim resultObject As JObject = TryCast(rootObject("result"), JObject)
                Return DeclaresExplicitArtifacts(rootObject, resultObject)
            Catch ex As System.Exception
                Return False
            End Try
        End Function

        ' <summary>
        ' Validates optional explicit artifact metadata for a single physical output.
        ' Calls that provide no artifact metadata remain fully legacy-compatible. When
        ' any explicit artifact field is present, all opaque identity/finality metadata
        ' must be self-consistent before the producer performs its file side effect.
        ' </summary>

        Public Shared Function EnableOptionalSingleFileArtifactProtocol(tool As SharedLibrary.ModelConfig) As SharedLibrary.ModelConfig
            If tool Is Nothing OrElse System.String.IsNullOrWhiteSpace(tool.ToolDefinition) Then Return tool

            Try
                Dim root As Newtonsoft.Json.Linq.JObject = Newtonsoft.Json.Linq.JObject.Parse(tool.ToolDefinition)
                Dim parameters As Newtonsoft.Json.Linq.JObject = TryCast(root("parameters"), Newtonsoft.Json.Linq.JObject)
                If parameters Is Nothing Then
                    parameters = New Newtonsoft.Json.Linq.JObject()
                    root("parameters") = parameters
                End If

                Dim properties As Newtonsoft.Json.Linq.JObject = TryCast(parameters("properties"), Newtonsoft.Json.Linq.JObject)
                If properties Is Nothing Then
                    properties = New Newtonsoft.Json.Linq.JObject()
                    parameters("properties") = properties
                End If

                If properties("repair_of_failure") Is Nothing Then
                    properties("repair_of_failure") = New Newtonsoft.Json.Linq.JObject(
                        New Newtonsoft.Json.Linq.JProperty("type", "integer"),
                        New Newtonsoft.Json.Linq.JProperty("minimum", 1),
                        New Newtonsoft.Json.Linq.JProperty("description", "For a corrected retry only: copy the exact host failure_sequence from the failed result. Repair that same work with this same tool; retain its operation/step and output slot when present. Never use this to waive unrelated work."))
                End If
                If properties("artifact_id") Is Nothing Then properties("artifact_id") = New Newtonsoft.Json.Linq.JObject(New Newtonsoft.Json.Linq.JProperty("type", "string"))
                If properties("logical_deliverable_id") Is Nothing Then properties("logical_deliverable_id") = New Newtonsoft.Json.Linq.JObject(New Newtonsoft.Json.Linq.JProperty("type", "string"))
                If properties("output_slot_id") Is Nothing Then properties("output_slot_id") = New Newtonsoft.Json.Linq.JObject(New Newtonsoft.Json.Linq.JProperty("type", "string"))
                If properties("supersedes_artifact_id") Is Nothing Then properties("supersedes_artifact_id") = New Newtonsoft.Json.Linq.JObject(New Newtonsoft.Json.Linq.JProperty("type", "string"))
                If properties("artifact_state") Is Nothing Then properties("artifact_state") = New Newtonsoft.Json.Linq.JObject(New Newtonsoft.Json.Linq.JProperty("type", "string"), New Newtonsoft.Json.Linq.JProperty("enum", New Newtonsoft.Json.Linq.JArray("working", "intermediate", "final")))
                If properties("artifact_delivery_intent") Is Nothing Then properties("artifact_delivery_intent") = New Newtonsoft.Json.Linq.JObject(New Newtonsoft.Json.Linq.JProperty("type", "string"), New Newtonsoft.Json.Linq.JProperty("enum", New Newtonsoft.Json.Linq.JArray("none", "deliver_to_user", "persist_only", "deliver_and_persist")))
                If properties("storage_kind") Is Nothing Then properties("storage_kind") = New Newtonsoft.Json.Linq.JObject(New Newtonsoft.Json.Linq.JProperty("type", "string"), New Newtonsoft.Json.Linq.JProperty("enum", New Newtonsoft.Json.Linq.JArray("session_staging", "connected_workspace", "host_managed", "unknown")))
                If properties("expected_artifacts") Is Nothing Then
                    properties("expected_artifacts") = New Newtonsoft.Json.Linq.JObject(
                        New Newtonsoft.Json.Linq.JProperty("type", "array"),
                        New Newtonsoft.Json.Linq.JProperty("items", New Newtonsoft.Json.Linq.JObject(
                            New Newtonsoft.Json.Linq.JProperty("type", "object"),
                            New Newtonsoft.Json.Linq.JProperty("properties", New Newtonsoft.Json.Linq.JObject(
                                New Newtonsoft.Json.Linq.JProperty("logical_deliverable_id", New Newtonsoft.Json.Linq.JObject(New Newtonsoft.Json.Linq.JProperty("type", "string"))),
                                New Newtonsoft.Json.Linq.JProperty("output_slot_id", New Newtonsoft.Json.Linq.JObject(New Newtonsoft.Json.Linq.JProperty("type", "string"))),
                                New Newtonsoft.Json.Linq.JProperty("delivery_group_id", New Newtonsoft.Json.Linq.JObject(
                                    New Newtonsoft.Json.Linq.JProperty("type", "string"),
                                    New Newtonsoft.Json.Linq.JProperty("description", "Optional stable atomic delivery group. Supply on EVERY expected slot only when groups are explicitly independent. Same group delivers together; omitted group keeps the whole output contract atomic. Never invent independence to bypass an error."))),
                                New Newtonsoft.Json.Linq.JProperty("required_effects", New Newtonsoft.Json.Linq.JObject(
                                    New Newtonsoft.Json.Linq.JProperty("type", "array"),
                                    New Newtonsoft.Json.Linq.JProperty("items", New Newtonsoft.Json.Linq.JObject(New Newtonsoft.Json.Linq.JProperty("type", "string"))),
                                    New Newtonsoft.Json.Linq.JProperty("description", "Optional opaque host-verified completion effects required for this slot. materialized is always implicit."))))),
                            New Newtonsoft.Json.Linq.JProperty("required", New Newtonsoft.Json.Linq.JArray("logical_deliverable_id", "output_slot_id")))))
                End If

                tool.ToolDefinition = root.ToString(Newtonsoft.Json.Formatting.None)

                Dim artifactProtocolGuidance As String =
                    " EXPLICIT ARTIFACT RULES: Artifact metadata is for calls that actually create or mutate a physical output. Result-only inspection/calculation calls must omit artifact identity/finality metadata and do not need an output file. " &
                    "When no locked expected-output slot exists and you opt into explicit artifact identity, artifact_id, logical_deliverable_id, and output_slot_id must be opaque stable IDs and must be supplied together. " &
                    "When the host already locked exactly one expected-output slot, keep that logical slot stable and do not invent physical artifact_id/supersedes revisions; the host owns those revisions and may bind a genuine producer call automatically. " &
                    "Use artifact_delivery_intent='deliver_to_user' or 'deliver_and_persist' ONLY with artifact_state='final'. " &
                    "A user-facing Final requires expected_artifacts containing the COMPLETE expected output-slot set for the current run/delegation; each slot may also declare required_effects. " &
                    "For mutation tools that can return status='partial' or status='none', do not treat that physical file as complete: retry only the unresolved operations. " &
                    "The runtime defensively downgrades an incomplete mutation result to an intermediate, non-user-deliverable artifact even if the call requested Final."

                If System.String.IsNullOrWhiteSpace(tool.ToolInstructionsPrompt) Then
                    tool.ToolInstructionsPrompt = If(tool.ToolName, "") & ":" & artifactProtocolGuidance
                ElseIf tool.ToolInstructionsPrompt.IndexOf("EXPLICIT ARTIFACT RULES:", System.StringComparison.Ordinal) < 0 Then
                    tool.ToolInstructionsPrompt &= artifactProtocolGuidance
                End If

                If System.String.IsNullOrWhiteSpace(tool.CapabilityTags) Then
                    tool.CapabilityTags = "artifact_generation"
                ElseIf tool.CapabilityTags.IndexOf("artifact_generation", System.StringComparison.OrdinalIgnoreCase) < 0 Then
                    tool.CapabilityTags &= ",artifact_generation"
                End If
            Catch
                ' Schema augmentation must never make an otherwise valid legacy tool unavailable.
            End Try

            Return tool
        End Function

        Public Shared Function AttachOptionalSingleFileArtifactToResult(resultJson As String,
                                                                         metadata As OptionalToolArtifactMetadata,
                                                                         physicalPath As String) As String
            If metadata Is Nothing Then Return resultJson
            If System.String.IsNullOrWhiteSpace(physicalPath) OrElse Not System.IO.File.Exists(physicalPath) Then Return resultJson

            Dim obj As Newtonsoft.Json.Linq.JObject = Nothing
            Try
                obj = TryCast(Newtonsoft.Json.Linq.JToken.Parse(If(resultJson, "")), Newtonsoft.Json.Linq.JObject)
            Catch
            End Try
            If obj Is Nothing Then obj = New Newtonsoft.Json.Linq.JObject(New Newtonsoft.Json.Linq.JProperty("summary", If(resultJson, "")))

            Dim effectiveMetadata As OptionalToolArtifactMetadata = metadata
            Dim incompleteMutationResult As Boolean = IsIncompleteMutationResult(obj)

            If incompleteMutationResult AndAlso
               System.String.Equals(metadata.State, "final", System.StringComparison.Ordinal) Then

                Dim downgradedIntent As String = "none"

                If System.String.Equals(metadata.DeliveryIntent, "persist_only", System.StringComparison.Ordinal) OrElse
                   System.String.Equals(metadata.DeliveryIntent, "deliver_and_persist", System.StringComparison.Ordinal) Then
                    downgradedIntent = "persist_only"
                End If

                effectiveMetadata = New OptionalToolArtifactMetadata With {
                    .ArtifactId = metadata.ArtifactId,
                    .LogicalDeliverableId = metadata.LogicalDeliverableId,
                    .OutputSlotId = metadata.OutputSlotId,
                    .SupersedesArtifactId = metadata.SupersedesArtifactId,
                    .State = "intermediate",
                    .DeliveryIntent = downgradedIntent,
                    .StorageKind = metadata.StorageKind
                }

                obj("artifact_finalization_deferred") = True
                obj("artifact_finalization_reason") =
                    "The mutation result is incomplete (status=partial/none or failed_count>0); the artifact was returned as intermediate and will not be delivered as a Final until the unresolved operations are completed."
            End If

            obj("produces_user_deliverable") = effectiveMetadata.ProducesUserDeliverable
            obj("produces_intermediate_data") = effectiveMetadata.ProducesIntermediateData
            obj("artifacts") = New Newtonsoft.Json.Linq.JArray(Newtonsoft.Json.Linq.JToken.FromObject(effectiveMetadata.BuildArtifact(physicalPath)))
            Return obj.ToString(Newtonsoft.Json.Formatting.None)
        End Function

        Private Shared Function IsIncompleteMutationResult(obj As Newtonsoft.Json.Linq.JObject) As Boolean
            If obj Is Nothing Then Return False

            Dim status As String = If(obj.Value(Of String)("status"), "").Trim()
            If System.String.Equals(status, "partial", System.StringComparison.OrdinalIgnoreCase) OrElse
               System.String.Equals(status, "none", System.StringComparison.OrdinalIgnoreCase) Then
                Return True
            End If

            Dim failedCountToken As Newtonsoft.Json.Linq.JToken = obj("failed_count")
            If failedCountToken IsNot Nothing Then
                Dim failedCount As Integer
                If System.Int32.TryParse(
                    failedCountToken.ToString(),
                    System.Globalization.NumberStyles.Integer,
                    System.Globalization.CultureInfo.InvariantCulture,
                    failedCount) AndAlso failedCount > 0 Then

                    Return True
                End If
            End If

            Return False
        End Function
        Public Shared Function TryPrepareOptionalToolArtifactMetadata(
            arguments As System.Collections.Generic.IDictionary(Of String, System.Object),
            defaultStorageKind As ArtifactStorageKind,
            ByRef metadata As OptionalToolArtifactMetadata,
            ByRef failureCode As String,
            ByRef failureMessage As String) As Boolean

            metadata = Nothing
            failureCode = ""
            failureMessage = ""

            If arguments Is Nothing Then Return True

            Dim artifactId As String = GetArgumentString(arguments, "artifact_id")
            Dim logicalId As String = GetArgumentString(arguments, "logical_deliverable_id")
            Dim slotId As String = GetArgumentString(arguments, "output_slot_id")
            Dim supersedesId As String = GetArgumentString(arguments, "supersedes_artifact_id")
            Dim stateText As String = GetArgumentString(arguments, "artifact_state")
            Dim intentText As String = GetArgumentString(arguments, "artifact_delivery_intent")
            Dim storageText As String = GetArgumentString(arguments, "storage_kind")

            Dim expectedRaw As System.Object = Nothing
            Dim hasExpectedArtifacts As Boolean = arguments.TryGetValue("expected_artifacts", expectedRaw)

            Dim hasAnyExplicitIdentity As Boolean =
                artifactId <> "" OrElse logicalId <> "" OrElse slotId <> "" OrElse supersedesId <> ""

            ' Lifecycle/delivery hints without an explicit identity remain legacy-compatible.
            ' The sequencing validator already treats only the opaque identity fields as the
            ' opt-in boundary. Keeping the delivery preparation aligned prevents a harmless
            ' artifact_state/artifact_delivery_intent hint from causing a retry-loop failure.
            ' expected_artifacts by itself is orchestration context, not artifact identity.
            If Not hasAnyExplicitIdentity Then
                If hasExpectedArtifacts AndAlso
                   (System.String.Equals(stateText, "final", System.StringComparison.OrdinalIgnoreCase) OrElse
                    System.String.Equals(intentText, "deliver_to_user", System.StringComparison.OrdinalIgnoreCase) OrElse
                    System.String.Equals(intentText, "deliver_and_persist", System.StringComparison.OrdinalIgnoreCase)) Then
                    Dim expectedItems As Newtonsoft.Json.Linq.JArray = Nothing
                    Try
                        If expectedRaw IsNot Nothing Then
                            expectedItems = TryCast(Newtonsoft.Json.Linq.JToken.FromObject(expectedRaw), Newtonsoft.Json.Linq.JArray)
                        End If
                    Catch ex As System.Exception
                        expectedItems = Nothing
                    End Try
                    If expectedItems Is Nothing Then
                        failureCode = "invalid_expected_artifacts"
                        failureMessage = "expected_artifacts must be an array; use [] for an explicitly empty output contract."
                        Return False
                    End If
                    If expectedItems.Count = 0 Then Return True
                    failureCode = "explicit_artifact_identity_incomplete"
                    failureMessage = "A declared final output requires an unambiguous logical_deliverable_id/output_slot_id and artifact_id. Select exactly one expected output slot; do not execute an untracked final producer."
                    Return False
                End If
                Return True
            End If

            If artifactId = "" OrElse logicalId = "" OrElse slotId = "" Then
                failureCode = "explicit_artifact_identity_incomplete"
                failureMessage = "artifact_id, logical_deliverable_id, and output_slot_id are required together when explicit artifact metadata is used."
                Return False
            End If

            If supersedesId <> "" AndAlso System.String.Equals(artifactId, supersedesId, System.StringComparison.Ordinal) Then
                failureCode = "explicit_artifact_self_supersession"
                failureMessage = "supersedes_artifact_id must not equal artifact_id."
                Return False
            End If

            Dim parsedState As ArtifactLifecycleState
            If stateText = "" OrElse Not TryParseLifecycleState(stateText, parsedState) OrElse
               parsedState = ArtifactLifecycleState.Superseded Then

                failureCode = "invalid_artifact_state"
                failureMessage = "artifact_state must be working, intermediate, or final when this tool produces a file."
                Return False
            End If

            Dim parsedIntent As ArtifactDeliveryIntent
            If intentText = "" OrElse Not TryParseDeliveryIntent(intentText, parsedIntent) Then
                failureCode = "invalid_artifact_delivery_intent"
                failureMessage = "artifact_delivery_intent must be none, deliver_to_user, persist_only, or deliver_and_persist."
                Return False
            End If

            Dim hasUserDeliveryIntent As Boolean =
                parsedIntent = ArtifactDeliveryIntent.DeliverToUser OrElse
                parsedIntent = ArtifactDeliveryIntent.DeliverAndPersist

            If hasUserDeliveryIntent AndAlso parsedState <> ArtifactLifecycleState.Final Then
                failureCode = "invalid_artifact_delivery_state"
                failureMessage = "Only artifact_state=final may use a user-delivery intent."
                Return False
            End If

            Dim parsedStorage As ArtifactStorageKind = defaultStorageKind
            If storageText <> "" AndAlso Not TryParseStorageKind(storageText, parsedStorage) Then
                failureCode = "invalid_artifact_storage_kind"
                failureMessage = "storage_kind must be session_staging, connected_workspace, host_managed, or unknown."
                Return False
            End If

            storageText = StorageKindToProtocolValue(parsedStorage)

            Dim expectedToken As JToken = Nothing
            If hasExpectedArtifacts Then
                If expectedRaw Is Nothing Then
                    failureCode = "invalid_expected_artifacts"
                    failureMessage = "expected_artifacts must be a JSON array when supplied."
                    Return False
                End If

                Try
                    expectedToken = JToken.FromObject(expectedRaw)
                Catch ex As System.Exception
                    failureCode = "invalid_expected_artifacts"
                    failureMessage = "expected_artifacts could not be parsed as a JSON array."
                    Return False
                End Try

                If expectedToken Is Nothing OrElse expectedToken.Type <> JTokenType.Array Then
                    failureCode = "invalid_expected_artifacts"
                    failureMessage = "expected_artifacts must be a JSON array when supplied."
                    Return False
                End If
            End If

            Dim currentSlotDeclared As Boolean = False
            Dim expectedCount As Integer = 0

            If expectedToken IsNot Nothing Then
                For Each expectedItem As JToken In DirectCast(expectedToken, JArray)
                    Dim expectedObject As JObject = TryCast(expectedItem, JObject)
                    If expectedObject Is Nothing Then
                        failureCode = "invalid_expected_artifacts"
                        failureMessage = "Every expected_artifacts item must contain logical_deliverable_id and output_slot_id."
                        Return False
                    End If

                    Dim expectedLogicalId As String = If(expectedObject.Value(Of String)("logical_deliverable_id"), "").Trim()
                    Dim expectedSlotId As String = If(expectedObject.Value(Of String)("output_slot_id"), "").Trim()
                    If expectedLogicalId = "" OrElse expectedSlotId = "" Then
                        failureCode = "invalid_expected_artifacts"
                        failureMessage = "Every expected_artifacts item must contain non-empty logical_deliverable_id and output_slot_id."
                        Return False
                    End If

                    expectedCount += 1
                    If System.String.Equals(expectedLogicalId, logicalId, System.StringComparison.Ordinal) AndAlso
                       System.String.Equals(expectedSlotId, slotId, System.StringComparison.Ordinal) Then
                        currentSlotDeclared = True
                    End If
                Next
            End If

            If parsedState = ArtifactLifecycleState.Final AndAlso hasUserDeliveryIntent Then
                If expectedToken Is Nothing OrElse expectedCount = 0 Then
                    failureCode = "missing_expected_artifacts"
                    failureMessage = "A user-deliverable Final requires expected_artifacts containing the complete expected output-slot set."
                    Return False
                End If

                If Not currentSlotDeclared Then
                    failureCode = "current_output_slot_not_expected"
                    failureMessage = "The current logical_deliverable_id/output_slot_id pair must appear in expected_artifacts."
                    Return False
                End If
            End If

            metadata = New OptionalToolArtifactMetadata With {
                .ArtifactId = artifactId,
                .LogicalDeliverableId = logicalId,
                .OutputSlotId = slotId,
                .SupersedesArtifactId = supersedesId,
                .State = LifecycleStateToProtocolValue(parsedState),
                .DeliveryIntent = DeliveryIntentToProtocolValue(parsedIntent),
                .StorageKind = storageText
            }

            Return True
        End Function

        Public Shared Function Register(runState As ToolCallSequencing.ToolingRunState,
                                        registration As ArtifactRegistration) As ToolCallSequencing.DeliverableArtifact
            Dim rejection As ArtifactRegistrationRejection = Nothing
            Return Register(runState, registration, rejection)
        End Function

        Public NotInheritable Class ArtifactRegistrationRejection
            Public Property Code As System.String = ""
            Public Property Field As System.String = ""
            Public Property Detail As System.String = ""
        End Class

        Private Shared Function RejectRegistration(
            ByRef rejection As ArtifactRegistrationRejection,
            code As System.String, field As System.String, detail As System.String) As ToolCallSequencing.DeliverableArtifact
            rejection = New ArtifactRegistrationRejection With {.Code = code, .Field = field, .Detail = detail}
            Try
                System.Diagnostics.Trace.TraceWarning("Artifact registration rejected: " & code & "; field=" & field & "; " & detail)
            Catch
                ' A custom trace listener must not change a registration decision.
            End Try
            Return Nothing
        End Function

        Public Shared Function Register(runState As ToolCallSequencing.ToolingRunState,
                                        registration As ArtifactRegistration,
                                        ByRef rejection As ArtifactRegistrationRejection) As ToolCallSequencing.DeliverableArtifact
            rejection = Nothing
            If runState Is Nothing OrElse registration Is Nothing Then Return RejectRegistration(rejection, "artifact_registry_unavailable", "registration", "The host needs a run registry and registration metadata.")

            Dim rawPath As String = If(registration.Path, "").Trim()
            If rawPath = "" Then Return RejectRegistration(rejection, "artifact_path_missing", "path", "The producer supplied no file path.")

            Dim fullPath As String
            Try
                If Not System.IO.File.Exists(rawPath) Then Return RejectRegistration(rejection, "artifact_file_unavailable", "path", "The host cannot access the declared file: " & rawPath)
                fullPath = System.IO.Path.GetFullPath(rawPath)
            Catch ex As System.Exception
                Return RejectRegistration(rejection, "artifact_path_invalid", "path", ex.GetType().FullName & ": " & ex.Message)
            End Try

            If runState.RegisteredDeliverableArtifacts Is Nothing Then
                runState.RegisteredDeliverableArtifacts = New System.Collections.Generic.List(Of ToolCallSequencing.DeliverableArtifact)()
            End If

            Dim artifactId As String = If(registration.ArtifactId, "").Trim()
            Dim logicalId As String = If(registration.LogicalDeliverableId, "").Trim()
            Dim slotId As String = If(registration.OutputSlotId, "").Trim()
            Dim supersedesId As String = If(registration.SupersedesArtifactId, "").Trim()

            Dim hasAnyExplicitIdentity As Boolean =
                artifactId <> "" OrElse
                logicalId <> "" OrElse
                slotId <> "" OrElse
                supersedesId <> ""

            If hasAnyExplicitIdentity AndAlso
               (artifactId = "" OrElse logicalId = "" OrElse slotId = "") Then
                Return RejectRegistration(rejection, "artifact_identity_incomplete", "artifact_id/logical_deliverable_id/output_slot_id", "The producer must supply all three identity fields together.")
            End If

            Dim hasUserDeliveryIntent As Boolean =
                registration.DeliveryIntent = ArtifactDeliveryIntent.DeliverToUser OrElse
                registration.DeliveryIntent = ArtifactDeliveryIntent.DeliverAndPersist

            ' A user-delivery intent is meaningful only for an explicit current Final.
            ' Working/Intermediate/Superseded artifacts may be persisted, but they may
            ' never carry an instruction that would make them user-deliverable.
            If hasUserDeliveryIntent AndAlso
               registration.LifecycleState <> ArtifactLifecycleState.Final Then
                Return RejectRegistration(rejection, "artifact_delivery_state_conflict", "state/delivery_intent", "A user delivery intent requires a final artifact.")
            End If

            Dim isUserFacingFinal As Boolean =
                registration.LifecycleState = ArtifactLifecycleState.Final AndAlso
                hasUserDeliveryIntent

            ' User-facing finals require complete explicit opaque identity and must
            ' enter through an explicit artifact contract, never a legacy/path-only path.
            If isUserFacingFinal AndAlso
               (Not registration.IsExplicitContract OrElse
                artifactId = "" OrElse
                logicalId = "" OrElse
                slotId = "") Then
                Return RejectRegistration(rejection, "artifact_explicit_contract_required", "artifact_id", "A user-facing final requires a complete explicit artifact contract.")
            End If

            If runState.ExpectedDeliverableContractLocked AndAlso
               isUserFacingFinal AndAlso
               Not runState.IsExpectedDeliverableSlot(logicalId, slotId) Then
                Return RejectRegistration(rejection, "artifact_expected_slot_mismatch", "logical_deliverable_id/output_slot_id", "The locked output contract does not contain this slot.")
            End If

            Dim existing As ToolCallSequencing.DeliverableArtifact = Nothing

            ' Artifact identity comes ONLY from the explicit opaque artifact_id.
            ' Never merge registrations merely because their paths are equal.
            If artifactId <> "" Then
                existing = runState.RegisteredDeliverableArtifacts.FirstOrDefault(
                    Function(a)
                        Return a IsNot Nothing AndAlso
                               System.String.Equals(If(a.ArtifactId, ""), artifactId, System.StringComparison.Ordinal)
                    End Function)
            End If

            ' Once an artifact_id has been registered, its explicit identity and physical
            ' version binding are immutable. Path equality is used only as a consistency
            ' check for the SAME artifact_id; it never establishes artifact identity.
            If existing IsNot Nothing Then
                Dim existingLogicalId As String = If(existing.LogicalDeliverableId, "").Trim()
                Dim existingSlotId As String = If(existing.OutputSlotId, "").Trim()
                Dim existingSupersedesId As String = If(existing.SupersedesArtifactId, "").Trim()

                If Not System.String.Equals(
                    existingLogicalId,
                    logicalId,
                    System.StringComparison.Ordinal) Then
                    Return RejectRegistration(rejection, "artifact_logical_identity_conflict", "logical_deliverable_id", "An existing artifact_id identifies a different logical deliverable.")
                End If

                If Not System.String.Equals(
                    existingSlotId,
                    slotId,
                    System.StringComparison.Ordinal) Then
                    Return RejectRegistration(rejection, "artifact_slot_identity_conflict", "output_slot_id", "An existing artifact_id identifies a different output slot.")
                End If

                Dim existingPath As String = If(existing.SessionPath, "").Trim()
                If existingPath <> "" Then
                    Try
                        If Not System.String.Equals(
                            System.IO.Path.GetFullPath(existingPath),
                            fullPath,
                            System.StringComparison.OrdinalIgnoreCase) Then
                            Return RejectRegistration(rejection, "artifact_path_identity_conflict", "path", "An existing artifact_id identifies a different physical path.")
                        End If
                    Catch ex As System.Exception
                        Return RejectRegistration(rejection, "artifact_existing_path_invalid", "path", ex.GetType().FullName & ": " & ex.Message)
                    End Try
                End If

                ' The explicit revision edge is part of the immutable identity of this
                ' physical artifact/version. Replaying the same artifact_id may never add,
                ' remove, or redirect supersedes_artifact_id at a later lifecycle stage.
                If Not System.String.Equals(
                    existingSupersedesId,
                    supersedesId,
                    System.StringComparison.Ordinal) Then
                    Return RejectRegistration(rejection, "artifact_supersession_identity_conflict", "supersedes_artifact_id", "An existing artifact_id has a different revision predecessor.")
                End If

                ' Superseded versions are terminal. Re-registering an old artifact_id must
                ' never resurrect it or alter its delivery semantics.
                If existing.LifecycleState = ArtifactLifecycleState.Superseded Then
                    If registration.LifecycleState <> ArtifactLifecycleState.Superseded OrElse
                       existing.DeliveryIntent <> registration.DeliveryIntent Then
                        Return RejectRegistration(rejection, "artifact_superseded_terminal", "state", "A superseded artifact cannot regain delivery rights.")
                    End If
                End If

                ' Lifecycle is monotonic. Intermediate may never regress to Working.
                If existing.LifecycleState = ArtifactLifecycleState.Intermediate AndAlso
                   registration.LifecycleState = ArtifactLifecycleState.Working Then
                    Return RejectRegistration(rejection, "artifact_lifecycle_regression", "state", "An intermediate artifact cannot return to working state.")
                End If

                ' A current Final is terminal except for an explicit transition to Superseded.
                ' This keeps retries idempotent and prevents a later registration from
                ' downgrading or changing the delivery semantics of the same physical version.
                If existing.LifecycleState = ArtifactLifecycleState.Final Then
                    If registration.LifecycleState <> ArtifactLifecycleState.Final AndAlso
                       registration.LifecycleState <> ArtifactLifecycleState.Superseded Then
                        Return RejectRegistration(rejection, "artifact_final_state_regression", "state", "A final artifact can only remain final or become superseded.")
                    End If

                    If registration.LifecycleState = ArtifactLifecycleState.Final AndAlso
                       existing.DeliveryIntent <> registration.DeliveryIntent Then
                        Return RejectRegistration(rejection, "artifact_final_intent_conflict", "delivery_intent", "An existing final artifact has a different delivery intent.")
                    End If
                End If

                If existing.StorageKind <> ArtifactStorageKind.Unknown AndAlso
                   registration.StorageKind <> ArtifactStorageKind.Unknown AndAlso
                   existing.StorageKind <> registration.StorageKind Then
                    Return RejectRegistration(rejection, "artifact_storage_conflict", "storage_kind", "The producer supplied conflicting known storage kinds.")
                End If
            End If

            Dim finalHash As System.String = System.String.Empty
            Dim preservedRevisionPath As System.String = System.String.Empty
            If registration.LifecycleState = ArtifactLifecycleState.Final Then
                Try
                    finalHash = ComputeFileSha256(fullPath)
                    If existing IsNot Nothing AndAlso existing.LifecycleState = ArtifactLifecycleState.Final AndAlso
                       existing.VerifiedContentSha256 <> "" AndAlso
                       Not System.String.Equals(existing.VerifiedContentSha256, finalHash, System.StringComparison.Ordinal) Then Return RejectRegistration(rejection, "artifact_revision_changed", "path", "The current file hash differs from the registered final revision.")
                    If existing IsNot Nothing AndAlso existing.PreservedRevisionPath <> "" AndAlso
                       System.IO.File.Exists(existing.PreservedRevisionPath) AndAlso
                       System.String.Equals(ComputeFileSha256(existing.PreservedRevisionPath), finalHash, System.StringComparison.Ordinal) Then
                        preservedRevisionPath = existing.PreservedRevisionPath
                    Else
                        Dim workflowId As System.String = WorkflowContinuity.CurrentWorkflowId
                        If Not System.String.IsNullOrWhiteSpace(workflowId) Then
                            Dim checkpoint As System.String = WorkflowContinuity.GetCheckpointPath(workflowId)
                            Dim revisionDirectory As System.String = System.IO.Path.Combine(
                                System.IO.Path.GetDirectoryName(checkpoint), System.IO.Path.GetFileNameWithoutExtension(checkpoint) & "_artifacts",
                                "verified_revisions", System.Guid.NewGuid().ToString("N"))
                            System.IO.Directory.CreateDirectory(revisionDirectory)
                            ' Keep long display names out of the private retention path. The
                            ' public SessionPath and its filename remain unchanged.
                            preservedRevisionPath = System.IO.Path.Combine(revisionDirectory, "content" & System.IO.Path.GetExtension(fullPath))
                            System.IO.File.Copy(fullPath, preservedRevisionPath, overwrite:=False)
                            System.IO.Directory.SetLastWriteTimeUtc(
                                System.IO.Directory.GetParent(System.IO.Directory.GetParent(revisionDirectory).FullName).FullName,
                                System.DateTime.UtcNow)
                            If Not System.String.Equals(ComputeFileSha256(preservedRevisionPath), finalHash, System.StringComparison.Ordinal) Then Return RejectRegistration(rejection, "artifact_revision_copy_mismatch", "preserved_revision_path", "The retained copy differs from the source revision.")
                        End If
                    End If
                Catch ex As System.Exception
                    Return RejectRegistration(rejection, "artifact_revision_preservation_failed", "preserved_revision_path", ex.GetType().FullName & ": " & ex.Message)
                End Try
            End If

            Dim supersededArtifact As ToolCallSequencing.DeliverableArtifact = Nothing
            If supersedesId <> "" Then
                supersededArtifact = runState.RegisteredDeliverableArtifacts.FirstOrDefault(
                    Function(a)
                        Return a IsNot Nothing AndAlso
                               System.String.Equals(If(a.ArtifactId, ""), supersedesId, System.StringComparison.Ordinal)
                    End Function)

                ' An explicit supersession reference must resolve to another artifact in the
                ' exact same opaque logical-deliverable/output-slot pair.
                If supersededArtifact Is Nothing OrElse
                   Object.ReferenceEquals(supersededArtifact, existing) OrElse
                   logicalId = "" OrElse slotId = "" OrElse
                   Not System.String.Equals(If(supersededArtifact.LogicalDeliverableId, ""), logicalId, System.StringComparison.Ordinal) OrElse
                   Not System.String.Equals(If(supersededArtifact.OutputSlotId, ""), slotId, System.StringComparison.Ordinal) Then
                    Return RejectRegistration(rejection, "artifact_supersession_invalid", "supersedes_artifact_id", "The predecessor must identify a different artifact in the same logical output slot.")
                End If
            End If

            Dim inheritedVerifiedEffects As System.Collections.Generic.HashSet(Of System.String) = Nothing
            If supersededArtifact IsNot Nothing AndAlso
               registration.LifecycleState = ArtifactLifecycleState.Final AndAlso
               Not System.String.IsNullOrWhiteSpace(supersededArtifact.SessionPath) Then

                Try
                    If System.String.Equals(
                        System.IO.Path.GetFullPath(supersededArtifact.SessionPath),
                        fullPath,
                        System.StringComparison.OrdinalIgnoreCase) Then

                        inheritedVerifiedEffects =
                            New System.Collections.Generic.HashSet(Of System.String)(
                                If(supersededArtifact.VerifiedEffects,
                                   New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)),
                                System.StringComparer.OrdinalIgnoreCase)
                    End If
                Catch ex As System.Exception
                    inheritedVerifiedEffects = Nothing
                End Try

                supersededArtifact.LifecycleState = ArtifactLifecycleState.Superseded
                supersededArtifact.IsFinalDeliverable = False
                supersededArtifact.DeliveryIntent = ArtifactDeliveryIntent.None
            End If

            ' A new final for an explicitly identified slot supersedes older artifacts only
            ' within that exact same opaque slot. Sibling slots remain current.
            If registration.LifecycleState = ArtifactLifecycleState.Final AndAlso
               logicalId <> "" AndAlso slotId <> "" Then

                For Each prior As ToolCallSequencing.DeliverableArtifact In runState.RegisteredDeliverableArtifacts
                    If prior Is Nothing OrElse Object.ReferenceEquals(prior, existing) Then Continue For

                    If System.String.Equals(If(prior.LogicalDeliverableId, ""), logicalId, System.StringComparison.Ordinal) AndAlso
                       System.String.Equals(If(prior.OutputSlotId, ""), slotId, System.StringComparison.Ordinal) Then
                        prior.LifecycleState = ArtifactLifecycleState.Superseded
                        prior.IsFinalDeliverable = False
                        prior.DeliveryIntent = ArtifactDeliveryIntent.None
                    End If
                Next
            End If

            Dim isNewArtifact As Boolean = (existing Is Nothing)

            If existing Is Nothing Then
                existing = New ToolCallSequencing.DeliverableArtifact()
                runState.RegisteredDeliverableArtifacts.Add(existing)
            End If

            existing.ArtifactId = artifactId
            existing.LogicalDeliverableId = logicalId
            existing.OutputSlotId = slotId
            If Not System.String.Equals(existing.SessionPath, fullPath, System.StringComparison.OrdinalIgnoreCase) Then existing.CachedOriginalFileName = System.String.Empty
            existing.SessionPath = fullPath
            If finalHash <> "" Then
                existing.VerifiedContentSha256 = finalHash
                existing.PreservedRevisionPath = preservedRevisionPath
                existing.VerifiedAfterFailureSequence = runState.FailureSequence
            End If
            existing.LifecycleState = registration.LifecycleState
            existing.DeliveryIntent = registration.DeliveryIntent

            ' Unknown is absence of storage metadata, not an instruction to erase a
            ' previously established storage kind. A known value may enrich Unknown,
            ' while conflicting known values were rejected above.
            If existing.StorageKind = ArtifactStorageKind.Unknown OrElse
               registration.StorageKind <> ArtifactStorageKind.Unknown Then
                existing.StorageKind = registration.StorageKind
            End If

            existing.SupersedesArtifactId = supersedesId

            If isNewArtifact Then
                existing.IsExplicitContract = registration.IsExplicitContract
                existing.RegisteredUtc = System.DateTime.UtcNow
            ElseIf registration.IsExplicitContract Then
                existing.IsExplicitContract = True
            End If

            existing.IsFinalDeliverable = isUserFacingFinal
            If existing.VerifiedEffects Is Nothing Then
                existing.VerifiedEffects = New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            End If
            existing.VerifiedEffects.Add("materialized")
            If inheritedVerifiedEffects IsNot Nothing Then
                existing.VerifiedEffects.UnionWith(inheritedVerifiedEffects)
            End If

            Return existing
        End Function

        ' The caller supplies the canonical path after a successful host filesystem operation.
        ' Retire only registrations that predate this deletion. A later producer gets a fresh record.
        Friend Shared Sub RecordConfirmedFileDeletion(runState As ToolCallSequencing.ToolingRunState, fullPath As System.String)
            If runState Is Nothing OrElse runState.RegisteredDeliverableArtifacts Is Nothing Then Return
            For Each item As ToolCallSequencing.DeliverableArtifact In runState.RegisteredDeliverableArtifacts
                If item Is Nothing OrElse item.IsExplicitContract OrElse item.LifecycleState <> ArtifactLifecycleState.Intermediate Then Continue For
                If System.String.Equals(item.SessionPath, fullPath, System.StringComparison.OrdinalIgnoreCase) Then
                    item.LegacyFileDeleted = True
                    item.LegacyCompatibilityEligible = False
                End If
            Next
        End Sub

        Public Shared Function RegisterLegacyPath(runState As ToolCallSequencing.ToolingRunState,
                                                  candidatePath As String,
                                                  sourceTool As String,
                                                  isFinalDeliverable As Boolean) As ToolCallSequencing.DeliverableArtifact
            ' Legacy path-only output has no explicit opaque artifact/slot identity and
            ' therefore can never become a user-deliverable Final. Keep it only as
            ' non-deliverable intermediate telemetry/state.
            Dim reg As New ArtifactRegistration With {
                .Path = candidatePath,
                .LifecycleState = ArtifactLifecycleState.Intermediate,
                .DeliveryIntent = ArtifactDeliveryIntent.None,
                .StorageKind = ArtifactStorageKind.Unknown,
                .IsExplicitContract = False
            }

            Dim artifact As ToolCallSequencing.DeliverableArtifact = Register(runState, reg)
            If artifact IsNot Nothing Then
                artifact.SourceTool = If(sourceTool, "")
                artifact.LegacyCompatibilityEligible =
                    Not runState.HasExpectedDeliverableContract
            End If
            Return artifact
        End Function

        Public Shared Function RegisterExplicitArtifacts(runState As ToolCallSequencing.ToolingRunState,
                                                         rootObject As JObject,
                                                         resultObject As JObject,
                                                         sourceTool As String) As Boolean
            Dim rejection As ArtifactRegistrationRejection = Nothing
            Return RegisterExplicitArtifacts(runState, rootObject, resultObject, sourceTool, rejection)
        End Function

        Public Shared Function RegisterExplicitArtifacts(runState As ToolCallSequencing.ToolingRunState,
                                                         rootObject As JObject,
                                                         resultObject As JObject,
                                                         sourceTool As String,
                                                         ByRef rejection As ArtifactRegistrationRejection) As Boolean
            rejection = Nothing
            If runState Is Nothing Then
                RejectRegistration(rejection, "artifact_registry_unavailable", "registry", "The host has no run registry.")
                Return False
            End If

            Dim package = runState.PendingPackage
            runState.PendingPackage = Nothing
            Dim arrays As New List(Of JArray)()
            AddArtifactArray(arrays, rootObject)
            AddArtifactArray(arrays, resultObject)

            If package IsNot Nothing AndAlso (arrays.Count <> 1 OrElse arrays(0).Count <> 1) Then
                RejectRegistration(rejection, "artifact_array_invalid", "artifacts", "The verified package must have exactly one matching output.")
                Return False
            End If
            If arrays.Count = 0 Then
                RejectRegistration(rejection, "artifact_array_invalid", "artifacts", "The producer must supply a JSON array.")
                Return False
            End If

            If runState.RegisteredDeliverableArtifacts Is Nothing Then
                runState.RegisteredDeliverableArtifacts =
                    New System.Collections.Generic.List(Of ToolCallSequencing.DeliverableArtifact)()
            End If

            ' Explicit artifacts[] is registered transactionally at the logical-state layer.
            ' A malformed/conflicting sibling must not leave earlier siblings registered or
            ' supersede prior versions while the overall explicit artifact result is rejected.
            ' The physical tool side effect cannot be undone here; such files remain unknown
            ' to delivery unless a later valid explicit registration claims them.
            Dim snapshot As New System.Collections.Generic.List(Of ToolCallSequencing.DeliverableArtifact)()
            For Each artifact As ToolCallSequencing.DeliverableArtifact In runState.RegisteredDeliverableArtifacts
                snapshot.Add(CloneArtifact(artifact))
            Next

            For Each arr In arrays
                For Each token In arr

                    Dim obj As JObject = TryCast(token, JObject)
                    If obj Is Nothing Then
                        RejectRegistration(rejection, "artifact_entry_invalid", "artifacts[]", "Each artifact entry must be a JSON object.")
                        RestoreArtifactSnapshot(runState.RegisteredDeliverableArtifacts, snapshot)
                        Return False
                    End If

                    Dim path As String = GetString(obj, "path")
                    If String.IsNullOrWhiteSpace(path) Then
                        RejectRegistration(rejection, "artifact_path_missing", "path", "The artifact entry has no file path.")
                        RestoreArtifactSnapshot(runState.RegisteredDeliverableArtifacts, snapshot)
                        Return False
                    End If

                    Dim stateText As String = GetString(obj, "state")
                    Dim state As ArtifactLifecycleState = ArtifactLifecycleState.Intermediate

                    If stateText <> "" AndAlso Not TryParseLifecycleState(stateText, state) Then
                        RejectRegistration(rejection, "artifact_state_invalid", "state", "The artifact entry uses an unknown lifecycle state.")
                        RestoreArtifactSnapshot(runState.RegisteredDeliverableArtifacts, snapshot)
                        Return False
                    End If

                    ' Delivery intent is always explicit. Lifecycle=Final alone never
                    ' implies that the artifact should be delivered to the user.
                    Dim intentText As String = GetString(obj, "delivery_intent")
                    Dim intent As ArtifactDeliveryIntent = ArtifactDeliveryIntent.None

                    If intentText <> "" AndAlso Not TryParseDeliveryIntent(intentText, intent) Then
                        RejectRegistration(rejection, "artifact_delivery_intent_invalid", "delivery_intent", "The artifact entry uses an unknown delivery intent.")
                        RestoreArtifactSnapshot(runState.RegisteredDeliverableArtifacts, snapshot)
                        Return False
                    End If

                    Dim storageText As String = GetString(obj, "storage_kind")
                    Dim storageKind As ArtifactStorageKind = ArtifactStorageKind.Unknown

                    If storageText <> "" AndAlso Not TryParseStorageKind(storageText, storageKind) Then
                        RejectRegistration(rejection, "artifact_storage_invalid", "storage_kind", "The artifact entry uses an unknown storage kind.")
                        RestoreArtifactSnapshot(runState.RegisteredDeliverableArtifacts, snapshot)
                        Return False
                    End If

                    Dim reg As New ArtifactRegistration With {
                        .ArtifactId = GetString(obj, "artifact_id"),
                        .LogicalDeliverableId = GetString(obj, "logical_deliverable_id"),
                        .OutputSlotId = GetString(obj, "output_slot_id"),
                        .Path = path,
                        .LifecycleState = state,
                        .DeliveryIntent = intent,
                        .StorageKind = storageKind,
                        .SupersedesArtifactId = GetString(obj, "supersedes_artifact_id"),
                        .IsExplicitContract = True
                    }

                    Dim registeredArtifact As ToolCallSequencing.DeliverableArtifact =
                        Register(runState, reg, rejection)

                    If registeredArtifact Is Nothing Then
                        RestoreArtifactSnapshot(runState.RegisteredDeliverableArtifacts, snapshot)
                        Return False
                    End If

                    registeredArtifact.SourceTool = If(sourceTool, "")
                    If package IsNot Nothing Then
                        If Not System.String.Equals(registeredArtifact.ArtifactId, package.ArtifactId, System.StringComparison.Ordinal) OrElse
                           Not registeredArtifact.IsFinalDeliverable OrElse
                           Not System.String.Equals(registeredArtifact.SessionPath, package.Path, System.StringComparison.OrdinalIgnoreCase) OrElse
                           Not System.String.Equals(registeredArtifact.VerifiedContentSha256, package.Digest, System.StringComparison.OrdinalIgnoreCase) Then
                            RejectRegistration(rejection, "artifact_revision_changed", "path", "The registered package differs from the host-verified output.")
                            RestoreArtifactSnapshot(runState.RegisteredDeliverableArtifacts, snapshot)
                            Return False
                        End If
                        registeredArtifact.VerifiedPackageSources = package.Sources
                    End If
                Next
            Next

            If arrays.Any(Function(items) items.Count > 0) Then
                RecordExplicitProducerSources(runState, rootObject, resultObject)
            End If

            ' Presence of an explicit empty artifacts=[] array is a valid authoritative
            ' declaration of zero artifacts. It suppresses legacy fallback but registers
            ' no artifact identity. Any malformed/conflicting non-empty entry returned
            ' False above after restoring the transactional snapshot.
            Return True
        End Function

        Public Shared Function TryRegisterExplicitArtifactsFromResponse(
            runState As ToolCallSequencing.ToolingRunState,
            responseText As String,
            sourceTool As String,
            ByRef failureCode As String,
            ByRef failureMessage As String) As Boolean

            failureCode = ""
            failureMessage = ""

            If runState Is Nothing Then
                failureCode = "artifact_registry_unavailable"
                failureMessage = "The host cannot validate the explicit artifact result without a run registry."
                Return False
            End If

            If System.String.IsNullOrWhiteSpace(responseText) Then
                failureCode = "invalid_explicit_artifact_result"
                failureMessage = "The tool declared an explicit artifact protocol but returned an empty result."
                Return False
            End If

            Try
                Dim token As Newtonsoft.Json.Linq.JToken = Newtonsoft.Json.Linq.JToken.Parse(responseText)
                Dim rootObject As Newtonsoft.Json.Linq.JObject = TryCast(token, Newtonsoft.Json.Linq.JObject)
                If rootObject Is Nothing Then
                    failureCode = "invalid_explicit_artifact_result"
                    failureMessage = "A tool result containing artifacts must be a JSON object."
                    Return False
                End If

                Dim resultObject As Newtonsoft.Json.Linq.JObject = TryCast(rootObject("result"), Newtonsoft.Json.Linq.JObject)
                If Not DeclaresExplicitArtifacts(rootObject, resultObject) Then Return True

                RegisterExplicitArtifactProtocolOwnedPathsFromResponse(runState, rootObject, resultObject)

                Dim rejection As ArtifactRegistrationRejection = Nothing
                If Not RegisterExplicitArtifacts(runState, rootObject, resultObject, sourceTool, rejection) Then
                    ' Keep the public category stable for existing recovery policies.
                    failureCode = "invalid_explicit_artifact_result"
                    failureMessage = "The host rejected the explicit artifacts[] payload. " &
                        If(rejection Is Nothing, "No registration detail is available.",
                           "Reason=" & rejection.Code & "; field=" & rejection.Field & "; " & rejection.Detail) &
                        " The host will not substitute legacy path delivery. Correct this registration or preserve the work and report the incomplete outcome; do not repeat a successful file mutation merely to retry delivery."
                    Return False
                End If

                Return True
            Catch ex As System.Exception
                failureCode = "invalid_explicit_artifact_result"
                failureMessage = "The host cannot parse the explicit artifact result: " & ex.Message
                Return False
            End Try
        End Function

        Private Shared Sub RegisterExplicitArtifactProtocolOwnedPathsFromResponse(
            runState As ToolCallSequencing.ToolingRunState,
            rootObject As Newtonsoft.Json.Linq.JObject,
            resultObject As Newtonsoft.Json.Linq.JObject)

            If runState Is Nothing Then Return

            For Each obj As Newtonsoft.Json.Linq.JObject In New Newtonsoft.Json.Linq.JObject() {rootObject, resultObject}
                If obj Is Nothing Then Continue For

                Dim artifactsToken As Newtonsoft.Json.Linq.JToken = obj("artifacts")
                If artifactsToken IsNot Nothing Then
                    RegisterProtocolOwnedPathsFromArtifactToken(runState, artifactsToken)
                End If

                For Each key As String In New String() {"outputFilePath", "output_file_path", "output_path", "file_path"}
                    Dim valueToken As Newtonsoft.Json.Linq.JToken = obj(key)
                    If valueToken Is Nothing OrElse valueToken.Type = Newtonsoft.Json.Linq.JTokenType.Null Then Continue For
                    runState.RegisterExplicitArtifactProtocolOwnedPath(valueToken.ToString())
                Next

                For Each key As String In New String() {"outputFiles", "output_files"}
                    Dim listToken As Newtonsoft.Json.Linq.JToken = obj(key)
                    If listToken Is Nothing OrElse listToken.Type <> Newtonsoft.Json.Linq.JTokenType.Array Then Continue For
                    For Each item As Newtonsoft.Json.Linq.JToken In DirectCast(listToken, Newtonsoft.Json.Linq.JArray)
                        If item Is Nothing OrElse item.Type = Newtonsoft.Json.Linq.JTokenType.Null Then Continue For
                        runState.RegisterExplicitArtifactProtocolOwnedPath(item.ToString())
                    Next
                Next
            Next
        End Sub

        Private Shared Sub RegisterProtocolOwnedPathsFromArtifactToken(
            runState As ToolCallSequencing.ToolingRunState,
            token As Newtonsoft.Json.Linq.JToken)

            If runState Is Nothing OrElse token Is Nothing Then Return

            If token.Type = Newtonsoft.Json.Linq.JTokenType.Array Then
                For Each item As Newtonsoft.Json.Linq.JToken In DirectCast(token, Newtonsoft.Json.Linq.JArray)
                    RegisterProtocolOwnedPathsFromArtifactToken(runState, item)
                Next
                Return
            End If

            Dim obj As Newtonsoft.Json.Linq.JObject = TryCast(token, Newtonsoft.Json.Linq.JObject)
            If obj Is Nothing Then Return

            Dim pathToken As Newtonsoft.Json.Linq.JToken = obj("path")
            If pathToken IsNot Nothing AndAlso pathToken.Type <> Newtonsoft.Json.Linq.JTokenType.Null Then
                runState.RegisterExplicitArtifactProtocolOwnedPath(pathToken.ToString())
            End If
        End Sub

        ' Compare every package member including formulas, styles, relationships and
        ' metadata. ZIP entry timestamps and compression alone can vary across writes.
        Private Shared Function RetryPackageSignature(path As System.String) As System.String
            Dim members As New System.Collections.Generic.SortedDictionary(Of System.String, System.String)(System.StringComparer.Ordinal)
            Using input As New System.IO.FileStream(path, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.Read)
                If input.ReadByte() <> 80 OrElse input.ReadByte() <> 75 Then Return ""
                input.Position = 0
                Using archive As New System.IO.Compression.ZipArchive(input, System.IO.Compression.ZipArchiveMode.Read)
                    If archive.Entries.Count = 0 OrElse archive.Entries.Count > 4096 OrElse archive.GetEntry("[Content_Types].xml") Is Nothing Then Return ""
                    Dim remaining As System.Int64 = 64L * 1024L * 1024L
                    For Each entry In archive.Entries
                        If entry.Length > remaining OrElse members.ContainsKey(entry.FullName) Then Return ""
                        remaining -= entry.Length
                        Using stream = entry.Open(), hash = System.Security.Cryptography.SHA256.Create()
                            members.Add(entry.FullName, System.Convert.ToBase64String(hash.ComputeHash(stream)))
                        End Using
                    Next
                End Using
            End Using
            Return ComputeSha256Text(Newtonsoft.Json.JsonConvert.SerializeObject(members))
        End Function

        ' A late contract may account for a prior default step only with matching
        ' production inputs, immutable original bytes and a unique equivalent Final.
        Private Shared Function HasVerifiedProducerRetry(state As ToolCallSequencing.ToolingRunState,
                                                        prior As ToolCallSequencing.DeliverableArtifact) As System.Boolean
            If System.String.IsNullOrEmpty(prior.ProducerRetryHash) OrElse System.String.IsNullOrEmpty(prior.OriginalLegacyHash) Then Return False
            Try
                Dim replacement As ToolCallSequencing.DeliverableArtifact = Nothing
                For Each item In state.RegisteredDeliverableArtifacts
                    If item Is Nothing OrElse item.ProducerRetryHash <> prior.ProducerRetryHash OrElse
                       Not System.String.Equals(item.SourceTool, prior.SourceTool, System.StringComparison.OrdinalIgnoreCase) Then Continue For
                    If Not item.IsExplicitContract Then
                        If Not System.String.Equals(item.SessionPath, prior.SessionPath, System.StringComparison.OrdinalIgnoreCase) Then Return False
                        Continue For
                    End If
                    If Not item.IsFinalDeliverable OrElse item.LifecycleState <> ArtifactLifecycleState.Final Then Continue For
                    If replacement IsNot Nothing Then Return False
                    replacement = item
                Next
                If replacement Is Nothing OrElse System.String.IsNullOrEmpty(replacement.VerifiedContentSha256) OrElse
                   Not state.IsQualifiedFinalArtifactForDelivery(replacement) OrElse
                   Not state.IsExpectedDeliverableSlotSatisfied(replacement.LogicalDeliverableId, replacement.OutputSlotId) OrElse
                   TextFileSnapshot.ComputeFileHash(prior.SessionPath) <> prior.OriginalLegacyHash OrElse
                   Not System.String.Equals(System.IO.Path.GetExtension(prior.SessionPath), System.IO.Path.GetExtension(replacement.SessionPath),
                                            System.StringComparison.OrdinalIgnoreCase) Then Return False
                If System.String.Equals(prior.OriginalLegacyHash, replacement.VerifiedContentSha256, System.StringComparison.OrdinalIgnoreCase) Then Return True
                Dim signature = RetryPackageSignature(prior.SessionPath)
                Return signature <> "" AndAlso signature = RetryPackageSignature(replacement.SessionPath)
            Catch ex As System.Exception
                System.Diagnostics.Trace.TraceWarning("Output retry proof unavailable: " & ex.GetType().Name)
                Return False
            End Try
        End Function

        ' Detects outputs hidden by a late model-declared expected-artifact contract.
        ' This is a completion repair obligation, not a new delivery path or identity rule.
        ' Locked caller contracts and intentionally empty contracts remain authoritative.
        ' Only exact successful producer provenance is used; no filename heuristics.
        Public Shared Function GetUnreconciledLegacyOutputPaths(
            runState As ToolCallSequencing.ToolingRunState) As System.Collections.Generic.List(Of System.String)

            Dim result As New System.Collections.Generic.List(Of System.String)()
            If runState Is Nothing OrElse runState.ExpectedDeliverableContractLocked OrElse
               Not runState.HasExpectedDeliverableContract OrElse
               runState.ExpectedDeliverableSlots Is Nothing OrElse runState.ExpectedDeliverableSlots.Count = 0 OrElse
               runState.RegisteredDeliverableArtifacts Is Nothing Then Return result

            Dim accounted As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            ' Count only exact members of current, qualified final packages. A model
            ' response, an earlier revision or a filename alone cannot hide an output.
            Dim packaged As New System.Collections.Generic.Dictionary(Of System.String, System.Collections.Generic.HashSet(Of System.String))(System.StringComparer.OrdinalIgnoreCase)
            For Each output In runState.RegisteredDeliverableArtifacts
                If output Is Nothing OrElse output.VerifiedPackageSources Is Nothing OrElse Not output.IsExplicitContract OrElse
                   Not output.IsFinalDeliverable OrElse output.LifecycleState <> ArtifactLifecycleState.Final OrElse
                   System.String.IsNullOrEmpty(output.VerifiedContentSha256) OrElse Not runState.IsQualifiedFinalArtifactForDelivery(output) OrElse
                   Not IsVerifiedArtifactRevisionCurrent(output) Then Continue For
                For Each member In output.VerifiedPackageSources
                    If Not packaged.ContainsKey(member.Key) Then packaged.Add(member.Key,
                        New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase))
                    packaged(member.Key).Add(member.Value)
                Next
            Next
            For Each item As ToolCallSequencing.DeliverableArtifact In runState.RegisteredDeliverableArtifacts
                If item Is Nothing OrElse Not item.IsExplicitContract OrElse System.String.IsNullOrWhiteSpace(item.SessionPath) Then Continue For
                Try
                    accounted.Add(System.IO.Path.GetFullPath(item.SessionPath))
                Catch ex As System.Exception
                    System.Diagnostics.Trace.TraceWarning("Cannot normalize explicit artifact during delivery reconciliation: " & ex.Message)
                End Try
            Next
            Dim seen As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            For Each item As ToolCallSequencing.DeliverableArtifact In runState.RegisteredDeliverableArtifacts
                If item Is Nothing OrElse item.IsExplicitContract OrElse item.LegacySourceAccountedFor OrElse Not item.LegacyCompatibilityEligible OrElse
                   item.LifecycleState <> ArtifactLifecycleState.Intermediate OrElse
                   runState.DeliverableCapableToolNames Is Nothing OrElse
                   Not runState.DeliverableCapableToolNames.Contains(If(item.SourceTool, "").Trim()) OrElse
                   System.String.IsNullOrWhiteSpace(item.SessionPath) Then Continue For
                Try
                    Dim path As System.String = System.IO.Path.GetFullPath(item.SessionPath)
                    If packaged.ContainsKey(path) AndAlso System.IO.File.Exists(path) Then
                        Try
                            Dim version = ComputeFileSha256(path)
                            If packaged(path).Contains(version) AndAlso (System.String.IsNullOrEmpty(item.OriginalLegacyHash) OrElse
                               System.String.Equals(item.OriginalLegacyHash, version, System.StringComparison.OrdinalIgnoreCase)) Then Continue For
                        Catch ex As System.Exception
                            System.Diagnostics.Trace.TraceWarning("Cannot prove package membership. " & ex.GetType().FullName)
                        End Try
                    End If
                    If Not accounted.Contains(path) AndAlso Not HasVerifiedProducerRetry(runState, item) AndAlso seen.Add(path) Then result.Add(path)
                Catch ex As System.Exception
                    System.Diagnostics.Trace.TraceWarning("Cannot normalize legacy output during delivery reconciliation: " & ex.Message)
                End Try
            Next
            Return result
        End Function

        Public Shared Function BuildLegacyReconciliationDiagnostic(runState As ToolCallSequencing.ToolingRunState, verifySlots As System.Boolean) As System.String
            If runState Is Nothing OrElse runState.RegisteredDeliverableArtifacts Is Nothing OrElse
               runState.ExpectedDeliverableSlots Is Nothing Then Return "legacyRegistry=unavailable"
            Dim openPaths As New System.Collections.Generic.HashSet(Of System.String)(
                GetUnreconciledLegacyOutputPaths(runState), System.StringComparer.OrdinalIgnoreCase)
            Dim entries As New Newtonsoft.Json.Linq.JArray()
            For Each item In runState.RegisteredDeliverableArtifacts
                If item Is Nothing OrElse item.IsExplicitContract OrElse (Not item.LegacyCompatibilityEligible AndAlso Not item.LegacyFileDeleted) Then Continue For
                entries.Add(New Newtonsoft.Json.Linq.JObject(
                    New Newtonsoft.Json.Linq.JProperty("file", System.IO.Path.GetFileName(item.SessionPath)),
                    New Newtonsoft.Json.Linq.JProperty("artifact_id", item.ArtifactId),
                    New Newtonsoft.Json.Linq.JProperty("producer", item.SourceTool),
                    New Newtonsoft.Json.Linq.JProperty("open", Not item.LegacyFileDeleted AndAlso openPaths.Contains(item.SessionPath)),
                    New Newtonsoft.Json.Linq.JProperty("deleted", item.LegacyFileDeleted),
                    New Newtonsoft.Json.Linq.JProperty("verified_retry", HasVerifiedProducerRetry(runState, item)),
                    New Newtonsoft.Json.Linq.JProperty("producer_source_matched", item.LegacySourceAccountedFor)))
            Next
            Dim slots As New Newtonsoft.Json.Linq.JArray()
            For Each slot In runState.ExpectedDeliverableSlots
                If slot Is Nothing Then Continue For
                Dim entry As New Newtonsoft.Json.Linq.JObject(
                    New Newtonsoft.Json.Linq.JProperty("logical_deliverable_id", slot.LogicalDeliverableId),
                    New Newtonsoft.Json.Linq.JProperty("output_slot_id", slot.OutputSlotId))
                If verifySlots Then
                    entry.Add("satisfied", New Newtonsoft.Json.Linq.JValue(runState.IsExpectedDeliverableSlotSatisfied(slot.LogicalDeliverableId, slot.OutputSlotId)))
                End If
                slots.Add(entry)
            Next
            Dim summary = "legacyOpen=" & openPaths.Count.ToString(System.Globalization.CultureInfo.InvariantCulture) &
                "; producerMatched=" & entries.Where(Function(entry) entry.Value(Of System.Boolean)("producer_source_matched")).Count().ToString(System.Globalization.CultureInfo.InvariantCulture) &
                "; expectedCount=" & slots.Count.ToString(System.Globalization.CultureInfo.InvariantCulture)
            If verifySlots Then summary &= "; satisfiedCount=" & slots.Where(Function(entry) entry.Value(Of System.Boolean)("satisfied")).Count().ToString(System.Globalization.CultureInfo.InvariantCulture)
            Return summary & "; legacyOutputs=" & entries.ToString(Newtonsoft.Json.Formatting.None) &
                "; expectedSlots=" & slots.ToString(Newtonsoft.Json.Formatting.None)
        End Function

        Private Shared Sub RecordExplicitProducerSources(
            runState As ToolCallSequencing.ToolingRunState,
            rootObject As Newtonsoft.Json.Linq.JObject,
            resultObject As Newtonsoft.Json.Linq.JObject)

            ' Called only after the ENTIRE nonempty artifacts[] transaction succeeded.
            ' Returned source is exact producer provenance, not path-derived supersession.
            For Each container As Newtonsoft.Json.Linq.JObject In New Newtonsoft.Json.Linq.JObject() {rootObject, resultObject}
                If container Is Nothing Then Continue For
                Dim source As Newtonsoft.Json.Linq.JToken = container("source")
                If source Is Nothing OrElse source.Type <> Newtonsoft.Json.Linq.JTokenType.String Then Continue For
                Dim raw As System.String = source.Value(Of System.String)()
                If System.String.IsNullOrWhiteSpace(raw) OrElse Not System.IO.Path.IsPathRooted(raw) Then Continue For
                Try
                    Dim full As System.String = System.IO.Path.GetFullPath(raw)
                    For Each artifact As ToolCallSequencing.DeliverableArtifact In runState.RegisteredDeliverableArtifacts
                        If artifact IsNot Nothing AndAlso Not artifact.IsExplicitContract AndAlso artifact.LegacyCompatibilityEligible AndAlso
                           System.String.Equals(artifact.SessionPath, full, System.StringComparison.OrdinalIgnoreCase) Then artifact.LegacySourceAccountedFor = True
                    Next
                Catch ex As System.Exception
                    System.Diagnostics.Trace.TraceWarning("Cannot record explicit producer provenance: " & ex.Message)
                End Try
            Next
        End Sub

        Public Shared Function ResolvePathsForDelivery(
            runState As ToolCallSequencing.ToolingRunState,
            Optional legacyCandidates As IEnumerable(Of String) = Nothing,
            Optional allowIncompleteExpectedContract As Boolean = False) As List(Of String)

            ' Keep allowIncompleteExpectedContract for existing callers; it must never
            ' weaken an explicit atomic contract or infer independent delivery groups.
            ' Independent groups remain atomic during abort/recovery as well as normal delivery.
            If runState IsNot Nothing AndAlso
               runState.HasExpectedDeliverableContract AndAlso runState.ExpectedDeliverableSlots IsNot Nothing AndAlso
               runState.ExpectedDeliverableSlots.Count > 0 AndAlso
               runState.ExpectedDeliverableSlots.All(Function(slot) slot IsNot Nothing AndAlso Not System.String.IsNullOrWhiteSpace(slot.DeliveryGroupId)) Then
                Dim independentPaths As New List(Of System.String)()
                Dim groups = runState.ExpectedDeliverableSlots.GroupBy(Function(slot) slot.DeliveryGroupId, System.StringComparer.Ordinal)
                For Each group In groups
                    Dim groupState As New ToolCallSequencing.ToolingRunState() With {
                        .ExpectedDeliverableContractDeclared = True,
                        .UnresolvedToolFailures = runState.UnresolvedToolFailures,
                        .ExpectedDeliverableSlots = group.Select(Function(slot) New ToolCallSequencing.ExpectedDeliverableSlot With {
                            .LogicalDeliverableId = slot.LogicalDeliverableId,
                            .OutputSlotId = slot.OutputSlotId,
                            .RequiredEffects = slot.RequiredEffects
                        }).ToList(),
                        .RegisteredDeliverableArtifacts = runState.RegisteredDeliverableArtifacts.Where(
                            Function(item) item IsNot Nothing AndAlso group.Any(
                                Function(slot) System.String.Equals(item.LogicalDeliverableId, slot.LogicalDeliverableId, System.StringComparison.Ordinal) AndAlso
                                               System.String.Equals(item.OutputSlotId, slot.OutputSlotId, System.StringComparison.Ordinal))).ToList()
                    }
                    Try
                        independentPaths.AddRange(ResolvePathsForDelivery(groupState))
                    Catch ex As System.Exception When TypeOf ex Is IncompleteExpectedOutputsException OrElse TypeOf ex Is System.IO.IOException
                        System.Diagnostics.Trace.TraceWarning("Delivery group '" & group.Key & "' retained but not deliverable: " & ex.Message)
                    End Try
                Next
                Return independentPaths
            End If

            ' Explicitly independent groups above retain their established recovery
            ' behavior. A normal ungrouped completion must not lose an earlier output.
            Dim unreconciled As System.Collections.Generic.List(Of System.String) = GetUnreconciledLegacyOutputPaths(runState)
            If unreconciled.Count > 0 Then
                Throw New System.IO.IOException("A late expected-artifact contract has not accounted for earlier outputs: " &
                    System.String.Join(" | ", unreconciled) & ". Finalization must reconcile these outputs before delivery.")
            End If

            ' Preserve one transport entry per explicit current Final. Distinct sibling
            ' artifacts are never collapsed merely because they currently point at the
            ' same physical path.
            Dim resolvedPaths As New List(Of String)()
            Dim resolutionErrors As New List(Of String)()

            If runState Is Nothing Then
                Return resolvedPaths
            End If

            Dim hasExpectedContract As Boolean =
                runState.HasExpectedDeliverableContract

            ' Expected-artifact completeness is authoritative even when the artifact
            ' registry itself is missing. A missing registry must never turn an
            ' incomplete requested sibling set into an empty-but-successful delivery.
            ' An ungrouped expected contract is one atomic set. Recovery cannot infer independence.
            If hasExpectedContract AndAlso
               runState.ExpectedDeliverableSlots IsNot Nothing AndAlso
               runState.ExpectedDeliverableSlots.Count > 0 AndAlso
               Not runState.HasAllExpectedDeliverableSlots Then

                Throw New IncompleteExpectedOutputsException()
            End If

            If runState.RegisteredDeliverableArtifacts Is Nothing Then
                Return resolvedPaths
            End If

            ' Defensive invariant: every exact logical-deliverable/output-slot pair
            ' may have at most one current user-facing Final, regardless of whether this
            ' particular run declared expected_artifacts. Register() normally enforces
            ' this by exact-slot supersession; detecting corruption here prevents
            ' ambiguous delivery from a single logical slot.
            For i As Integer = 0 To runState.RegisteredDeliverableArtifacts.Count - 1
                Dim left As ToolCallSequencing.DeliverableArtifact =
                    runState.RegisteredDeliverableArtifacts(i)

                If left Is Nothing OrElse
                   left.LifecycleState <> ArtifactLifecycleState.Final OrElse
                   Not left.IsFinalDeliverable OrElse
                   Not left.IsExplicitContract OrElse
                   (left.DeliveryIntent <> ArtifactDeliveryIntent.DeliverToUser AndAlso
                    left.DeliveryIntent <> ArtifactDeliveryIntent.DeliverAndPersist) Then

                    Continue For
                End If

                For j As Integer = i + 1 To runState.RegisteredDeliverableArtifacts.Count - 1
                    Dim right As ToolCallSequencing.DeliverableArtifact =
                        runState.RegisteredDeliverableArtifacts(j)

                    If right Is Nothing OrElse
                       right.LifecycleState <> ArtifactLifecycleState.Final OrElse
                       Not right.IsFinalDeliverable OrElse
                       Not right.IsExplicitContract OrElse
                       (right.DeliveryIntent <> ArtifactDeliveryIntent.DeliverToUser AndAlso
                        right.DeliveryIntent <> ArtifactDeliveryIntent.DeliverAndPersist) Then

                        Continue For
                    End If

                    If System.String.Equals(
                        If(left.LogicalDeliverableId, "").Trim(),
                        If(right.LogicalDeliverableId, "").Trim(),
                        System.StringComparison.Ordinal) AndAlso
                       System.String.Equals(
                        If(left.OutputSlotId, "").Trim(),
                        If(right.OutputSlotId, "").Trim(),
                        System.StringComparison.Ordinal) Then

                        Throw New System.IO.IOException(
                            "More than one current user-facing Final is registered for logical slot '" &
                            If(left.LogicalDeliverableId, "").Trim() &
                            "' / '" &
                            If(left.OutputSlotId, "").Trim() &
                            "'.")
                    End If
                Next
            Next

            For Each artifact In runState.RegisteredDeliverableArtifacts
                If artifact Is Nothing Then Continue For

                If artifact.LifecycleState <> ArtifactLifecycleState.Final Then
                    Continue For
                End If

                If Not artifact.IsFinalDeliverable Then
                    Continue For
                End If

                If Not artifact.IsExplicitContract OrElse
                   System.String.IsNullOrWhiteSpace(artifact.ArtifactId) OrElse
                   System.String.IsNullOrWhiteSpace(artifact.LogicalDeliverableId) OrElse
                   System.String.IsNullOrWhiteSpace(artifact.OutputSlotId) Then

                    resolutionErrors.Add(
                        "A user-facing Final is missing its explicit artifact identity/contract metadata.")
                    Continue For
                End If

                If artifact.DeliveryIntent <> ArtifactDeliveryIntent.DeliverToUser AndAlso
                   artifact.DeliveryIntent <> ArtifactDeliveryIntent.DeliverAndPersist Then

                    Continue For
                End If

                ' When the run has an explicit expected-artifact set, delivery is scoped
                ' to that exact set. Shared parent/nested registries may contain Finals
                ' from other delegated tasks; those must never ride along accidentally.
                If hasExpectedContract AndAlso
                   Not runState.IsExpectedDeliverableSlot(
                       If(artifact.LogicalDeliverableId, "").Trim(),
                       If(artifact.OutputSlotId, "").Trim()) Then

                    Continue For
                End If

                ' A physical placeholder is not a completed deliverable when the expected
                ' slot requires stronger host-verified effects. This applies equally to
                ' normal completion and blocked/partial delivery paths.
                If hasExpectedContract AndAlso Not runState.IsQualifiedFinalArtifactForDelivery(artifact) Then
                    Continue For
                End If

                Dim artifactId As String = If(artifact.ArtifactId, "").Trim()
                Dim rawPath As String = If(artifact.SessionPath, "").Trim()

                If rawPath = "" Then
                    resolutionErrors.Add(
                        "Registered final artifact '" & artifactId & "' has no delivery path.")
                    Continue For
                End If

                Try
                    Dim fullPath As String = System.IO.Path.GetFullPath(rawPath)

                    If Not System.IO.File.Exists(fullPath) Then
                        resolutionErrors.Add(
                            "Registered final artifact '" & artifactId & "' no longer exists at '" & fullPath & "'.")
                        Continue For
                    End If

                    If Not IsVerifiedArtifactRevisionCurrent(artifact) Then
                        resolutionErrors.Add("Final artifact '" & artifactId & "' changed since verification; retained state requires revalidation.")
                        Continue For
                    End If
                    resolvedPaths.Add(fullPath)
                Catch ex As System.Exception
                    resolutionErrors.Add(
                        "Registered final artifact '" & artifactId & "' has an invalid delivery path: " & ex.Message)
                End Try
            Next

            ' IMPORTANT:
            ' legacyCandidates is intentionally NOT used as an implicit filesystem
            ' discovery mechanism. Storage location alone must never establish
            ' deliverability. Legacy path-only outputs remain Intermediate telemetry
            ' and cannot become user-deliverable Finals.

            If resolutionErrors.Count > 0 Then
                Throw New System.IO.IOException(
                    "One or more registered final deliverables cannot be resolved for delivery: " &
                    System.String.Join(" | ", resolutionErrors))
            End If

            Return resolvedPaths
        End Function

        ''' <summary>
        ''' Captures a physical-file snapshot for the bounded legacy-compatibility path.
        ''' This is NOT artifact identity and never establishes Final state. It is used only
        ''' to attribute newly created/changed files to one exact, successfully executed,
        ''' explicitly deliverable-capable legacy tool call.
        ''' </summary>
        Public Shared Function CaptureLegacyCompatibilityFileSnapshot(
            runState As ToolCallSequencing.ToolingRunState,
            sourceTool As String,
            roots As System.Collections.Generic.IEnumerable(Of String)) As System.Collections.Generic.Dictionary(Of String, String)

            Dim snapshot As New System.Collections.Generic.Dictionary(Of String, String)(
                System.StringComparer.OrdinalIgnoreCase)

            If Not IsLegacyCompatibilityAllowed(runState, sourceTool) OrElse roots Is Nothing Then
                Return snapshot
            End If

            For Each rawRoot As String In roots
                If System.String.IsNullOrWhiteSpace(rawRoot) Then Continue For

                Try
                    Dim fullRoot As String = System.IO.Path.GetFullPath(rawRoot)
                    If Not System.IO.Directory.Exists(fullRoot) Then Continue For

                    For Each filePath As String In System.IO.Directory.EnumerateFiles(
                        fullRoot,
                        "*",
                        System.IO.SearchOption.AllDirectories)

                        Try
                            Dim fullPath As String = System.IO.Path.GetFullPath(filePath)
                            snapshot(fullPath) = GetLegacyCompatibilityFileFingerprint(fullPath)
                        Catch ex As System.Exception
                        End Try
                    Next
                Catch ex As System.Exception
                End Try
            Next

            Return snapshot
        End Function

        ''' <summary>
        ''' Registers only files that appeared or changed during one successful legacy
        ''' deliverable-capable tool call. Registrations remain path-only Intermediate
        ''' telemetry; they are never promoted to explicit Finals.
        ''' </summary>
        Public Shared Sub RegisterLegacyCompatibilityFileDelta(
            runState As ToolCallSequencing.ToolingRunState,
            sourceTool As String,
            roots As System.Collections.Generic.IEnumerable(Of String),
            beforeSnapshot As System.Collections.Generic.IDictionary(Of String, String),
            Optional excludedPaths As System.Collections.Generic.IEnumerable(Of String) = Nothing,
            Optional hostPublishedOutputPaths As System.Collections.Generic.IReadOnlyCollection(Of System.String) = Nothing)
            RegisterLegacyCompatibilityFileDelta(runState, sourceTool, roots, beforeSnapshot, excludedPaths, hostPublishedOutputPaths, Nothing)
        End Sub

        Public Shared Sub RegisterLegacyCompatibilityFileDelta(
            runState As ToolCallSequencing.ToolingRunState,
            sourceTool As String,
            roots As System.Collections.Generic.IEnumerable(Of String),
            beforeSnapshot As System.Collections.Generic.IDictionary(Of String, String),
            excludedPaths As System.Collections.Generic.IEnumerable(Of String),
            hostPublishedOutputPaths As System.Collections.Generic.IReadOnlyCollection(Of System.String),
            currentPublishedDeltas As System.Collections.Generic.ICollection(Of System.String))

            If Not IsLegacyCompatibilityAllowed(runState, sourceTool) OrElse roots Is Nothing Then
                Return
            End If

            Dim excluded As New System.Collections.Generic.HashSet(Of String)(
                System.StringComparer.OrdinalIgnoreCase)

            If excludedPaths IsNot Nothing Then
                For Each rawExcludedPath As String In excludedPaths
                    If System.String.IsNullOrWhiteSpace(rawExcludedPath) Then Continue For

                    Try
                        excluded.Add(System.IO.Path.GetFullPath(rawExcludedPath))
                    Catch ex As System.Exception
                    End Try
                Next
            End If

            ' If the producer tracked its publications, changes from input staging or
            ' concurrent activity in these same roots cannot be attributed to it.
            Dim published As System.Collections.Generic.HashSet(Of System.String) = Nothing
            If hostPublishedOutputPaths IsNot Nothing Then
                If hostPublishedOutputPaths.Count = 0 Then Return
                published = New System.Collections.Generic.HashSet(Of System.String)(hostPublishedOutputPaths, System.StringComparer.OrdinalIgnoreCase)
            End If

            Dim seen As New System.Collections.Generic.HashSet(Of String)(
                System.StringComparer.OrdinalIgnoreCase)

            For Each rawRoot As String In roots
                If System.String.IsNullOrWhiteSpace(rawRoot) Then Continue For

                Try
                    Dim fullRoot As String = System.IO.Path.GetFullPath(rawRoot)
                    If Not System.IO.Directory.Exists(fullRoot) Then Continue For

                    For Each filePath As String In System.IO.Directory.EnumerateFiles(
                        fullRoot,
                        "*",
                        System.IO.SearchOption.AllDirectories)

                        Try
                            Dim fullPath As String = System.IO.Path.GetFullPath(filePath)
                            If published IsNot Nothing AndAlso Not published.Contains(fullPath) Then Continue For
                            If Not seen.Add(fullPath) Then Continue For
                            If excluded.Contains(fullPath) Then Continue For
                            If Not System.IO.File.Exists(fullPath) Then Continue For

                            Dim afterFingerprint As String =
                                GetLegacyCompatibilityFileFingerprint(fullPath)

                            Dim beforeFingerprint As String = Nothing
                            Dim existedBefore As Boolean =
                                beforeSnapshot IsNot Nothing AndAlso
                                beforeSnapshot.TryGetValue(fullPath, beforeFingerprint)

                            If existedBefore AndAlso
                               System.String.Equals(
                                   If(beforeFingerprint, ""),
                                   If(afterFingerprint, ""),
                                   System.StringComparison.Ordinal) Then

                                Continue For
                            End If

                            Dim registeredLegacyArtifact As ToolCallSequencing.DeliverableArtifact =
                                RegisterLegacyPath(
                                    runState,
                                    fullPath,
                                    sourceTool,
                                    isFinalDeliverable:=False)

                            If registeredLegacyArtifact IsNot Nothing Then
                                registeredLegacyArtifact.WasObservedLegacyFileDelta = True
                                If currentPublishedDeltas IsNot Nothing AndAlso published IsNot Nothing AndAlso
                                   beforeSnapshot IsNot Nothing AndAlso registeredLegacyArtifact.LegacyCompatibilityEligible AndAlso
                                   Not System.String.IsNullOrEmpty(afterFingerprint) AndAlso (New System.IO.FileInfo(fullPath)).Length > 0 Then
                                    currentPublishedDeltas.Add(fullPath)
                                End If
                            End If
                        Catch ex As System.Exception
                        End Try
                    Next
                Catch ex As System.Exception
                End Try
            Next
        End Sub

        ''' <summary>
        ''' Resolves only bounded path-only compatibility outputs already attributed to
        ''' explicitly deliverable-capable legacy tools. The result is path-deduplicated
        ''' because legacy entries have no opaque artifact identity. An expected-artifact
        ''' contract, including a locked empty contract, disables this compatibility path.
        ''' </summary>
        Public Shared Function ResolveLegacyCompatibilityPaths(
            runState As ToolCallSequencing.ToolingRunState,
            Optional excludedPaths As System.Collections.Generic.IEnumerable(Of String) = Nothing) As System.Collections.Generic.List(Of String)

            Dim resolved As New System.Collections.Generic.List(Of String)()

            If runState Is Nothing OrElse
               runState.HasExpectedDeliverableContract OrElse
               runState.RegisteredDeliverableArtifacts Is Nothing OrElse
               runState.DeliverableCapableToolNames Is Nothing OrElse
               runState.DeliverableCapableToolNames.Count = 0 Then

                Return resolved
            End If

            Dim excluded As New System.Collections.Generic.HashSet(Of String)(
                System.StringComparer.OrdinalIgnoreCase)

            If excludedPaths IsNot Nothing Then
                For Each rawExcludedPath As String In excludedPaths
                    If System.String.IsNullOrWhiteSpace(rawExcludedPath) Then Continue For

                    Try
                        excluded.Add(System.IO.Path.GetFullPath(rawExcludedPath))
                    Catch ex As System.Exception
                    End Try
                Next
            End If

            Dim seen As New System.Collections.Generic.HashSet(Of String)(
                System.StringComparer.OrdinalIgnoreCase)

            For Each artifact As ToolCallSequencing.DeliverableArtifact In runState.RegisteredDeliverableArtifacts
                If artifact Is Nothing OrElse
                   artifact.IsExplicitContract OrElse
                   Not artifact.LegacyCompatibilityEligible Then

                    Continue For
                End If

                If artifact.LifecycleState <> ArtifactLifecycleState.Intermediate Then Continue For

                Dim sourceTool As String = If(artifact.SourceTool, "").Trim()
                If sourceTool = "" OrElse
                   Not runState.DeliverableCapableToolNames.Contains(sourceTool) Then

                    Continue For
                End If

                Dim rawPath As String = If(artifact.SessionPath, "").Trim()
                If rawPath = "" Then Continue For

                Try
                    Dim fullPath As String = System.IO.Path.GetFullPath(rawPath)

                    If excluded.Contains(fullPath) OrElse
                       Not System.IO.File.Exists(fullPath) OrElse
                       Not seen.Add(fullPath) Then

                        Continue For
                    End If

                    resolved.Add(fullPath)
                Catch ex As System.Exception
                End Try
            Next

            Return resolved
        End Function

        ''' <summary>
        ''' Returns True only when the exact physical path was observed as newly created or
        ''' changed during a successful deliverable-capable legacy tool call in this run.
        ''' Used by hosts to distinguish an unchanged original input path from an in-place
        ''' legacy output without inventing artifact identity.
        ''' </summary>
        Public Shared Function WasObservedLegacyCompatibilityFileDelta(
            runState As ToolCallSequencing.ToolingRunState,
            candidatePath As String) As Boolean

            If runState Is Nothing OrElse
               runState.RegisteredDeliverableArtifacts Is Nothing OrElse
               runState.DeliverableCapableToolNames Is Nothing OrElse
               runState.DeliverableCapableToolNames.Count = 0 OrElse
               System.String.IsNullOrWhiteSpace(candidatePath) Then

                Return False
            End If

            Dim fullCandidatePath As String

            Try
                fullCandidatePath = System.IO.Path.GetFullPath(candidatePath)
            Catch ex As System.Exception
                Return False
            End Try

            For Each artifact As ToolCallSequencing.DeliverableArtifact In runState.RegisteredDeliverableArtifacts
                If artifact Is Nothing OrElse
                   artifact.IsExplicitContract OrElse
                   Not artifact.LegacyCompatibilityEligible OrElse
                   Not artifact.WasObservedLegacyFileDelta OrElse
                   artifact.LifecycleState <> ArtifactLifecycleState.Intermediate Then

                    Continue For
                End If

                Dim sourceTool As String = If(artifact.SourceTool, "").Trim()
                If sourceTool = "" OrElse
                   Not runState.DeliverableCapableToolNames.Contains(sourceTool) Then

                    Continue For
                End If

                Try
                    If System.String.Equals(
                        System.IO.Path.GetFullPath(If(artifact.SessionPath, "")),
                        fullCandidatePath,
                        System.StringComparison.OrdinalIgnoreCase) Then

                        Return True
                    End If
                Catch ex As System.Exception
                End Try
            Next

            Return False
        End Function

        Private Shared Function IsLegacyCompatibilityAllowed(
            runState As ToolCallSequencing.ToolingRunState,
            sourceTool As String) As Boolean

            If runState Is Nothing OrElse
               runState.HasExpectedDeliverableContract OrElse
               runState.DeliverableCapableToolNames Is Nothing OrElse
               runState.DeliverableCapableToolNames.Count = 0 Then

                Return False
            End If

            Dim normalizedToolName As String = If(sourceTool, "").Trim()
            Return normalizedToolName <> "" AndAlso
                   runState.DeliverableCapableToolNames.Contains(normalizedToolName)
        End Function

        Private Shared Function GetLegacyCompatibilityFileFingerprint(filePath As String) As String
            Try
                Dim info As New System.IO.FileInfo(filePath)
                Dim metadataPrefix As String =
                    info.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) &
                    "|" &
                    info.LastWriteTimeUtc.Ticks.ToString(System.Globalization.CultureInfo.InvariantCulture)

                ' Metadata alone can miss an in-place rewrite that deliberately preserves
                ' length/timestamps. Hash the bytes as well so legacy delta attribution does
                ' not silently lose that edge case. If a producer still holds the file open,
                ' keep the metadata fingerprint as a best-effort fallback rather than failing
                ' the successful tool call.
                Try
                    Using sha256 As System.Security.Cryptography.SHA256 =
                        System.Security.Cryptography.SHA256.Create()

                        Using stream As New System.IO.FileStream(
                            filePath,
                            System.IO.FileMode.Open,
                            System.IO.FileAccess.Read,
                            System.IO.FileShare.ReadWrite Or System.IO.FileShare.Delete)

                            Dim hashBytes As Byte() = sha256.ComputeHash(stream)
                            Return metadataPrefix & "|" & System.BitConverter.ToString(hashBytes).Replace("-", "")
                        End Using
                    End Using
                Catch ex As System.Exception
                    Return metadataPrefix & "|<hash-unavailable>"
                End Try
            Catch ex As System.Exception
                Return ""
            End Try
        End Function

        ''' <summary>
        ''' Deterministically verifies that a produced artifact contains a real content mutation
        ''' relative to every comparable source input. The comparison is format-aware where a
        ''' stable semantic representation is available. For Open XML spreadsheets, ZIP/package
        ''' metadata and style-only changes are ignored: visible cell values and formulas are
        ''' compared instead, so re-saving an unchanged template cannot satisfy content_mutated.
        ''' </summary>
        Public Shared Function TryVerifyContentMutation(
            outputPath As System.String,
            inputPaths As System.Collections.Generic.IEnumerable(Of System.String),
            ByRef verificationReason As System.String) As System.Boolean

            verificationReason = System.String.Empty
            If System.String.IsNullOrWhiteSpace(outputPath) Then
                verificationReason = "output_path_missing"
                Return False
            End If

            Dim normalizedOutput As System.String
            Try
                normalizedOutput = System.IO.Path.GetFullPath(outputPath)
            Catch ex As System.Exception
                verificationReason = "output_path_invalid"
                Return False
            End Try

            If Not System.IO.File.Exists(normalizedOutput) Then
                verificationReason = "output_file_missing"
                Return False
            End If

            Dim comparisonFamily As System.String = GetContentMutationComparisonFamily(normalizedOutput)
            Dim comparableInputs As New System.Collections.Generic.List(Of System.String)()

            If inputPaths IsNot Nothing Then
                For Each rawInput As System.String In inputPaths
                    If System.String.IsNullOrWhiteSpace(rawInput) Then Continue For

                    Dim normalizedInput As System.String
                    Try
                        normalizedInput = System.IO.Path.GetFullPath(rawInput)
                    Catch ex As System.Exception
                        Continue For
                    End Try

                    If Not System.IO.File.Exists(normalizedInput) Then Continue For
                    If Not System.String.Equals(
                        GetContentMutationComparisonFamily(normalizedInput),
                        comparisonFamily,
                        System.StringComparison.OrdinalIgnoreCase) Then Continue For

                    If Not comparableInputs.Contains(normalizedInput, System.StringComparer.OrdinalIgnoreCase) Then
                        comparableInputs.Add(normalizedInput)
                    End If
                Next
            End If

            If comparableInputs.Count = 0 Then
                verificationReason = "no_comparable_source_input"
                Return False
            End If

            Dim outputSignature As System.String = ComputeArtifactContentSignature(normalizedOutput, comparisonFamily)
            If System.String.IsNullOrWhiteSpace(outputSignature) Then
                verificationReason = "output_content_signature_unavailable"
                Return False
            End If

            For Each inputPath As System.String In comparableInputs
                Dim inputSignature As System.String = ComputeArtifactContentSignature(inputPath, comparisonFamily)
                If System.String.IsNullOrWhiteSpace(inputSignature) Then
                    verificationReason = "source_content_signature_unavailable"
                    Return False
                End If

                If System.String.Equals(outputSignature, inputSignature, System.StringComparison.Ordinal) Then
                    verificationReason = "output_content_equals_source"
                    Return False
                End If
            Next

            verificationReason =
                "content_mutated_against_" &
                comparableInputs.Count.ToString(System.Globalization.CultureInfo.InvariantCulture) &
                "_comparable_source(s)"
            Return True
        End Function

        Public Shared Function GetVerifiedWorksheetMutationEffects(
            outputPath As System.String,
            inputPaths As System.Collections.Generic.IEnumerable(Of System.String)) As System.Collections.Generic.HashSet(Of System.String)

            Dim effects As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            If System.String.IsNullOrWhiteSpace(outputPath) OrElse Not System.IO.File.Exists(outputPath) Then Return effects
            If Not System.String.Equals(GetContentMutationComparisonFamily(outputPath), "openxml-spreadsheet", System.StringComparison.OrdinalIgnoreCase) Then Return effects

            Dim outputSheets As System.Collections.Generic.Dictionary(Of System.String, System.String) =
                ComputeSpreadsheetWorksheetContentSignatures(outputPath)
            If outputSheets.Count = 0 OrElse inputPaths Is Nothing Then Return effects

            For Each rawInput As System.String In inputPaths
                If System.String.IsNullOrWhiteSpace(rawInput) OrElse Not System.IO.File.Exists(rawInput) Then Continue For
                If Not System.String.Equals(GetContentMutationComparisonFamily(rawInput), "openxml-spreadsheet", System.StringComparison.OrdinalIgnoreCase) Then Continue For

                Dim inputSheets As System.Collections.Generic.Dictionary(Of System.String, System.String) =
                    ComputeSpreadsheetWorksheetContentSignatures(rawInput)

                For Each pair As System.Collections.Generic.KeyValuePair(Of System.String, System.String) In outputSheets
                    Dim sourceSignature As System.String = Nothing
                    If Not inputSheets.TryGetValue(pair.Key, sourceSignature) Then Continue For
                    If System.String.Equals(pair.Value, sourceSignature, System.StringComparison.Ordinal) Then Continue For

                    Dim effect As System.String = BuildWorksheetMutationEffect(pair.Key)
                    If effect <> System.String.Empty Then effects.Add(effect)
                Next
            Next

            Return effects
        End Function

        Public Shared Function BuildWorksheetMutationEffect(worksheetName As System.String) As System.String
            Dim normalized As System.String = If(worksheetName, System.String.Empty).Trim().ToLowerInvariant()
            If normalized = System.String.Empty Then Return System.String.Empty

            normalized = normalized.Replace("ä", "ae").Replace("ö", "oe").Replace("ü", "ue").Replace("ß", "ss")
            normalized = System.Text.RegularExpressions.Regex.Replace(normalized, "[^a-z0-9]+", "_").Trim("_"c)
            If normalized = System.String.Empty Then Return System.String.Empty
            If normalized.Length > 44 Then normalized = normalized.Substring(0, 44).TrimEnd("_"c)
            Return "worksheet_mutated." & normalized
        End Function

        Private Shared Function ComputeSpreadsheetWorksheetContentSignatures(
            path As System.String) As System.Collections.Generic.Dictionary(Of System.String, System.String)

            Dim result As New System.Collections.Generic.Dictionary(Of System.String, System.String)(System.StringComparer.OrdinalIgnoreCase)

            Using input As New System.IO.FileStream(path, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.ReadWrite Or System.IO.FileShare.Delete)
                Using archive As New System.IO.Compression.ZipArchive(input, System.IO.Compression.ZipArchiveMode.Read, leaveOpen:=False)
                    Dim sharedStrings As System.Collections.Generic.List(Of System.String) = ReadSpreadsheetSharedStrings(archive)
                    Dim workbookEntry As System.IO.Compression.ZipArchiveEntry = archive.GetEntry("xl/workbook.xml")
                    Dim relationshipsEntry As System.IO.Compression.ZipArchiveEntry = archive.GetEntry("xl/_rels/workbook.xml.rels")
                    If workbookEntry Is Nothing OrElse relationshipsEntry Is Nothing Then Return result

                    Dim workbookDocument As System.Xml.Linq.XDocument
                    Using stream As System.IO.Stream = workbookEntry.Open()
                        workbookDocument = System.Xml.Linq.XDocument.Load(stream)
                    End Using

                    Dim relationshipsDocument As System.Xml.Linq.XDocument
                    Using stream As System.IO.Stream = relationshipsEntry.Open()
                        relationshipsDocument = System.Xml.Linq.XDocument.Load(stream)
                    End Using

                    Dim targets As New System.Collections.Generic.Dictionary(Of System.String, System.String)(System.StringComparer.Ordinal)
                    For Each relationship As System.Xml.Linq.XElement In relationshipsDocument.Descendants().Where(Function(element As System.Xml.Linq.XElement) element.Name.LocalName = "Relationship")
                        Dim idAttribute As System.Xml.Linq.XAttribute = relationship.Attribute("Id")
                        Dim targetAttribute As System.Xml.Linq.XAttribute = relationship.Attribute("Target")
                        If idAttribute Is Nothing OrElse targetAttribute Is Nothing Then Continue For
                        targets(idAttribute.Value) = targetAttribute.Value
                    Next

                    For Each sheet As System.Xml.Linq.XElement In workbookDocument.Descendants().Where(Function(element As System.Xml.Linq.XElement) element.Name.LocalName = "sheet")
                        Dim nameAttribute As System.Xml.Linq.XAttribute = sheet.Attribute("name")
                        Dim relationshipAttribute As System.Xml.Linq.XAttribute = sheet.Attributes().FirstOrDefault(Function(attribute As System.Xml.Linq.XAttribute) attribute.Name.LocalName = "id")
                        If nameAttribute Is Nothing OrElse relationshipAttribute Is Nothing Then Continue For

                        Dim target As System.String = Nothing
                        If Not targets.TryGetValue(relationshipAttribute.Value, target) Then Continue For
                        target = target.Replace("\", "/")
                        If target.StartsWith("/", System.StringComparison.Ordinal) Then target = target.TrimStart("/"c)
                        If Not target.StartsWith("xl/", System.StringComparison.OrdinalIgnoreCase) Then target = "xl/" & target.TrimStart("/"c)

                        Dim worksheetEntry As System.IO.Compression.ZipArchiveEntry = archive.GetEntry(target)
                        If worksheetEntry Is Nothing Then Continue For

                        Dim components As New System.Collections.Generic.List(Of System.String)()
                        Using entryStream As System.IO.Stream = worksheetEntry.Open()
                            Dim document As System.Xml.Linq.XDocument = System.Xml.Linq.XDocument.Load(entryStream)
                            Dim cells As System.Collections.Generic.List(Of System.Xml.Linq.XElement) =
                                document.Descendants().Where(Function(element As System.Xml.Linq.XElement) element.Name.LocalName = "c").OrderBy(
                                    Function(element As System.Xml.Linq.XElement)
                                        Dim referenceAttribute As System.Xml.Linq.XAttribute = element.Attribute("r")
                                        Return If(referenceAttribute Is Nothing, System.String.Empty, referenceAttribute.Value)
                                    End Function,
                                    System.StringComparer.OrdinalIgnoreCase).ToList()

                            For Each cell As System.Xml.Linq.XElement In cells
                                Dim referenceAttribute As System.Xml.Linq.XAttribute = cell.Attribute("r")
                                Dim typeAttribute As System.Xml.Linq.XAttribute = cell.Attribute("t")
                                Dim cellReference As System.String = If(referenceAttribute Is Nothing, System.String.Empty, referenceAttribute.Value)
                                Dim cellType As System.String = If(typeAttribute Is Nothing, System.String.Empty, typeAttribute.Value)
                                Dim formulaElement As System.Xml.Linq.XElement = cell.Elements().FirstOrDefault(Function(element As System.Xml.Linq.XElement) element.Name.LocalName = "f")
                                Dim semanticValue As System.String = If(formulaElement IsNot Nothing, "formula", ResolveSpreadsheetCellValue(cell, cellType, sharedStrings))
                                If semanticValue <> System.String.Empty Then components.Add(cellReference & System.Char.ConvertFromUtf32(&H1F) & semanticValue)
                            Next
                        End Using

                        result(nameAttribute.Value) = ComputeSha256Text(System.String.Join(System.Char.ConvertFromUtf32(&H1E), components))
                    Next
                End Using
            End Using

            Return result
        End Function

        Private Shared Function GetContentMutationComparisonFamily(path As System.String) As System.String
            Dim extension As System.String = System.IO.Path.GetExtension(If(path, System.String.Empty)).ToLowerInvariant()
            Select Case extension
                Case ".xlsx", ".xlsm", ".xltx", ".xltm"
                    Return "openxml-spreadsheet"
                Case Else
                    Return extension
            End Select
        End Function

        Private Shared Function ComputeArtifactContentSignature(
            path As System.String,
            comparisonFamily As System.String) As System.String

            Try
                If System.String.Equals(
                    comparisonFamily,
                    "openxml-spreadsheet",
                    System.StringComparison.OrdinalIgnoreCase) Then

                    Return ComputeSpreadsheetCellContentSignature(path)
                End If

                Return ComputeFileSha256(path)
            Catch ex As System.Exception
                Return System.String.Empty
            End Try
        End Function

        Private Shared Function ComputeSpreadsheetCellContentSignature(path As System.String) As System.String
            Dim components As New System.Collections.Generic.List(Of System.String)()

            Using input As New System.IO.FileStream(
                path,
                System.IO.FileMode.Open,
                System.IO.FileAccess.Read,
                System.IO.FileShare.ReadWrite Or System.IO.FileShare.Delete)

                Using archive As New System.IO.Compression.ZipArchive(
                    input,
                    System.IO.Compression.ZipArchiveMode.Read,
                    leaveOpen:=False)

                    Dim sharedStrings As System.Collections.Generic.List(Of System.String) =
                        ReadSpreadsheetSharedStrings(archive)

                    Dim worksheetEntries As System.Collections.Generic.List(Of System.IO.Compression.ZipArchiveEntry) =
                        archive.Entries.
                            Where(
                                Function(entry As System.IO.Compression.ZipArchiveEntry)
                                    Return entry IsNot Nothing AndAlso
                                           entry.FullName.StartsWith("xl/worksheets/", System.StringComparison.OrdinalIgnoreCase) AndAlso
                                           entry.FullName.EndsWith(".xml", System.StringComparison.OrdinalIgnoreCase)
                                End Function).
                            OrderBy(
                                Function(entry As System.IO.Compression.ZipArchiveEntry) entry.FullName,
                                System.StringComparer.OrdinalIgnoreCase).
                            ToList()

                    For Each entry As System.IO.Compression.ZipArchiveEntry In worksheetEntries
                        components.Add("sheet=" & entry.FullName)

                        Using entryStream As System.IO.Stream = entry.Open()
                            Dim document As System.Xml.Linq.XDocument = System.Xml.Linq.XDocument.Load(entryStream)
                            Dim cells As System.Collections.Generic.List(Of System.Xml.Linq.XElement) =
                                document.Descendants().
                                    Where(Function(element As System.Xml.Linq.XElement) element.Name.LocalName = "c").
                                    OrderBy(
                                        Function(element As System.Xml.Linq.XElement)
                                            Dim referenceAttribute As System.Xml.Linq.XAttribute = element.Attribute("r")
                                            Return If(referenceAttribute Is Nothing, System.String.Empty, referenceAttribute.Value)
                                        End Function,
                                        System.StringComparer.OrdinalIgnoreCase).
                                    ToList()

                            For Each cell As System.Xml.Linq.XElement In cells
                                Dim referenceAttribute As System.Xml.Linq.XAttribute = cell.Attribute("r")
                                Dim typeAttribute As System.Xml.Linq.XAttribute = cell.Attribute("t")
                                Dim cellReference As System.String = If(referenceAttribute Is Nothing, System.String.Empty, referenceAttribute.Value)
                                Dim cellType As System.String = If(typeAttribute Is Nothing, System.String.Empty, typeAttribute.Value)
                                Dim formulaElement As System.Xml.Linq.XElement =
                                    cell.Elements().FirstOrDefault(Function(element As System.Xml.Linq.XElement) element.Name.LocalName = "f")

                                Dim semanticValue As System.String
                                If formulaElement IsNot Nothing Then
                                    ' Some OpenXML writers expand shared-formula followers from an empty
                                    ' <f t="shared"/> node into the full formula text on a no-op re-save.
                                    ' content_mutated is therefore a value/content guard, not a formula-text
                                    ' diff: preserve only formula presence here. A formula removed/replaced by
                                    ' a literal value still changes the signature; formula-authoring workflows
                                    ' should use a stronger dedicated effect if exact formula diffs are required.
                                    semanticValue = "formula"
                                Else
                                    semanticValue = ResolveSpreadsheetCellValue(cell, cellType, sharedStrings)
                                End If

                                If semanticValue <> System.String.Empty Then
                                    components.Add(cellReference & System.Char.ConvertFromUtf32(&H1F) & semanticValue)
                                End If
                            Next
                        End Using
                    Next
                End Using
            End Using

            Return ComputeSha256Text(System.String.Join(System.Char.ConvertFromUtf32(&H1E), components))
        End Function

        Private Shared Function ReadSpreadsheetSharedStrings(
            archive As System.IO.Compression.ZipArchive) As System.Collections.Generic.List(Of System.String)

            Dim result As New System.Collections.Generic.List(Of System.String)()
            If archive Is Nothing Then Return result

            Dim entry As System.IO.Compression.ZipArchiveEntry = archive.GetEntry("xl/sharedStrings.xml")
            If entry Is Nothing Then Return result

            Using entryStream As System.IO.Stream = entry.Open()
                Dim document As System.Xml.Linq.XDocument = System.Xml.Linq.XDocument.Load(entryStream)
                For Each item As System.Xml.Linq.XElement In document.Descendants().Where(Function(element As System.Xml.Linq.XElement) element.Name.LocalName = "si")

                    Dim text As System.String = System.String.Concat(
                        item.Descendants().
                            Where(Function(element As System.Xml.Linq.XElement) element.Name.LocalName = "t").
                            Select(Function(element As System.Xml.Linq.XElement) element.Value))
                    result.Add(text)
                Next
            End Using

            Return result
        End Function

        Private Shared Function ResolveSpreadsheetCellValue(
            cell As System.Xml.Linq.XElement,
            cellType As System.String,
            sharedStrings As System.Collections.Generic.IList(Of System.String)) As System.String

            If cell Is Nothing Then Return System.String.Empty

            If System.String.Equals(cellType, "inlineStr", System.StringComparison.OrdinalIgnoreCase) Then
                Return "value:" & System.String.Concat(
                    cell.Descendants().
                        Where(Function(element As System.Xml.Linq.XElement) element.Name.LocalName = "t").
                        Select(Function(element As System.Xml.Linq.XElement) element.Value))
            End If

            Dim valueElement As System.Xml.Linq.XElement =
                cell.Elements().FirstOrDefault(Function(element As System.Xml.Linq.XElement) element.Name.LocalName = "v")
            If valueElement Is Nothing Then Return System.String.Empty

            Dim rawValue As System.String = If(valueElement.Value, System.String.Empty)
            If System.String.Equals(cellType, "s", System.StringComparison.OrdinalIgnoreCase) Then
                Dim sharedStringIndex As System.Int32
                If System.Int32.TryParse(
                    rawValue,
                    System.Globalization.NumberStyles.Integer,
                    System.Globalization.CultureInfo.InvariantCulture,
                    sharedStringIndex) AndAlso
                   sharedStrings IsNot Nothing AndAlso
                   sharedStringIndex >= 0 AndAlso
                   sharedStringIndex < sharedStrings.Count Then

                    Return "value:" & sharedStrings(sharedStringIndex)
                End If
            End If

            ' Excel/OpenXML writers may serialize the same numeric double with slightly
            ' different low-order decimal digits and may add/remove the explicit t="n"
            ' marker. Canonicalize both forms to 14 significant digits. This keeps an
            ' untouched openpyxl re-save semantically equal to its source while still
            ' detecting user-visible numeric changes.
            If System.String.IsNullOrWhiteSpace(cellType) OrElse
               System.String.Equals(cellType, "n", System.StringComparison.OrdinalIgnoreCase) Then

                Dim numericValue As System.Double
                If System.Double.TryParse(
                    rawValue,
                    System.Globalization.NumberStyles.Float,
                    System.Globalization.CultureInfo.InvariantCulture,
                    numericValue) Then

                    Return "value:number:" & numericValue.ToString("G14", System.Globalization.CultureInfo.InvariantCulture)
                End If

                Return "value:number:" & rawValue
            End If

            Return "value:" & cellType & ":" & rawValue
        End Function

        Private Shared Function ComputeSha256Text(value As System.String) As System.String
            Dim bytes As System.Byte() = System.Text.Encoding.UTF8.GetBytes(If(value, System.String.Empty))
            Using sha256 As System.Security.Cryptography.SHA256 = System.Security.Cryptography.SHA256.Create()
                Return System.BitConverter.ToString(sha256.ComputeHash(bytes)).Replace("-", System.String.Empty)
            End Using
        End Function

        Private Shared Function ComputeFileSha256(path As System.String) As System.String
            Using sha256 As System.Security.Cryptography.SHA256 = System.Security.Cryptography.SHA256.Create()
                Using stream As New System.IO.FileStream(
                    path,
                    System.IO.FileMode.Open,
                    System.IO.FileAccess.Read,
                    System.IO.FileShare.ReadWrite Or System.IO.FileShare.Delete)

                    Return System.BitConverter.ToString(sha256.ComputeHash(stream)).Replace("-", System.String.Empty)
                End Using
            End Using
        End Function

        Friend Shared Function HasDifferentVerifiedContent(artifact As ToolCallSequencing.DeliverableArtifact) As System.Boolean
            If artifact Is Nothing OrElse System.String.IsNullOrEmpty(artifact.VerifiedContentSha256) Then Return False
            Try
                Return Not System.String.Equals(artifact.VerifiedContentSha256, ComputeFileSha256(artifact.SessionPath), System.StringComparison.Ordinal)
            Catch ex As System.IO.IOException
                Return False
            Catch ex As System.UnauthorizedAccessException
                Return False
            Catch ex As System.ArgumentException
                Return False
            End Try
        End Function

        Public Shared Function IsVerifiedArtifactRevisionCurrent(artifact As ToolCallSequencing.DeliverableArtifact) As System.Boolean
            If artifact Is Nothing OrElse System.String.IsNullOrWhiteSpace(artifact.SessionPath) Then Return False
            Try
                If Not System.IO.File.Exists(artifact.SessionPath) Then Return False
                ' Old continuation snapshots have no hash; retain their established compatibility behavior.
                If System.String.IsNullOrWhiteSpace(artifact.VerifiedContentSha256) Then Return True
                Return System.String.Equals(artifact.VerifiedContentSha256, ComputeFileSha256(artifact.SessionPath), System.StringComparison.Ordinal)
            Catch ex As System.Exception
                Return False
            End Try
        End Function

        Public Shared Function HasValidatedFinalDeliverable(runState As ToolCallSequencing.ToolingRunState) As Boolean
            If runState Is Nothing OrElse runState.RegisteredDeliverableArtifacts Is Nothing Then Return False

            For Each artifact In runState.RegisteredDeliverableArtifacts
                If artifact Is Nothing Then Continue For
                If artifact.LifecycleState <> ArtifactLifecycleState.Final Then Continue For
                If Not artifact.IsFinalDeliverable Then Continue For
                If Not artifact.IsExplicitContract Then Continue For
                If String.IsNullOrWhiteSpace(artifact.ArtifactId) Then Continue For
                If String.IsNullOrWhiteSpace(artifact.LogicalDeliverableId) Then Continue For
                If String.IsNullOrWhiteSpace(artifact.OutputSlotId) Then Continue For
                If artifact.DeliveryIntent <> ArtifactDeliveryIntent.DeliverToUser AndAlso
                   artifact.DeliveryIntent <> ArtifactDeliveryIntent.DeliverAndPersist Then Continue For
                If runState.HasExpectedDeliverableContract AndAlso
                   Not runState.IsQualifiedFinalArtifactForDelivery(artifact) Then Continue For
                Try
                    If IsVerifiedArtifactRevisionCurrent(artifact) Then Return True
                Catch
                End Try
            Next

            Return False
        End Function

        Private Shared Function CloneArtifact(
            source As ToolCallSequencing.DeliverableArtifact) As ToolCallSequencing.DeliverableArtifact

            If source Is Nothing Then Return Nothing

            Return New ToolCallSequencing.DeliverableArtifact With {
                .ArtifactId = If(source.ArtifactId, ""),
                .LogicalDeliverableId = If(source.LogicalDeliverableId, ""),
                .OutputSlotId = If(source.OutputSlotId, ""),
                .SessionPath = If(source.SessionPath, ""),
                .SourceTool = If(source.SourceTool, ""),
                .LegacyCompatibilityEligible = source.LegacyCompatibilityEligible,
                .LegacyFileDeleted = source.LegacyFileDeleted,
                .ProducerRetryHash = source.ProducerRetryHash,
                .OriginalLegacyHash = source.OriginalLegacyHash,
                .VerifiedPackageSources = If(source.VerifiedPackageSources Is Nothing, Nothing,
                    New System.Collections.Generic.Dictionary(Of System.String, System.String)(source.VerifiedPackageSources, System.StringComparer.OrdinalIgnoreCase)),
                .LegacySourceAccountedFor = source.LegacySourceAccountedFor,
                .WasObservedLegacyFileDelta = source.WasObservedLegacyFileDelta,
                .IsFinalDeliverable = source.IsFinalDeliverable,
                .LifecycleState = source.LifecycleState,
                .DeliveryIntent = source.DeliveryIntent,
                .StorageKind = source.StorageKind,
                .SupersedesArtifactId = If(source.SupersedesArtifactId, ""),
                .IsExplicitContract = source.IsExplicitContract,
                .RegisteredUtc = source.RegisteredUtc,
                .VerifiedContentSha256 = source.VerifiedContentSha256,
                .PreservedRevisionPath = source.PreservedRevisionPath,
                .CachedOriginalFileName = source.CachedOriginalFileName,
                .VerifiedAfterFailureSequence = source.VerifiedAfterFailureSequence,
                .VerifiedEffects = New System.Collections.Generic.HashSet(Of System.String)(
                    If(source.VerifiedEffects, New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)),
                    System.StringComparer.OrdinalIgnoreCase)
            }
        End Function

        Private Shared Sub RestoreArtifactSnapshot(
            target As System.Collections.Generic.List(Of ToolCallSequencing.DeliverableArtifact),
            snapshot As System.Collections.Generic.IEnumerable(Of ToolCallSequencing.DeliverableArtifact))

            If target Is Nothing Then Return

            target.Clear()

            If snapshot Is Nothing Then Return

            For Each artifact As ToolCallSequencing.DeliverableArtifact In snapshot
                target.Add(CloneArtifact(artifact))
            Next
        End Sub

        Private Shared Function ObjectDeclaresArtifacts(obj As JObject) As Boolean
            If obj Is Nothing Then Return False

            For Each propertyToken As JProperty In obj.Properties()
                If System.String.Equals(propertyToken.Name, "artifacts", System.StringComparison.Ordinal) Then
                    Return True
                End If
            Next

            Return False
        End Function

        Private Shared Function GetArgumentString(arguments As System.Collections.Generic.IDictionary(Of String, System.Object),
                                                   key As String) As String
            If arguments Is Nothing OrElse String.IsNullOrWhiteSpace(key) Then Return ""

            Dim raw As System.Object = Nothing
            If Not arguments.TryGetValue(key, raw) OrElse raw Is Nothing Then Return ""
            Return If(System.Convert.ToString(raw), "").Trim()
        End Function

        Private Shared Function LifecycleStateToProtocolValue(value As ArtifactLifecycleState) As String
            Select Case value
                Case ArtifactLifecycleState.Working
                    Return "working"
                Case ArtifactLifecycleState.Intermediate
                    Return "intermediate"
                Case ArtifactLifecycleState.Final
                    Return "final"
                Case ArtifactLifecycleState.Superseded
                    Return "superseded"
                Case Else
                    Return "intermediate"
            End Select
        End Function

        Private Shared Function DeliveryIntentToProtocolValue(value As ArtifactDeliveryIntent) As String
            Select Case value
                Case ArtifactDeliveryIntent.DeliverToUser
                    Return "deliver_to_user"
                Case ArtifactDeliveryIntent.PersistOnly
                    Return "persist_only"
                Case ArtifactDeliveryIntent.DeliverAndPersist
                    Return "deliver_and_persist"
                Case Else
                    Return "none"
            End Select
        End Function

        Private Shared Function StorageKindToProtocolValue(value As ArtifactStorageKind) As String
            Select Case value
                Case ArtifactStorageKind.SessionStaging
                    Return "session_staging"
                Case ArtifactStorageKind.ConnectedWorkspace
                    Return "connected_workspace"
                Case ArtifactStorageKind.HostManaged
                    Return "host_managed"
                Case Else
                    Return "unknown"
            End Select
        End Function

        Private Shared Sub AddArtifactArray(target As List(Of JArray), obj As JObject)
            If obj Is Nothing Then Return
            Dim token As JToken = obj("artifacts")
            If token IsNot Nothing AndAlso token.Type = JTokenType.Array Then target.Add(DirectCast(token, JArray))
        End Sub

        Private Shared Function GetString(obj As JObject, key As String) As String
            If obj Is Nothing OrElse String.IsNullOrWhiteSpace(key) Then Return ""
            Dim token As JToken = obj(key)
            If token Is Nothing OrElse token.Type = JTokenType.Null Then Return ""
            Return token.ToString().Trim()
        End Function

        Private Shared Function TryParseLifecycleState(
            value As String,
            ByRef result As ArtifactLifecycleState) As Boolean

            Select Case If(value, "").Trim().ToLowerInvariant()
                Case "working"
                    result = ArtifactLifecycleState.Working
                    Return True
                Case "intermediate"
                    result = ArtifactLifecycleState.Intermediate
                    Return True
                Case "final"
                    result = ArtifactLifecycleState.Final
                    Return True
                Case "superseded"
                    result = ArtifactLifecycleState.Superseded
                    Return True
                Case Else
                    Return False
            End Select
        End Function

        Private Shared Function TryParseDeliveryIntent(
            value As String,
            ByRef result As ArtifactDeliveryIntent) As Boolean

            Select Case If(value, "").Trim().ToLowerInvariant()
                Case "none"
                    result = ArtifactDeliveryIntent.None
                    Return True
                Case "deliver", "deliver_to_user"
                    result = ArtifactDeliveryIntent.DeliverToUser
                    Return True
                Case "persist", "persist_only"
                    result = ArtifactDeliveryIntent.PersistOnly
                    Return True
                Case "deliver_and_persist"
                    result = ArtifactDeliveryIntent.DeliverAndPersist
                    Return True
                Case Else
                    Return False
            End Select
        End Function

        Private Shared Function TryParseStorageKind(
            value As String,
            ByRef result As ArtifactStorageKind) As Boolean

            Select Case If(value, "").Trim().ToLowerInvariant()
                Case "unknown"
                    result = ArtifactStorageKind.Unknown
                    Return True
                Case "staging", "session_staging"
                    result = ArtifactStorageKind.SessionStaging
                    Return True
                Case "workspace", "connected_workspace"
                    result = ArtifactStorageKind.ConnectedWorkspace
                    Return True
                Case "host_managed"
                    result = ArtifactStorageKind.HostManaged
                    Return True
                Case Else
                    Return False
            End Select
        End Function
    End Class
End Namespace
