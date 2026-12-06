' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: ModelConfig.vb
' Purpose: Defines a mutable data container for the currently selected LLM/model configuration and
'          related runtime state used by model selection and invocation code.
'
' Architecture:
'  - Configuration Carrier: Instances are populated from INI/config dictionaries (e.g., via
'    `SharedMethods.CreateModelConfigFromDict`) and can be applied back to `ISharedContext` (e.g., via
'    `SharedMethods.ApplyModelConfig`).
'  - Credentials: Stores API key material and related flags (encryption/prefix handling) and OAuth2
'    configuration values used by callers.
'  - Runtime/Diagnostics State: Stores request/response strings, token counting, and token expiry information.
'  - Tooling Support: Stores tool definitions, instructions, and response handling configuration for
'    models/services that support tool use.
'  - Cloning: `Clone()` returns a shallow copy via `MemberwiseClone` for snapshotting.
' =============================================================================


Option Strict On
Option Explicit On

Namespace SharedLibrary
    Public Class ModelConfig

        Public Property APIKey As String
        Public Property APIKeyBack As String
        Public Property Temperature As String
        Public Property Timeout As Long
        Public Property ContextWindowTokens As System.Int32
        Public Property MaxOutputToken As Integer
        Public Property Model As String
        Public Property Endpoint As String
        Public Property HeaderA As String
        Public Property HeaderB As String
        Public Property APICall As String
        Public Property APICall_Object As String
        Public Property Response As String
        Public Property Anon As String
        Public Property TokenCount As String
        Public Property APIEncrypted As Boolean
        Public Property APIKeyPrefix As String
        Public Property OAuth2 As Boolean
        Public Property OAuth2ClientMail As String
        Public Property OAuth2Scopes As String
        Public Property OAuth2Endpoint As String
        Public Property OAuth2ATExpiry As Long
        Public Property ModelDescription As String
        Public Property DecodedAPI As String
        Public Property TokenExpiry As DateTime
        Public Property Parameter1 As String
        Public Property Parameter2 As String
        Public Property Parameter3 As String
        Public Property Parameter4 As String
        Public Property MergePrompt As String
        Public Property QueryPrompt As String
        Public Property Tool As Boolean
        Public Property ToolOnly As Boolean
        Public Property Deprecated As Boolean
        Public Property APICall_ToolInstructions As String
        Public Property APICall_ToolInstructions_Template As String
        Public Property APICall_ToolResponses As String
        Public Property ToolParameterDefaults As String = ""
        Public Property APICall_ToolResponses_Template As String
        Public Property ToolCallDetectionPattern As String
        Public Property ToolCallExtractionMap As String
        Public Property ToolName As String
        Public Property ToolInstructionsPrompt As String
        Public Property ToolDefinition As String
        Public Property ToolAPICall As String
        Public Property ToolPriority As Integer = 100
        Public Property ToolErrorHandling As String = "skip"
        ' Optional tool-owned, side-effect-free argument preparation that runs before schema validation/signature generation.
        ' Nothing preserves the original argument object unchanged; participating tools return the canonical object to validate and execute.
        Public Property ToolCallArgumentNormalizer As System.Func(Of System.Collections.Generic.IDictionary(Of System.String, System.Object), System.Collections.Generic.Dictionary(Of System.String, System.Object))
        Public Property APICall_ToolCallPart_Template As String = ""

        ' Project preference: capability-driven flag (not tool-specific) marking tools that are designed to
        ' complete an entire logical task in a single call (e.g. sandboxed script execution). The tooling loop
        ' uses this to discourage repeated, expensive re-invocations for work that could have been consolidated.
        Public Property PrefersSingleInvocation As Boolean = False

        ' Capability-driven flag: identical successful calls must still reach the tool implementation.
        ' Use this when repeat execution has observable contract semantics (for example session-cache verification).
        Public Property AllowRepeatedIdenticalCalls As Boolean = False

        ' Project preference: capability-driven flag (not tool-specific) marking a tool that is a general-purpose
        ' fallback strategy rather than a specialized tool. When a fallback tool fails on its first attempt and a
        ' capable non-fallback alternative (sharing a CapabilityTags entry) is available in the same session, the
        ' tooling loop advises re-routing to the specialized tool instead of entering a sticky repair loop.
        Public Property IsFallbackStrategy As Boolean = False

        ' Project preference: capability-driven, tool-agnostic capability identifiers this tool can act on
        ' (comma/semicolon/space separated, e.g. "docx_edit"). Used only to match a fallback tool against
        ' specialized alternatives that provide the same capability; never contains host- or tool-name logic.
        Public Property CapabilityTags As String = ""

        ' Host-authored, capability-level evidence emitted after a successful tool call.
        ' Values are comma/semicolon/space separated opaque effect identifiers such as
        ' "content_mutated". The orchestrator never infers these effects from tool names.
        ' A tool should declare only effects that its success result proves deterministically.
        Public Property VerifiedArtifactEffects As String = ""

        Public Function Clone() As ModelConfig
            Return DirectCast(Me.MemberwiseClone(), ModelConfig)
        End Function
    End Class

End Namespace
