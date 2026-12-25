' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: SharedMethods.AlternateModels.vb
' Purpose: Loads, filters, and applies alternative LLM/model configurations ("alternate models")
'          from an INI file, and transfers configuration values between `ISharedContext` and
'          `ModelConfig` for UI-driven selection and task-driven switching.
'
' Architecture:
'  - INI Parsing: `LoadAlternativeModels` reads an INI file, parses each section into a
'    `Dictionary(Of String, String)`, and materializes each section as a `ModelConfig`.
'  - ModelConfig Materialization: `CreateModelConfigFromDict` maps INI keys to `ModelConfig`
'    properties, initializes OAuth2-related fields, and resolves key material using `RealAPIKeyMC`.
'  - Context Snapshot/Restore: `GetCurrentConfig` snapshots the active configuration from
'    `ISharedContext`; `ApplyModelConfig` writes a `ModelConfig` back into `ISharedContext`.
'  - Filtering Rules: `ProcessModelSection` excludes deprecated entries and optionally excludes
'    `ToolOnly` entries; can also filter to only tool-capable definitions.
'  - UI Integration: `ShowModelSelection` uses `ModelSelectorForm` (single selection) and
'    `ShowMultipleModelSelection` uses `MultiModelSelectorForm` (multi-selection).
'  - Task-Based Selection: `GetSpecialTaskModel` scans INI sections for a given key (task flag)
'    set to a truthy value and applies the first matching section.
'
' Notes:
'  - The INI key `APIKeyEncrypted` is parsed into `ModelConfig.APIEncrypted`.
'  - Deprecated can be configured via both `Deprecated` and `NotAvailable`.
' =============================================================================

Option Strict On
Option Explicit On

Imports System.Windows.Forms
Imports SharedLibrary.SharedLibrary.SharedContext
Imports System.IO

Namespace SharedLibrary

    Partial Public Class SharedMethods

        Private Shared _missingAlternateModelCodeBasisWarningShown As Integer = 0

        Private Shared Sub ShowMissingAlternateModelCodeBasisWarningOnce()
            If System.Threading.Interlocked.CompareExchange(_missingAlternateModelCodeBasisWarningShown, 1, 0) <> 0 Then
                Return
            End If

            ShowCustomMessageBox(
                "No encryption key is installed in the registry. Alternate models with encryption turned on will not work until an encryption key is installed in the registry.",
                "Alternate Models")
        End Sub

        ''' <summary>
        ''' Creates a <see cref="ModelConfig"/> instance from an INI-section dictionary.
        ''' Populates properties from known keys, initializes OAuth2-related fields, and resolves
        ''' API key material using <c>RealAPIKeyMC</c>.
        ''' </summary>
        ''' <param name="configDict">Key/value pairs parsed from an INI section.</param>
        ''' <param name="context">Shared context used for defaults and API key resolution.</param>
        ''' <param name="Description">Model display description (typically taken from the INI section name).</param>
        ''' <returns>A populated <see cref="ModelConfig"/> instance.</returns>
        Public Shared Function CreateModelConfigFromDict(ByVal configDict As Dictionary(Of String, String), context As ISharedContext, Description As String, Optional strictErrors As System.Boolean = False) As ModelConfig
            Dim mc As New ModelConfig()

            Try
                Dim defaultMergePrompt As String = ""
                If context IsNot Nothing AndAlso context.SP_MergePrompt IsNot Nothing Then
                    defaultMergePrompt = context.SP_MergePrompt
                End If

                mc.APIKey = GetConfigString(configDict, "APIKey")
                mc.Endpoint = GetConfigString(configDict, "Endpoint")
                mc.HeaderA = GetConfigString(configDict, "HeaderA")
                mc.HeaderB = GetConfigString(configDict, "HeaderB")
                mc.Response = GetConfigString(configDict, "Response")
                mc.APICall = GetConfigString(configDict, "APICall")
                mc.APICall_Object = GetConfigString(configDict, "APICall_Object")
                mc.Timeout = GetConfigLong(configDict, "Timeout", 0)
                mc.ContextWindowTokens = GetConfigInt(configDict, "ContextWindowTokens", 0)
                mc.MaxOutputToken = GetConfigInt(configDict, "MaxOutputToken", 0)
                mc.Temperature = GetConfigString(configDict, "Temperature")
                mc.Model = GetConfigString(configDict, "Model")
                mc.APIEncrypted = ParseBoolean(configDict, "APIKeyEncrypted")
                mc.APIKeyPrefix = GetConfigString(configDict, "APIKeyPrefix")
                mc.OAuth2 = ParseBoolean(configDict, "OAuth2")
                mc.OAuth2ClientMail = GetConfigString(configDict, "OAuth2ClientMail")
                mc.OAuth2Scopes = GetConfigString(configDict, "OAuth2Scopes")
                mc.OAuth2Endpoint = GetConfigString(configDict, "OAuth2Endpoint")
                mc.OAuth2ATExpiry = GetConfigLong(configDict, "OAuth2ATExpiry", 3600)
                mc.Parameter1 = GetConfigString(configDict, "Parameter1")
                mc.Parameter2 = GetConfigString(configDict, "Parameter2")
                mc.Parameter3 = GetConfigString(configDict, "Parameter3")
                mc.Parameter4 = GetConfigString(configDict, "Parameter4")
                mc.MergePrompt = GetConfigString(configDict, "MergePrompt", defaultMergePrompt)
                mc.QueryPrompt = GetConfigString(configDict, "QueryPrompt")
                mc.ModelDescription = If(Description, "")

                mc.APIKeyBack = mc.APIKey

                mc.TokenExpiry = Microsoft.VisualBasic.DateAndTime.DateAdd(Microsoft.VisualBasic.DateInterval.Year, -1, DateTime.Now)
                mc.DecodedAPI = ""

                If mc.OAuth2 Then
                    Dim resolvedApiKey As String = RealAPIKeyMC(mc.APIKey, True, mc, context)
                    mc.APIKey = If(resolvedApiKey, "").Replace("\n", "").Trim()
                Else
                    mc.DecodedAPI = If(RealAPIKeyMC(mc.APIKey, False, mc, context), "")
                End If

                mc.Tool = ParseBoolean(configDict, "Tool")
                mc.ToolOnly = ParseBoolean(configDict, "ToolOnly")
                mc.Deprecated = ParseBoolean(configDict, "Off") OrElse ParseBoolean(configDict, "Deprecated")

                mc.APICall_ToolInstructions = GetConfigString(configDict, "APICall_ToolInstructions")
                mc.APICall_ToolInstructions_Template = GetConfigString(configDict, "APICall_ToolInstructions_Template")
                mc.APICall_ToolResponses = GetConfigString(configDict, "APICall_ToolResponses")
                mc.APICall_ToolResponses_Template = GetConfigString(configDict, "APICall_ToolResponses_Template")
                mc.APICall_ToolCallPart_Template = GetConfigString(configDict, "APICall_ToolCallPart_Template")
                mc.ToolCallDetectionPattern = GetConfigString(configDict, "ToolCallDetectionPattern")
                mc.ToolCallExtractionMap = GetConfigString(configDict, "ToolCallExtractionMap")

                mc.ToolName = GetConfigString(configDict, "ToolName")
                mc.ToolInstructionsPrompt = GetConfigString(configDict, "ToolInstructionsPrompt")
                mc.ToolDefinition = GetConfigString(configDict, "ToolDefinition")
                mc.ToolAPICall = GetConfigString(configDict, "ToolAPICall")
                mc.ToolErrorHandling = GetConfigString(configDict, "ToolErrorHandling", "skip")
                mc.ToolParameterDefaults = GetConfigString(configDict, "ToolParameterDefaults")
                mc.CapabilityTags = GetConfigString(configDict, "CapabilityTags")

                mc.ToolPriority = GetConfigInt(configDict, "ToolPriority", 100)

            Catch ex As System.Exception
                If strictErrors Then
                    Throw New System.InvalidOperationException("The configured model could not be materialized (" & ex.GetType().Name & ").", ex)
                End If
                If TypeOf ex Is InvalidOperationException AndAlso
                   ex.Message.Equals("Missing CodeBasis for encrypted alternate model API key.", StringComparison.Ordinal) Then

                    ShowMissingAlternateModelCodeBasisWarningOnce()
                Else
                    ShowCustomMessageBox("Error in CreateModelConfigFromDict: " & ex.Message)
                End If
            End Try

            Return mc
        End Function

        Private Shared Function GetConfigString(ByVal configDict As Dictionary(Of String, String), ByVal key As String, Optional ByVal defaultValue As String = "") As String
            If configDict Is Nothing Then
                Return defaultValue
            End If

            Dim value As String = Nothing
            If configDict.TryGetValue(key, value) AndAlso value IsNot Nothing Then
                Return value
            End If

            Return defaultValue
        End Function

        Private Shared Function GetConfigLong(ByVal configDict As Dictionary(Of String, String), ByVal key As String, ByVal defaultValue As Long) As Long
            Dim rawValue As String = GetConfigString(configDict, key, "")

            If String.IsNullOrWhiteSpace(rawValue) Then
                Return defaultValue
            End If

            Dim parsedValue As Long
            If Long.TryParse(rawValue, Globalization.NumberStyles.Integer, Globalization.CultureInfo.InvariantCulture, parsedValue) Then
                Return parsedValue
            End If

            Return defaultValue
        End Function

        Private Shared Function GetConfigInt(ByVal configDict As Dictionary(Of String, String), ByVal key As String, ByVal defaultValue As Integer) As Integer
            Dim rawValue As String = GetConfigString(configDict, key, "")

            If String.IsNullOrWhiteSpace(rawValue) Then
                Return defaultValue
            End If

            Dim parsedValue As Integer
            If Integer.TryParse(rawValue, Globalization.NumberStyles.Integer, Globalization.CultureInfo.InvariantCulture, parsedValue) Then
                Return parsedValue
            End If

            Return defaultValue
        End Function

        ''' <summary>
        ''' Creates a <see cref="ModelConfig"/> snapshot from values currently stored in <see cref="ISharedContext"/>.
        ''' </summary>
        ''' <param name="context">Source context containing the active configuration values.</param>
        ''' <returns>A populated <see cref="ModelConfig"/> instance.</returns>
        Public Shared Function GetCurrentConfig(ByVal context As ISharedContext) As ModelConfig
            Dim mc As New ModelConfig()
            Try
                ' Copy active context values into a ModelConfig snapshot.
                mc.APIKey = If(String.IsNullOrEmpty(context.INI_APIKey_2), "", context.INI_APIKey_2)
                mc.APIKeyBack = If(String.IsNullOrEmpty(context.INI_APIKeyBack_2), "", context.INI_APIKeyBack_2)
                mc.Endpoint = If(String.IsNullOrEmpty(context.INI_Endpoint_2), "", context.INI_Endpoint_2)
                mc.HeaderA = If(String.IsNullOrEmpty(context.INI_HeaderA_2), "", context.INI_HeaderA_2)
                mc.HeaderB = If(String.IsNullOrEmpty(context.INI_HeaderB_2), "", context.INI_HeaderB_2)
                mc.Response = If(String.IsNullOrEmpty(context.INI_Response_2), "", context.INI_Response_2)
                mc.Anon = If(String.IsNullOrEmpty(context.INI_Anon_2), "", context.INI_Anon_2)
                mc.TokenCount = If(String.IsNullOrEmpty(context.INI_TokenCount_2), "", context.INI_TokenCount_2)
                mc.APICall = If(String.IsNullOrEmpty(context.INI_APICall_2), "", context.INI_APICall_2)
                mc.APICall_Object = If(String.IsNullOrEmpty(context.INI_APICall_Object_2), "", context.INI_APICall_Object_2)
                mc.Timeout = context.INI_Timeout_2
                mc.MaxOutputToken = context.INI_MaxOutputToken_2
                mc.Temperature = If(String.IsNullOrEmpty(context.INI_Temperature_2), "", context.INI_Temperature_2)
                mc.Model = If(String.IsNullOrEmpty(context.INI_Model_2), "", context.INI_Model_2)
                mc.APIEncrypted = context.INI_APIEncrypted_2
                mc.APIKeyPrefix = If(String.IsNullOrEmpty(context.INI_APIKeyPrefix_2), "", context.INI_APIKeyPrefix_2)
                mc.OAuth2 = context.INI_OAuth2_2
                mc.OAuth2ClientMail = If(String.IsNullOrEmpty(context.INI_OAuth2ClientMail_2), "", context.INI_OAuth2ClientMail_2)
                mc.OAuth2Scopes = If(String.IsNullOrEmpty(context.INI_OAuth2Scopes_2), "", context.INI_OAuth2Scopes_2)
                mc.OAuth2Endpoint = If(String.IsNullOrEmpty(context.INI_OAuth2Endpoint_2), "", context.INI_OAuth2Endpoint_2)
                mc.OAuth2ATExpiry = context.INI_OAuth2ATExpiry_2
                mc.MergePrompt = If(String.IsNullOrEmpty(context.SP_MergePrompt), "", context.SP_MergePrompt)
                mc.DecodedAPI = context.DecodedAPI_2
                mc.TokenExpiry = context.TokenExpiry_2

                ' === CAPTURE TOOLING PROPERTIES ===
                mc.APICall_ToolInstructions = context.INI_APICall_ToolInstructions_2
                mc.APICall_ToolInstructions_Template = context.INI_APICall_ToolInstructions_Template_2
                mc.APICall_ToolResponses = context.INI_APICall_ToolResponses_2
                mc.APICall_ToolResponses_Template = context.INI_APICall_ToolResponses_Template_2
                mc.APICall_ToolCallPart_Template = context.INI_APICall_ToolCallPart_Template_2
                mc.ToolCallDetectionPattern = context.INI_ToolCallDetectionPattern_2
                mc.ToolCallExtractionMap = context.INI_ToolCallExtractionMap_2

            Catch ex As System.Exception
                Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error in GetCurrentConfig: " & ex.Message, "Error")
            End Try
            Return mc
        End Function

        ''' <summary>
        ''' Applies the specified <see cref="ModelConfig"/> to the provided <see cref="ISharedContext"/>.
        ''' </summary>
        ''' <param name="context">Target context to receive the configuration values.</param>
        ''' <param name="config">Source configuration values to apply.</param>
        ''' <param name="ErrorFlag">
        ''' Optional error-suppression flag. When <c>True</c>, repeated UI error reporting is suppressed by this method.
        ''' </param>
        Public Shared Sub ApplyModelConfig(ByVal context As ISharedContext, ByVal config As ModelConfig, Optional ByRef ErrorFlag As Boolean = False)
            Try
                context.INI_APIKey_2 = If(Not String.IsNullOrEmpty(config.APIKey), config.APIKey, "")
                context.INI_APIKeyBack_2 = If(Not String.IsNullOrEmpty(config.APIKeyBack), config.APIKeyBack, "")
                context.INI_Endpoint_2 = If(Not String.IsNullOrEmpty(config.Endpoint), config.Endpoint, "")
                context.INI_HeaderA_2 = If(Not String.IsNullOrEmpty(config.HeaderA), config.HeaderA, "")
                context.INI_HeaderB_2 = If(Not String.IsNullOrEmpty(config.HeaderB), config.HeaderB, "")
                context.INI_Response_2 = If(Not String.IsNullOrEmpty(config.Response), config.Response, "")
                context.INI_Anon_2 = If(Not String.IsNullOrEmpty(config.Anon), config.Anon, "")
                context.INI_TokenCount_2 = If(Not String.IsNullOrEmpty(config.TokenCount), config.TokenCount, "")
                context.INI_APICall_2 = If(Not String.IsNullOrEmpty(config.APICall), config.APICall, "")
                context.INI_APICall_Object_2 = If(Not String.IsNullOrEmpty(config.APICall_Object), config.APICall_Object, "")
                context.INI_Timeout_2 = If(config.Timeout <> 0, config.Timeout, 0)
                context.INI_MaxOutputToken_2 = If(config.MaxOutputToken <> 0, config.MaxOutputToken, 0)
                context.INI_Temperature_2 = If(Not String.IsNullOrEmpty(config.Temperature), config.Temperature, "")
                context.INI_Model_2 = If(Not String.IsNullOrEmpty(config.Model), config.Model, "")
                context.INI_APIEncrypted_2 = config.APIEncrypted
                context.INI_APIKeyPrefix_2 = If(Not String.IsNullOrEmpty(config.APIKeyPrefix), config.APIKeyPrefix, "")
                context.INI_OAuth2_2 = config.OAuth2
                context.INI_OAuth2ClientMail_2 = If(Not String.IsNullOrEmpty(config.OAuth2ClientMail), config.OAuth2ClientMail, "")
                context.INI_OAuth2Scopes_2 = If(Not String.IsNullOrEmpty(config.OAuth2Scopes), config.OAuth2Scopes, "")
                context.INI_OAuth2Endpoint_2 = If(Not String.IsNullOrEmpty(config.OAuth2Endpoint), config.OAuth2Endpoint, "")
                context.INI_OAuth2ATExpiry_2 = If(config.OAuth2ATExpiry <> 0, config.OAuth2ATExpiry, 3600)
                context.DecodedAPI_2 = config.DecodedAPI
                context.TokenExpiry_2 = config.TokenExpiry
                context.INI_Model_Parameter1 = If(Not String.IsNullOrEmpty(config.Parameter1), config.Parameter1, "")
                context.INI_Model_Parameter2 = If(Not String.IsNullOrEmpty(config.Parameter2), config.Parameter2, "")
                context.INI_Model_Parameter3 = If(Not String.IsNullOrEmpty(config.Parameter3), config.Parameter3, "")
                context.INI_Model_Parameter4 = If(Not String.IsNullOrEmpty(config.Parameter4), config.Parameter4, "")
                context.SP_MergePrompt = If(Not String.IsNullOrEmpty(config.MergePrompt), config.MergePrompt, "")
                If Not TypeOf context Is IsolatedModelCallContext Then
                    SP_QueryPrompt = If(Not String.IsNullOrEmpty(config.QueryPrompt), config.QueryPrompt, "")
                End If

                ' === APPLY TOOLING PROPERTIES ===
                ' These are shared/module-level variables used by LLM() for tool-related behavior.
                context.INI_APICall_ToolInstructions_2 = If(Not String.IsNullOrEmpty(config.APICall_ToolInstructions), config.APICall_ToolInstructions, "")
                context.INI_APICall_ToolInstructions_Template_2 = If(Not String.IsNullOrEmpty(config.APICall_ToolInstructions_Template), config.APICall_ToolInstructions_Template, "")
                context.INI_APICall_ToolResponses_2 = If(Not String.IsNullOrEmpty(config.APICall_ToolResponses), config.APICall_ToolResponses, "")
                context.INI_APICall_ToolResponses_Template_2 = If(Not String.IsNullOrEmpty(config.APICall_ToolResponses_Template), config.APICall_ToolResponses_Template, "")
                context.INI_APICall_ToolCallPart_Template_2 = If(Not String.IsNullOrEmpty(config.APICall_ToolCallPart_Template), config.APICall_ToolCallPart_Template, "")
                context.INI_ToolCallDetectionPattern_2 = If(Not String.IsNullOrEmpty(config.ToolCallDetectionPattern), config.ToolCallDetectionPattern, "")
                context.INI_ToolCallExtractionMap_2 = If(Not String.IsNullOrEmpty(config.ToolCallExtractionMap), config.ToolCallExtractionMap, "")

                ErrorFlag = False

            Catch ex As System.Exception
                If TypeOf context Is IsolatedModelCallContext Then Throw
                If Not ErrorFlag Then
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error in ApplyModelConfig: " & ex.Message, "Error")
                End If
                ErrorFlag = True
            End Try
        End Sub

        ''' <summary>
        ''' Restores a previously captured default configuration by applying it to the provided context.
        ''' </summary>
        ''' <param name="context">Target context to receive the configuration values.</param>
        ''' <param name="originalConfig">Configuration snapshot to restore.</param>
        Public Shared Sub RestoreDefaults(ByVal context As ISharedContext, ByVal originalConfig As ModelConfig)
            ApplyModelConfig(context, originalConfig)
        End Sub

        ''' <summary>
        ''' Loads alternative model configurations from an INI file.
        ''' Each INI section is treated as one model configuration; section names are stored in
        ''' <see cref="ModelConfig.ModelDescription"/> (possibly extended with <c>ModelNote</c> and tooling suffix).
        ''' Deprecation and tool-only filters are applied in <c>ProcessModelSection</c>.
        ''' </summary>
        ''' <param name="iniFilePath">Path to the INI file.</param>
        ''' <param name="context">Shared context used when creating <see cref="ModelConfig"/> instances.</param>
        ''' <param name="Title">The purpose for which the models are used (used only for error message text).</param>
        ''' <param name="includeToolOnly">If <c>True</c>, includes <c>ToolOnly</c> entries; otherwise excludes them.</param>
        ''' <param name="toolsOnly">
        ''' If <c>True</c>, only returns entries that contain a <c>ToolDefinition</c> or <c>ToolInstructionsPrompt</c>.
        ''' </param>
        ''' <returns>List of parsed <see cref="ModelConfig"/> entries (empty if the file is missing or has no sections).</returns>
        Private NotInheritable Class AlternativeModelIniSection
            Public Property Description As String
            Public Property Values As Dictionary(Of String, String)
        End Class

        Private NotInheritable Class AlternativeModelIniCacheEntry
            Public Property FileLength As Long
            Public Property LastWriteUtcTicks As Long
            Public Property Sections As List(Of AlternativeModelIniSection)
            Public Property StrictValidated As System.Boolean
        End Class

        Private Shared ReadOnly _alternativeModelIniCacheSync As New Object()
        Private Shared ReadOnly _alternativeModelIniCache As New Dictionary(Of String, AlternativeModelIniCacheEntry)(StringComparer.OrdinalIgnoreCase)

        Private Shared Function NormalizeAlternativeModelIniPath(ByVal iniFilePath As String) As String
            Dim source As String = If(iniFilePath, "").Trim()
            If String.IsNullOrWhiteSpace(source) Then Return ""

            Dim resolved As String = ConfigurationResourceLoader.ResolveForRead(source, "alternate model configuration")
            If String.IsNullOrWhiteSpace(resolved) Then Return ""

            Try
                Return System.IO.Path.GetFullPath(resolved)
            Catch
                Return resolved
            End Try
        End Function

        Private Shared Function ParseAlternativeModelIniSections(ByVal lines As IEnumerable(Of String), Optional strictParsing As System.Boolean = False) As List(Of AlternativeModelIniSection)
            Dim sections As New List(Of AlternativeModelIniSection)()
            Dim currentDict As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
            Dim description As String = ""

            For Each rawLine As String In lines
                Dim trimmedLine As String = If(rawLine, "").Trim()

                If String.IsNullOrEmpty(trimmedLine) OrElse trimmedLine.StartsWith(";") Then
                    Continue For
                End If

                If strictParsing Then
                    If trimmedLine.StartsWith("#", System.StringComparison.Ordinal) Then Continue For
                    If trimmedLine.StartsWith("[", System.StringComparison.Ordinal) AndAlso
                       (Not trimmedLine.EndsWith("]", System.StringComparison.Ordinal) OrElse trimmedLine.Length <= 2) Then
                        Throw New System.IO.InvalidDataException("The alternate-model configuration contains an invalid section header.")
                    End If
                    If Not trimmedLine.StartsWith("[", System.StringComparison.Ordinal) AndAlso
                       (System.String.IsNullOrWhiteSpace(description) OrElse trimmedLine.IndexOf("="c) <= 0) Then
                        Throw New System.IO.InvalidDataException("The alternate-model configuration contains a value outside a valid section or an invalid assignment.")
                    End If
                End If

                If trimmedLine.StartsWith("[") AndAlso trimmedLine.EndsWith("]") Then
                    If Not String.IsNullOrWhiteSpace(description) Then
                        sections.Add(New AlternativeModelIniSection With {
                            .Description = description,
                            .Values = New Dictionary(Of String, String)(currentDict, StringComparer.OrdinalIgnoreCase)
                        })
                        currentDict.Clear()
                    End If

                    description = trimmedLine.Substring(1, trimmedLine.Length - 2).Trim()
                    Continue For
                End If

                Dim tokens() As String = trimmedLine.Split(New Char() {"="c}, 2)
                If tokens.Length = 2 Then
                    Dim key As String = tokens(0).Trim()
                    Dim value As String = tokens(1).Trim()
                    currentDict(key) = value
                End If
            Next

            If Not String.IsNullOrWhiteSpace(description) Then
                sections.Add(New AlternativeModelIniSection With {
                    .Description = description,
                    .Values = New Dictionary(Of String, String)(currentDict, StringComparer.OrdinalIgnoreCase)
                })
            End If

            Return sections
        End Function

        Private Shared Function GetAlternativeModelIniSections(ByVal iniFilePath As String,
                                                               ByRef cacheHit As Boolean,
                                                               Optional requireReadable As System.Boolean = False) As List(Of AlternativeModelIniSection)
            cacheHit = False
            Dim normalizedPath As String = NormalizeAlternativeModelIniPath(iniFilePath)
            If String.IsNullOrWhiteSpace(normalizedPath) Then
                If requireReadable Then Throw New System.IO.IOException("The configured alternate-model source could not be resolved.")
                Return New List(Of AlternativeModelIniSection)()
            End If

            ' The automatic INI updater may update the local alternate-model file from a background
            ' thread. Serialize the short local file read with that write so callers can only ever
            ' observe a complete pre-update or post-update file, never a partially rewritten file.
            ' Network/source resolution happens before this lock and is therefore not serialized here.
            SyncLock _alternativeModelIniCacheSync
                If Not File.Exists(normalizedPath) Then
                    If requireReadable Then Throw New System.IO.IOException("The configured alternate-model source is missing or unreadable.")
                    Return New List(Of AlternativeModelIniSection)()
                End If

                Dim beforeInfo As New FileInfo(normalizedPath)
                Dim beforeLength As Long = beforeInfo.Length
                Dim beforeTicks As Long = beforeInfo.LastWriteTimeUtc.Ticks

                Dim cached As AlternativeModelIniCacheEntry = Nothing
                If _alternativeModelIniCache.TryGetValue(normalizedPath, cached) AndAlso
                   cached IsNot Nothing AndAlso
                   cached.FileLength = beforeLength AndAlso
                   cached.LastWriteUtcTicks = beforeTicks AndAlso
                   cached.Sections IsNot Nothing AndAlso
                   (Not requireReadable OrElse cached.StrictValidated) Then
                    cacheHit = True
                    Return cached.Sections
                End If

                Dim parsed As List(Of AlternativeModelIniSection) =
                    ParseAlternativeModelIniSections(File.ReadAllLines(normalizedPath), strictParsing:=requireReadable)

                Dim afterInfo As New FileInfo(normalizedPath)
                Dim afterLength As Long = afterInfo.Length
                Dim afterTicks As Long = afterInfo.LastWriteTimeUtc.Ticks

                If beforeLength = afterLength AndAlso beforeTicks = afterTicks Then
                    _alternativeModelIniCache(normalizedPath) = New AlternativeModelIniCacheEntry With {
                        .FileLength = afterLength,
                        .LastWriteUtcTicks = afterTicks,
                        .Sections = parsed,
                        .StrictValidated = requireReadable
                    }
                End If

                Return parsed
            End SyncLock
        End Function

        ''' <summary>
        ''' Warms only the context-independent INI parse cache. No Office COM, WinForms,
        ''' API-key resolution, restricted-access evaluation, or ModelConfig mutation occurs.
        ''' Safe for a background startup task.
        ''' </summary>
        Public Shared Sub WarmAlternativeModelsCache(ByVal iniFilePath As String)
            Try
                Dim normalizedPath As String = NormalizeAlternativeModelIniPath(iniFilePath)
                If String.IsNullOrWhiteSpace(normalizedPath) OrElse Not File.Exists(normalizedPath) Then Return

                Dim cacheHit As Boolean = False
                Dim ignored As List(Of AlternativeModelIniSection) =
                    GetAlternativeModelIniSections(normalizedPath, cacheHit)
            Catch
                ' Non-fatal. LoadAlternativeModels will retry synchronously on demand.
            End Try
        End Sub

        ''' <summary>
        ''' Warms the decrypted-API-key cache for all encrypted models in the given INI file.
        ''' This pre-runs the expensive PBKDF2 key derivation (see DecodeStringStrong) so the first
        ''' model-list build (e.g. opening the local chat) is not blocked by decryption.
        ''' Only pure crypto/registry work is performed - no Office COM, no WinForms, and no
        ''' ModelConfig materialization (which could show message boxes) occurs. Safe for a
        ''' background startup task. On any failure the on-demand path decrypts normally.
        ''' </summary>
        ''' <param name="iniFilePath">Path to the alternative-models INI file.</param>
        ''' <param name="context">Shared context providing the CodeBasis used for decryption.</param>
        Public Shared Sub WarmAlternativeModelsDecryptCache(ByVal iniFilePath As String, ByVal context As ISharedContext)
            Try
                Dim normalizedPath As String = NormalizeAlternativeModelIniPath(iniFilePath)
                If String.IsNullOrWhiteSpace(normalizedPath) OrElse Not File.Exists(normalizedPath) Then Return

                Dim cacheHit As Boolean = False
                Dim sections As List(Of AlternativeModelIniSection) =
                    GetAlternativeModelIniSections(normalizedPath, cacheHit)

                Dim codebasis As String = ""
                Dim codebasisResolved As Boolean = False

                For Each section As AlternativeModelIniSection In sections
                    If section Is Nothing OrElse section.Values Is Nothing Then Continue For

                    ' Only non-OAuth2 encrypted keys go through DecodeString. OAuth2 resolution
                    ' is intentionally left to the on-demand path (it may involve network calls).
                    If ParseBoolean(section.Values, "OAuth2") Then Continue For
                    If Not ParseBoolean(section.Values, "APIKeyEncrypted") Then Continue For

                    Dim apiKey As String = GetConfigString(section.Values, "APIKey")
                    If String.IsNullOrWhiteSpace(apiKey) Then Continue For

                    Dim prefix As String = GetConfigString(section.Values, "APIKeyPrefix")
                    If Not String.IsNullOrEmpty(prefix) AndAlso apiKey.StartsWith(prefix) Then
                        apiKey = apiKey.Substring(prefix.Length)
                    End If

                    If Not codebasisResolved Then
                        codebasis = ResolveRestrictedAccessCodebasis(context)
                        codebasisResolved = True

                        If String.IsNullOrWhiteSpace(codebasis) Then
                            Return
                        End If
                    End If

                    ' Populates _decodeStringCache as a side effect; result is discarded here.
                    Dim ignored As String = DecodeString(apiKey, codebasis)
                Next
            Catch
                ' Non-fatal. The on-demand decrypt path runs normally if the cache is cold.
            End Try
        End Sub

        Public Shared Function LoadAlternativeModels(ByVal iniFilePath As String,
                                                      context As ISharedContext,
                                                      Optional Title As String = "",
                                                      Optional includeToolOnly As Boolean = False,
                                                      Optional toolsOnly As Boolean = False) As List(Of ModelConfig)

            Dim sourceIdentifier As String = If(iniFilePath, "")
            Dim models As New List(Of ModelConfig)()
            Try
                iniFilePath = NormalizeAlternativeModelIniPath(sourceIdentifier)
                If String.IsNullOrWhiteSpace(iniFilePath) OrElse Not File.Exists(iniFilePath) Then
                    ShowCustomMessageBox($"INI file for alternative models not found (update {AN2}.ini): " & ConfigurationResourceLoader.GetSafeSourceIdentifier(sourceIdentifier))
                    Return models
                End If

                Dim cacheHit As Boolean = False
                Dim sections As List(Of AlternativeModelIniSection) =
                    GetAlternativeModelIniSections(iniFilePath, cacheHit)

                For Each section As AlternativeModelIniSection In sections
                    If section Is Nothing OrElse
                       String.IsNullOrWhiteSpace(section.Description) OrElse
                       section.Values Is Nothing Then
                        Continue For
                    End If

                    ' Materialization remains per-call and context-sensitive by design:
                    ' restricted access, defaults, API key resolution, and filters keep
                    ' exactly the same semantics as before. Only file I/O/parsing is cached.
                    ProcessModelSection(section.Values,
                                        section.Description,
                                        context,
                                        models,
                                        includeToolOnly,
                                        toolsOnly)
                Next

                System.Diagnostics.Debug.WriteLine(
                    "[PERF] LoadAlternativeModels: cache=" &
                    If(cacheHit, "hit", "miss") &
                    "; path=" & iniFilePath &
                    "; models=" & models.Count.ToString(System.Globalization.CultureInfo.InvariantCulture))

            Catch ex As System.Exception
                ShowCustomMessageBox($"Error reading INI file for models {If(String.IsNullOrWhiteSpace(Title), " ", $"for '{Title}' ")}({ConfigurationResourceLoader.GetSafeSourceIdentifier(sourceIdentifier)}): " & ex.Message)
            End Try
            Return models
        End Function

        Private Shared Function IsModelAccessibleForCurrentUser(ByVal configDict As Dictionary(Of String, String),
                                                                ByVal context As ISharedContext) As Boolean
            Dim restrictedAccess As String = GetConfigString(configDict, "RestrictedAccess")
            If String.IsNullOrWhiteSpace(restrictedAccess) Then
                Return True
            End If

            Dim storedUserCodes As String = ""
            If context IsNot Nothing Then
                storedUserCodes = If(context.INI_RestrictedModelAccessCode, "")
            End If

            Dim userCodes As HashSet(Of String) = SplitRestrictedAccessTokens(storedUserCodes)
            If userCodes.Count = 0 Then
                Return False
            End If

            Dim requiredCodes As HashSet(Of String) = SplitRestrictedAccessTokens(DecodeRestrictedAccessValue(restrictedAccess, context))
            If requiredCodes.Count = 0 Then
                Return False
            End If

            For Each requiredCode In requiredCodes
                If userCodes.Contains(requiredCode) Then
                    Return True
                End If
            Next

            Return False
        End Function

        Private Shared Function SplitRestrictedAccessTokens(ByVal value As String) As HashSet(Of String)
            Dim tokens As New HashSet(Of String)(StringComparer.Ordinal)

            If String.IsNullOrWhiteSpace(value) Then
                Return tokens
            End If

            For Each token As String In value.Split(New Char() {","c, ";"c}, StringSplitOptions.RemoveEmptyEntries)
                Dim trimmedToken As String = token.Trim()
                If Not String.IsNullOrWhiteSpace(trimmedToken) Then
                    tokens.Add(trimmedToken)
                End If
            Next

            Return tokens
        End Function

        Private Shared Function DecodeRestrictedAccessValue(ByVal value As String, ByVal context As ISharedContext) As String
            Dim rawValue As String = RemoveCR(If(value, "")).Trim()
            If String.IsNullOrWhiteSpace(rawValue) Then
                Return ""
            End If

            Dim codebasis As String = ResolveRestrictedAccessCodebasis(context)
            If String.IsNullOrWhiteSpace(codebasis) Then
                Return rawValue
            End If

            Dim decodedValue As String = DecodeString(rawValue, codebasis)
            If String.IsNullOrWhiteSpace(decodedValue) OrElse
               decodedValue.StartsWith("Error:", StringComparison.OrdinalIgnoreCase) Then
                Return rawValue
            End If

            Return RemoveCR(decodedValue).Trim()
        End Function

        Private Shared Function ResolveRestrictedAccessCodebasis(ByVal context As ISharedContext) As String
            Dim codebasis As String = ""

            If context IsNot Nothing Then
                codebasis = If(context.Codebasis, "")
            End If

            If String.IsNullOrWhiteSpace(codebasis) Then
                If IsEmptyOrBlank(Int_CodeBasis) Then
                    codebasis = GetConfigurationRegistryValue(RegPath_CodeBasis)
                Else
                    codebasis = Int_CodeBasis
                End If

                If context IsNot Nothing Then
                    context.Codebasis = codebasis
                End If
            End If

            Return If(codebasis, "").Trim()
        End Function

        ''' <summary>
        ''' Processes a single INI section dictionary and adds a corresponding <see cref="ModelConfig"/> to <paramref name="models"/>
        ''' if the section passes deprecation and tool-related filters.
        ''' </summary>
        ''' <param name="currentDict">The parsed key/value pairs for the current INI section.</param>
        ''' <param name="description">The base description derived from the INI section header.</param>
        ''' <param name="context">Shared context passed to <see cref="CreateModelConfigFromDict"/>.</param>
        ''' <param name="models">The destination list for accepted model configurations.</param>
        ''' <param name="includeToolOnly">Whether to include <c>ToolOnly</c> entries.</param>
        ''' <param name="toolsOnly">Whether to only include tool definitions.</param>
        Private Shared Sub ProcessModelSection(currentDict As Dictionary(Of String, String),
                                               description As String,
                                               context As ISharedContext,
                                               models As List(Of ModelConfig),
                                               includeToolOnly As Boolean,
                                               toolsOnly As Boolean)
            ' Exclude deprecated sections.
            If ParseBoolean(currentDict, "Depreciated") OrElse ParseBoolean(currentDict, "Deprecated") Then
                Return
            End If

            If Not IsModelAccessibleForCurrentUser(currentDict, context) Then
                Return
            End If

            ' Exclude ToolOnly sections unless explicitly included.
            Dim isToolOnly = ParseBoolean(currentDict, "ToolOnly")
            If isToolOnly AndAlso Not includeToolOnly Then
                Return
            End If

            ' If selecting tools only, require a tool definition or tool prompt.
            If toolsOnly Then
                Dim hasToolDef = currentDict.ContainsKey("ToolDefinition") AndAlso Not String.IsNullOrWhiteSpace(currentDict("ToolDefinition"))
                Dim hasToolPrompt = currentDict.ContainsKey("ToolInstructionsPrompt") AndAlso Not String.IsNullOrWhiteSpace(currentDict("ToolInstructionsPrompt"))
                If Not hasToolDef AndAlso Not hasToolPrompt Then
                    Return
                End If
            End If

            ' Build description with ModelNote
            Dim finalDescription As String = BuildModelDescription(description, currentDict)

            ' Only add ToolingSuffix for MODELS that can call tools (have APICall_ToolInstructions),
            ' NOT for tools/sources themselves (toolsOnly=True or Tool=True).
            If Not toolsOnly Then
                Dim hasToolInstructions = currentDict.ContainsKey("APICall_ToolInstructions") AndAlso
                                          Not String.IsNullOrWhiteSpace(currentDict("APICall_ToolInstructions"))
                Dim isTool = ParseBoolean(currentDict, "Tool")

                ' Add suffix only if: can call tools AND is not itself a tool
                If hasToolInstructions AndAlso Not isTool AndAlso Not finalDescription.EndsWith(ToolingSuffix) Then
                    finalDescription &= ToolingSuffix
                End If
            End If

            Dim mc = CreateModelConfigFromDict(currentDict, context, finalDescription)
            models.Add(mc)
        End Sub

        ''' <summary>
        ''' Builds the model display description by combining the section header with the optional <c>ModelNote</c> value.
        ''' </summary>
        ''' <param name="sectionHeader">The INI section header (e.g., "GPT-4").</param>
        ''' <param name="configDict">The configuration dictionary for the section.</param>
        ''' <returns>The combined description: "SectionHeader - ModelNote" or "SectionHeader" if no ModelNote is present.</returns>
        Private Shared Function BuildModelDescription(ByVal sectionHeader As String, ByVal configDict As Dictionary(Of String, String)) As String
            Dim modelNote As String = ""
            If configDict.ContainsKey("ModelNote") Then
                modelNote = configDict("ModelNote").Trim()
            End If

            If Not String.IsNullOrWhiteSpace(modelNote) Then
                Return sectionHeader & " - " & modelNote
            Else
                Return sectionHeader
            End If
        End Function

        ''' <summary>
        ''' Snapshot of the default configuration captured prior to applying an alternate model.
        ''' </summary>
        Public Shared originalConfig As ModelConfig

        ''' <summary>
        ''' Stores the current "reset to default after use" UI checkbox state as used by callers.
        ''' </summary>
        Public Shared OptionChecked As Boolean = False

        ''' <summary>
        ''' Indicates whether <see cref="originalConfig"/> is currently considered valid/available for restore logic.
        ''' </summary>
        Public Shared originalConfigLoaded As Boolean = False

        ''' <summary>
        ''' Stores the models selected by the multi-model selector dialog.
        ''' </summary>
        Public Shared SelectedAlternateModels As List(Of ModelConfig)

        ''' <summary>
        ''' Stores the last selected alternate model display name (used for preselection).
        ''' </summary>
        Public Shared LastAlternateModel As String = ""

        ''' <summary>
        ''' Displays a single-selection model picker dialog and applies the chosen configuration to the provided context.
        ''' Also captures the current configuration into <see cref="originalConfig"/> for optional restoration.
        ''' </summary>
        ''' <param name="context">Shared context to be updated.</param>
        ''' <param name="iniFilePath">Path to the INI file containing alternative models.</param>
        ''' <param name="Title">Dialog title.</param>
        ''' <param name="Listtype">Dialog label above the listbox.</param>
        ''' <param name="OptionText">Checkbox label controlling reset-to-default behavior.</param>
        ''' <param name="UseCase">Selection mode (passed to <c>ModelSelectorForm</c>).</param>
        ''' <returns><c>True</c> if the dialog completed with OK; otherwise <c>False</c>.</returns>
        Public Shared Function ShowModelSelection(ByVal context As ISharedContext, iniFilePath As String, Optional Title As String = "Freestyle", Optional Listtype As String = "Select the model you want to use:", Optional OptionText As String = "Reset to default model after use", Optional UseCase As Integer = 1) As Boolean
            Try
                ' Back up the current configuration into `originalConfig` for restore behavior.
                originalConfig = GetCurrentConfig(context)
                originalConfigLoaded = True

                Dim selector As New ModelSelectorForm(iniFilePath, context, Title, Listtype, OptionText, UseCase)
                Dim __safeDialogOwner573 As System.Windows.Forms.IWin32Window = Global.SharedLibrary.SharedLibrary.SharedMethods.ResolveSameThreadDialogOwner()
                If If(__safeDialogOwner573 IsNot Nothing, selector.ShowDialog(__safeDialogOwner573), selector.ShowDialog()) = DialogResult.OK Then
                    If selector.UseDefault AndAlso UseCase = 1 Then
                        RestoreDefaults(context, originalConfig)
                    ElseIf selector.SelectedModel IsNot Nothing Then
                        ApplyModelConfig(context, selector.SelectedModel)
                    End If

                    If selector.SelectedModel IsNot Nothing Then
                        Dim m As ModelConfig = selector.SelectedModel
                        LastAlternateModel = If(Not String.IsNullOrWhiteSpace(m.ModelDescription), m.ModelDescription, m.Model)
                    End If

                    Return True
                Else
                    Return False
                End If
            Catch ex As System.Exception
                Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error in ShowModelSelection: " & ex.Message, "Error")
                Return False
            End Try
        End Function

        ''' <summary>
        ''' Displays a multi-selection model picker dialog and stores the chosen models in <see cref="SelectedAlternateModels"/>.
        ''' </summary>
        ''' <param name="context">Shared context used for INI parsing defaults and key resolution.</param>
        ''' <param name="modelPath">Path to the INI file; environment variables are expanded.</param>
        ''' <returns><c>True</c> if the dialog completed with OK and at least one model was selected; otherwise <c>False</c>.</returns>
        Public Shared Function ShowMultipleModelSelection(context As ISharedContext,
                                                  modelPath As String) As Boolean
            Try
                Dim iniPath As String = If(modelPath, "").Trim()
                If String.IsNullOrWhiteSpace(iniPath) OrElse Not ConfigurationResourceLoader.CanResolve(iniPath) Then
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("The configured alternate model source is invalid or unsupported.", AN)
                    Return False
                End If

                Dim alternativeModels As System.Collections.Generic.List(Of ModelConfig) = LoadAlternativeModels(iniPath, context)
                If alternativeModels Is Nothing OrElse alternativeModels.Count = 0 Then
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("No alternate model configurations found in the specified file.", AN)
                    Return False
                End If

                Using form As New MultiModelSelectorForm(alternativeModels, LastAlternateModel, AN & " - Select Alternate Models", True, "")
                    Dim __safeDialogOwner617 As System.Windows.Forms.IWin32Window = Global.SharedLibrary.SharedLibrary.SharedMethods.ResolveSameThreadDialogOwner()
                    If If(__safeDialogOwner617 IsNot Nothing, form.ShowDialog(__safeDialogOwner617), form.ShowDialog()) <> System.Windows.Forms.DialogResult.OK Then
                        Return False
                    End If

                    SelectedAlternateModels = form.SelectedModels
                    If SelectedAlternateModels Is Nothing OrElse SelectedAlternateModels.Count = 0 Then
                        Return False
                    End If

                    Return True
                End Using
            Catch ex As System.Exception
                Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error during multi-model selection: " & ex.Message, AN)
                Return False
            End Try
        End Function

        ''' <summary>
        ''' Retrieves and applies the first model whose INI section contains a key matching <paramref name="Task"/>
        ''' with a truthy value (True/Yes/Wahr/Ja/On/1).
        ''' </summary>
        ''' <param name="context">Shared context to receive the selected model configuration.</param>
        ''' <param name="iniFilePath">Path to the INI file.</param>
        ''' <param name="Task">Key name to locate in each INI section.</param>
        ''' <param name="UseCase">Selection mode (currently unused by this method).</param>
        ''' <returns><c>True</c> if a matching model was found and applied; otherwise <c>False</c>.</returns>
        Public Shared Function GetSpecialTaskModel(ByVal context As ISharedContext,
                                               ByVal iniFilePath As String,
                                               ByVal Task As String,
                                               Optional ByVal UseCase As Integer = 1) As Boolean
            Dim reason As System.String = Nothing
            Return GetSpecialTaskModelWithReason(context, iniFilePath, Task, reason, UseCase)
        End Function

        Public Shared Function GetSpecialTaskModelWithReason(ByVal context As ISharedContext,
                                               ByVal iniFilePath As String,
                                               ByVal Task As String,
                                               ByRef reason As System.String,
                                               Optional ByVal UseCase As Integer = 1) As Boolean
            reason = "no_matching_assignment"
            If String.IsNullOrWhiteSpace(Task) Then Return False

            ' Nested OCR/media helpers receive private call contexts too. They must not write
            ' the module's originalConfig or SP_QueryPrompt used by concurrent chat/UI calls.
            If TypeOf context Is IsolatedModelCallContext Then
                Dim pinned As IsolatedSpecialTaskModel = DirectCast(context, IsolatedModelCallContext).PinnedResolution
                If pinned IsNot Nothing AndAlso System.String.Equals(pinned.TaskName, Task.Trim(), System.StringComparison.OrdinalIgnoreCase) Then
                    If Not pinned.UsesSecondApi Then Return False
                    Dim pinnedModel As ModelConfig = GetCurrentConfig(pinned.Context)
                    pinnedModel.Parameter1 = pinned.Context.INI_Model_Parameter1
                    pinnedModel.Parameter2 = pinned.Context.INI_Model_Parameter2
                    pinnedModel.Parameter3 = pinned.Context.INI_Model_Parameter3
                    pinnedModel.Parameter4 = pinned.Context.INI_Model_Parameter4
                    ApplyModelConfig(context, pinnedModel)
                    Return True
                End If
                Dim isolatedModel As ModelConfig = Nothing
                Dim contextTokens As System.Int32
                DirectCast(context, IsolatedModelCallContext).AssignmentContextTokens = 0
                If Not TryResolveIsolatedTaskAssignment(context, iniFilePath, Task.Trim(), isolatedModel, contextTokens) Then Return False
                ApplyModelConfig(context, isolatedModel)
                ValidateIsolatedModelConfiguration(context, True)
                DirectCast(context, IsolatedModelCallContext).AssignmentContextTokens = contextTokens
                Return True
            End If

            Try
                originalConfigLoaded = False
                originalConfig = GetCurrentConfig(context)
                originalConfigLoaded = True

                Dim cacheHit As Boolean = False
                Dim sections As List(Of AlternativeModelIniSection) = GetAlternativeModelIniSections(iniFilePath, cacheHit)
                Dim normalizedTask As String = Task.Trim()

                For Each section As AlternativeModelIniSection In sections
                    If section Is Nothing OrElse section.Values Is Nothing Then Continue For

                    Dim raw As String = Nothing
                    If Not section.Values.TryGetValue(normalizedTask, raw) Then Continue For
                    If Not IsTruthyIniValue(raw) Then Continue For
                    If Not IsModelAccessibleForCurrentUser(section.Values, context) Then
                        reason = "assignment_inaccessible"
                        Continue For
                    End If

                    Dim model As ModelConfig = CreateModelConfigFromDict(section.Values, context, section.Description)
                    If model Is Nothing Then
                        reason = "invalid_model_configuration"
                        Continue For
                    End If

                    ApplyModelConfig(context, model)
                    Return True
                Next

                Return False
            Catch ex As System.Exception
                reason = "model_configuration_error"
                ShowCustomMessageBox($"Error reading INI file for alternative models ({ConfigurationResourceLoader.GetSafeSourceIdentifier(iniFilePath)}): " & ex.Message)
                Return False
            End Try
        End Function

        Private Shared Function IsTruthyIniValue(ByVal rawValue As String) As Boolean
            Dim raw As String = If(rawValue, "")
            Dim semicolonIndex As Integer = raw.IndexOf(";"c)
            If semicolonIndex >= 0 Then raw = raw.Substring(0, semicolonIndex)
            Dim hashIndex As Integer = raw.IndexOf("#"c)
            If hashIndex >= 0 Then raw = raw.Substring(0, hashIndex)
            raw = raw.Trim()

            If raw.Length >= 2 AndAlso
               ((raw.StartsWith(System.Char.ConvertFromUtf32(34)) AndAlso raw.EndsWith(System.Char.ConvertFromUtf32(34))) OrElse
                (raw.StartsWith("'") AndAlso raw.EndsWith("'"))) Then
                raw = raw.Substring(1, raw.Length - 2).Trim()
            End If

            Select Case raw.ToLowerInvariant()
                Case "true", "yes", "wahr", "ja", "on", "1"
                    Return True
                Case Else
                    Return False
            End Select
        End Function

        Public Structure ModelConfigScopeSnapshot
            Public ActiveConfig As ModelConfig
            Public OriginalConfigSnapshot As ModelConfig
            Public OriginalConfigLoadedSnapshot As Boolean
            Public RestoreModuleState As System.Boolean
        End Structure

        Public Shared Function CaptureModelConfigScope(ByVal context As ISharedContext) As ModelConfigScopeSnapshot
            Dim snapshot As New ModelConfigScopeSnapshot()

            If context IsNot Nothing Then
                snapshot.ActiveConfig = GetCurrentConfig(context)
            End If

            snapshot.RestoreModuleState = Not TypeOf context Is IsolatedModelCallContext
            If snapshot.RestoreModuleState Then
                snapshot.OriginalConfigSnapshot = originalConfig
                snapshot.OriginalConfigLoadedSnapshot = originalConfigLoaded
            End If

            Return snapshot
        End Function

        Public Shared Sub RestoreModelConfigScope(ByVal context As ISharedContext,
                                                  ByVal snapshot As ModelConfigScopeSnapshot)
            Try
                If context IsNot Nothing AndAlso snapshot.ActiveConfig IsNot Nothing Then
                    RestoreDefaults(context, snapshot.ActiveConfig)
                End If
            Catch
            End Try

            If snapshot.RestoreModuleState Then
                originalConfig = snapshot.OriginalConfigSnapshot
                originalConfigLoaded = snapshot.OriginalConfigLoadedSnapshot
            End If
        End Sub

    End Class
End Namespace
