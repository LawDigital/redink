' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: SharedContext.vb
' Purpose: Defines `SharedContext`, a shared, mutable context container that implements
'          `ISharedContext` and is used to pass configuration values and prompt strings
'          through the SharedLibrary and host add-ins.
'
' Architecture:
'  - `ISharedContext` defines the complete contract (properties) for shared settings and
'    runtime values that are initialized by each host project (e.g., in `ThisAddIn.Properties.vb`)
'    and then read/updated by SharedLibrary code.
'  - `SharedContext` provides the concrete implementation via auto-properties, making the
'    context easy to construct, initialize, and pass around as a single object.
'  - `SharedContext.New()` initializes the two list properties used as an in-memory prompt
'    library (`PromptTitles` and `PromptLibrary`).
'
' Maintenance:
'  - When adding a new shared property, update both `ISharedContext` and the corresponding
'    `SharedContext` implementation, and ensure each host project initializes it consistently
'    (see the existing checklist below).
' =============================================================================

' The compiled version of Red Ink also ...
'

Option Strict On
Option Explicit On

Namespace SharedLibrary
    Partial Public Class SharedContext

        Implements ISharedContext

        ' To add new Shared Properties (e.g., common configuration variable such as INI_Model or system prompts such as SP_Explain):
        ' 
        ' 1. Add Property declaration to ISharedContext interface below
        ' 2. Implement Property below  (with Implements ISharedContext.PropertyName)
        ' 3. Update for each project the ThisAddIn.Properties.vb file to initialize the Property
        ' 4. Search and update SharedLibrary / Core / Config / ShareMethods.LoadConfig.vb (search for a pre-existing Property usage)
        ' 5. Search and update SharedLibrary / Core / Config / ShareMethods.Settings.vb (search for a pre-existing Property usage)
        ' 6. Search and update SharedLibrary / Core / Definitions / SharedMethods.Constants.vb (if you need to update Property usage)
        ' 7. Add a default value in Sharedlibrary / Core / Constants if there is one and include it in the exclusion list of UpdateAppConfig() (no one needed for Boolean = False or empty strings)
        ' 8. Update the IsBooleanSetting() in SharedLibrary / Core / Config / ShareMethods.Settings.vb

        Public Interface ISharedContext

            Property INI_APIKey As String
            Property INI_APIKeyBack As String
            Property INI_Temperature As String
            Property INI_Timeout As Long
            Property INI_MaxOutputToken As Integer
            Property INI_Model As String
            Property INI_Endpoint As String
            Property INI_HeaderA As String
            Property INI_HeaderB As String
            Property INI_APICall As String
            Property INI_APICall_Object As String
            Property INI_Response As String
            Property INI_Anon As String
            Property INI_TokenCount As String
            Property INI_DoubleS As Boolean
            Property INI_Clean As Boolean
            Property INI_Ignore As Boolean
            Property INI_Location As String
            Property INI_NoDash As Boolean
            Property INI_MarkdownBubbles As Boolean
            Property INI_PreCorrection As String
            Property INI_PostCorrection As String
            Property INI_APIEncrypted As Boolean
            Property INI_APIKeyPrefix As String
            Property INI_MarkupMethodOutlook As Integer
            Property INI_MarkupDiffCap As Integer
            Property INI_MarkupRegexCap As Integer
            Property INI_OAuth2 As Boolean
            Property INI_OAuth2ClientMail As String
            Property INI_OAuth2Scopes As String
            Property INI_OAuth2Endpoint As String
            Property INI_OAuth2ATExpiry As Long
            Property INI_SecondAPI As Boolean
            Property INI_APIKey_2 As String
            Property INI_APIKeyBack_2 As String
            Property INI_Temperature_2 As String
            Property INI_Timeout_2 As Long
            Property INI_MaxOutputToken_2 As Integer
            Property INI_Model_2 As String
            Property INI_Endpoint_2 As String
            Property INI_HeaderA_2 As String
            Property INI_HeaderB_2 As String
            Property INI_APICall_2 As String
            Property INI_APICall_Object_2 As String
            Property INI_Response_2 As String
            Property INI_Anon_2 As String
            Property INI_TokenCount_2 As String
            Property INI_APIEncrypted_2 As Boolean
            Property INI_APIKeyPrefix_2 As String
            Property INI_OAuth2_2 As Boolean
            Property INI_OAuth2ClientMail_2 As String
            Property INI_OAuth2Scopes_2 As String
            Property INI_OAuth2Endpoint_2 As String
            Property INI_OAuth2ATExpiry_2 As Long
            Property INI_APIDebug As Boolean
            Property INI_Crashlog As Boolean
            Property INI_UseHostColorOutlook As Boolean
            Property INI_UsageRestrictions As String
            Property INI_LogPath As String
            Property INI_PythonAgentPath As String
            Property INI_AllowLegacyDocFiles As Boolean
            Property INI_JsRunDisable As Boolean
            Property INI_BrowserToolsDisable As Boolean
            Property INI_PlayWrightPath As String
            Property INI_PlayWrightUseLocalCache As Boolean

            Property INI_AutoPilotAutoStart As Boolean
            Property INI_AutoPilotSchedulerLocalChat As Boolean
            Property INI_MonitorLink As String
            Property INI_AutoPilotQueueMessage As String
            Property INI_Language1 As String
            Property INI_Language2 As String
            Property INI_DefaultPrefix As String
            Property INI_KeepFormat1 As Boolean
            Property INI_KeepFormat2 As Boolean
            Property INI_KeepFormatCap As Integer
            Property INI_MarkdownConvert As Boolean
            Property INI_KeepParaFormatInline As Boolean
            Property INI_ReplaceText1 As Boolean
            Property INI_ReplaceText2 As Boolean
            Property INI_ReplaceText2Override As String
            Property INI_RestrictedModelAccessCode As String
            Property INI_DoMarkupOutlook As Boolean
            Property INI_DoMarkupWord As Boolean
            Property INI_WordCommentSelectionTracking As System.Boolean
            Property INI_ChunkOCR As Integer
            Property INI_RoastMe As Boolean
            Property INI_SimpleMenuOverride As Boolean
            Property INI_SimpleMenuDefault As Boolean
            Property INI_SimpleMenuHide As String
            Property INI_MenuBlock As String
            Property INI_LogRedactionTerms As String
            Property INI_WebServerBlock As Integer
            Property DecodedAPI As String
            Property DecodedAPI_2 As String
            Property TokenExpiry As DateTime
            Property TokenExpiry_2 As DateTime
            Property Codebasis As String
            Property GPTSetupError As Boolean
            Property INIloaded As Boolean
            Property RDV As String
            Property InitialConfigFailed As Boolean
            Property INI_ContextMenu As Boolean
            Property INI_NoLocalConfig As Boolean

            Property INI_ForceDrawioLocal As Boolean
            Property INI_UpdateCheckInterval As Integer
            Property INI_UpdatePath As String
            Property INI_HelpMeInkyPath As String
            Property INI_DiscussInkyPath As String
            Property INI_DiscussInkyPathLocal As String
            Property INI_ExtractorPath As String
            Property INI_ExtractorPathLocal As String
            Property INI_TabularReviewPath As System.String
            Property INI_TabularReviewPathLocal As System.String
            Property INI_RenameLibPath As String
            Property INI_RenameLibPathLocal As String

            Property INI_DataCollectorPath As String
            Property INI_MailMoverPath As String
            Property INI_MailMoverPathLocal As String

            Property INI_RedactionInstructionsPath As String
            Property INI_RedactionInstructionsPathLocal As String
            Property INI_SpeechModelPath As String
            Property INI_LocalModelPath As String
            Property INI_DictionaryPath As String
            Property INI_DictionaryPathLocal As String
            Property INI_DictionarySegmentPrompt As Boolean
            Property INI_TTSEndpoint As String

            Property INI_STT_Google As String
            Property INI_STT_OpenAI As String
            Property INI_STT_Azure As String
            Property INI_STT_Google_ProjectID As String
            Property INI_STT_Azure_SpeechKey As String

            Property SP_Translate As String
            Property SP_Translate_Multi As String

            Property SP_Translate_Multi_Source As String
            Property SP_Translate_Document As String
            Property SP_Translate_Style_Close As String
            Property SP_Translate_Style_Natural As String
            Property SP_Translate_Style_Adapt As String
            Property SP_Translate_Length_Flexible As String
            Property SP_Translate_Length_Similar As String
            Property SP_Translate_Length_Fit As String
            Property SP_Translate_Pdf_Line As String
            Property SP_Translate_Pdf_Group As String
            Property SP_Translate_Pdf_Retry As String
            Property SP_Translate_Office_Retry As String
            Property SP_Correct As String

            Property SP_Correct_Document As String
            Property SP_Improve As String
            Property SP_Explain As String
            Property SP_FindClause As String
            Property SP_FindClause_Clean As String
            Property SP_ApplyDocStyle As String
            Property SP_ApplyDocStyle_NumberingHint As String
            Property SP_DocCheck_Clause As String
            Property SP_DocCheck_MultiClause As String
            Property SP_DocCheck_MultiClauseSum As String
            Property SP_DocCheck_MultiClauseSum_Bubbles As String
            Property SP_SuggestTitles As String
            Property SP_Friendly As String
            Property SP_Convincing As String
            Property SP_NoFillers As String
            Property SP_Podcast As String
            Property SP_Compact As String
            Property SP_MyStyle_Word As String
            Property SP_MyStyle_Outlook As String
            Property SP_MyStyle_Apply As String
            Property SP_Shorten As String
            Property SP_Filibuster As String
            Property SP_ArgueAgainst As String
            Property SP_InsertClipboard As String
            Property SP_Summarize As String
            Property SP_Markup As String
            Property SP_JustifyMarkup As String
            Property SP_MailReply As String
            Property SP_MailSumup As String
            Property SP_MailSumup2 As String
            Property SP_AIMailSearch1 As String
            Property SP_AIMailSearch2 As String
            Property SP_AIMailSearch3 As String
            Property SP_FreestyleText As String
            Property SP_FreestyleNoText As String
            Property SP_Freestyle_Document As String
            Property SP_SwitchParty As String
            Property SP_Anonymize As String
            Property SP_SwitchParty_Document As String
            Property SP_Anonymize_Document As String
            Property SP_Extract As String
            Property SP_ExtractBuilder As String
            Property SP_ExtractSchema As String
            Property SP_MergeDateRows As String
            Property SP_Rename As String
            Property SP_Regex As String
            Property SP_RemoveClutter As String
            Property SP_Redact As String
            Property SP_CheckforII As String
            Property SP_CheckforPhishing As String
            Property SP_ContextSearch As String
            Property SP_ContextSearchMulti As String
            Property SP_WriteNeatly As String
            Property SP_RangeOfCells As String
            Property SP_ParseFile As String
            Property SP_Ignore As String
            Property SP_Add_Tooling As String
            Property SP_Add_Markers As String
            Property SP_Add_KeepFormulasIntact As String
            Property SP_Add_KeepHTMLIntact As String
            Property SP_Add_KeepInlineIntact As String
            Property SP_Add_NoMarkdown As String
            Property SP_Add_Bubbles As String
            Property SP_Add_BubblesExtract As String
            Property SP_Add_BubblesReply As String
            Property SP_Add_Bubbles_Format As String
            Property SP_Add_Batch As String
            Property SP_Add_Slides As String
            Property SP_Add_Chart As String
            Property SP_Add_Chart_App As String
            Property SP_Add_PrivacyProtection As String

            Property SP_BubblesExcel As String
            Property SP_Add_Revisions As String
            Property SP_MarkupRegex As String
            Property SP_ChatWord As String
            Property SP_Chat As String
            Property SP_HelpMe As String
            Property SP_DiscussThis_SortOut As String
            Property SP_DiscussThis_SumUp As String
            Property SP_MailMover As String
            Property SP_InboxBoard As String
            Property SP_SplitPDF As String

            Property SP_ExhibitNumber As String
            Property SP_MarkupReview_Compliance As String
            Property SP_MarkupReview_CrossClause As String
            Property SP_AutoPilot As String
            Property SP_AutoPilot_NoTools As String

            Property SP_Add_ChatWord_Commands As String
            Property SP_Add_Chat_NoCommands As String
            Property SP_ChatExcel As String
            Property SP_Add_ChatExcel_Commands As String
            Property INI_ChatCap As Integer
            Property INI_ISearch As Boolean
            Property INI_ISearch_Approve As Boolean
            Property INI_ISearch_URL As String
            Property INI_ISearch_ResponseURLStart As String
            Property INI_ISearch_ResponseMask1 As String
            Property INI_ISearch_ResponseMask2 As String
            Property INI_ISearch_Name As String
            Property INI_ISearch_Tries As Integer
            Property INI_ISearch_Results As Integer
            Property INI_ISearch_MaxDepth As Integer
            Property INI_ISearch_Timeout As Long
            Property INI_ISearch_SearchTerm_SP As String
            Property INI_ISearch_Apply_SP_Markup As String
            Property INI_ISearch_Apply_SP As String
            Property INI_Lib As Boolean
            Property INI_Lib_File As String
            Property INI_Lib_Timeout As Long
            Property INI_Lib_Find_SP As String
            Property INI_Lib_Apply_SP As String
            Property INI_Lib_Apply_SP_Markup As String
            Property INI_MarkupMethodHelper As Integer
            Property INI_MarkupMethodWord As Integer
            Property INI_MarkupMethodWordOverride As String
            Property INI_MarkupMethodOutlookOverride As String
            Property INI_MarkupAuthor As String
            Property INI_ShortcutsWordExcel As String
            Property INI_PromptLib As Boolean
            Property INI_PromptLibPath As String
            Property INI_PromptLibPathLocal As String
            Property INI_MyStylePath As String
            Property INI_AlternateModelPath As String
            Property INI_SpecialServicePath As String
            Property INI_FindClausePath As String
            Property INI_FindClausePathLocal As String
            Property INI_AgentResourcesPath As String
            Property INI_AgentResourcesPathLocal As String
            Property INI_WebAgentPath As String
            Property INI_WebAgentPathLocal As String
            Property INI_SnapshotLibPath As String
            Property INI_SnapshotLibPathLocal As String

            Property INI_DocCheckPath As String
            Property INI_DocCheckPathLocal As String
            Property INI_SemanticArchiveCatalogPathLocal As System.String
            Property INI_SemanticArchiveCatalogLibraryPath As System.String
            Property INI_SemanticArchiveBackgroundIndexing As System.Boolean
            Property INI_SemanticArchiveBackgroundIndexingWindow As System.String
            Property INI_SemanticArchivePermissionMaintenanceEnabled As System.Boolean
            Property INI_SemanticArchivePermissionMaintenanceWindow As System.String
            Property INI_KnowledgeStorePath As String
            Property INI_KnowledgeStorePathLocal As String
            Property INI_KnowledgeStoreUseLLMIndex As Boolean
            Property INI_KnowledgeStoreOwner As String
            Property INI_KnowledgeStoreBackgroundIndexing As Boolean
            Property INI_KnowledgeStoreBackgroundIndexingWindow As String
            Property INI_FormulaInstruction As String
            Property INI_DocStylePath As String
            Property INI_DocStylePathLocal As String
            Property INI_PromptLibPath_Transcript As String
            Property PromptLibrary() As List(Of String)
            Property PromptTitles() As List(Of String)
            Property MenusAdded As Boolean
            Property INI_Model_Parameter1 As String
            Property INI_Model_Parameter2 As String
            Property INI_Model_Parameter3 As String
            Property INI_Model_Parameter4 As String
            Property SP_FindPrompts As String
            Property SP_MergePrompt As String
            Property SP_MergePrompt2 As String
            Property SP_Add_MergePrompt As String
            Property Ignore As String
            Property Location As String

            Property INI_NoHelperDownload As Boolean
            Property INI_LicenseCounterPath As String
            Property INI_LicenseCounterMethod As String
            Property INI_LicenseCounterIntervall As System.Int32
            Property INI_LicenseCounterAnon As Boolean

            ' Master switch for INI update mechanism
            Property INI_UpdateIni As Boolean
            ' Clients that are permitted to run updates from remote sources
            Property INI_UpdateIniAllowRemote As Boolean
            ' Skip signature verification if True
            Property INI_UpdateIniNoSignature As Boolean
            ' Update source for redink.ini: "path; keylist; base64_public_key"
            Property INI_UpdateSource As String
            ' Override ignore settings with file-specific and segment-specific rules
            Property INI_UpdateIniClients As String
            ' Allow HTTPS sources (vs local/network only)
            Property INI_UpdateIniIgnoreOverride As String
            ' Silent update mode: Controls whether updates are applied without user interaction
            Property INI_UpdateIniSilentMode As Integer
            ' Log silent update actions to a file for audit purposes
            Property INI_UpdateIniSilentLog As Boolean

            ' Clients permitted to use the Configuration Wizard for central INI editing
            Property INI_CentralConfigClients As String

            ' Password to turn on Central Config ability
            Property INI_CentralConfigPW As String

            Property INI_AutoPilot As String
            ' Privacy protection for external search/web queries
            Property INI_EnablePrivacyForSearch As Boolean

            ' Tooling / tool-call settings 
            Property INI_ToolingLogWindow As Boolean
            Property INI_ToolingDryRun As Boolean
            Property INI_ToolingMaximumIterations As Integer
            Property INI_AutoPilotLogDiagnosticsMaxInputChars As System.Int32
            Property INI_TextAnalyzeMaxSourceChars As System.Int32
            Property INI_TextAnalyzeMaxInstructionChars As System.Int32
            Property INI_TextAnalyzeMaxAdditionalContextChars As System.Int32
            Property INI_ToolResponseRecoveryBudgetChars As System.Int32
            Property INI_ToolResponseCompactOnlyAfterEmpty As System.Boolean
            Property INI_ToolResponseKeepRecentFullCount As System.Int32
            Property INI_ToolResultReferenceThresholdChars As System.Int32
            Property INI_ToolResultReferencePreviewChars As System.Int32
            Property INI_SubAgentLargeToolResponseThresholdChars As System.Int32
            Property INI_SubAgentLargeToolResponseExcerptChars As System.Int32
            Property INI_ContextExpandDefaultChars As System.Int32
            Property INI_ContextExpandMaxChars As System.Int32
            Property INI_EvidenceReplayCoreMaxChars As System.Int32
            Property INI_EvidenceReplayMaxExactStringChars As System.Int32
            Property INI_EvidenceReplayPreferredArrayItemProperties As System.Int32
            Property INI_ToolResponsePayloadBudgetChars As Integer
            Property INI_BudgetMediumCompactionThresholdChars As Integer
            Property INI_BudgetAggressiveCompactionThresholdChars As Integer
            Property INI_BudgetCompactionPreviewChars As Integer

            Property INI_APICall_ToolInstructions_2 As String
            Property INI_APICall_ToolInstructions_Template_2 As String
            Property INI_APICall_ToolResponses_2 As String
            Property INI_APICall_ToolResponses_Template_2 As String
            Property INI_APICall_ToolCallPart_Template_2 As String
            Property INI_ToolCallDetectionPattern_2 As String
            Property INI_ToolCallExtractionMap_2 As String

            Property INI_LogoPathLarge As String
            Property INI_LogoPathMedium As String
            Property INI_LogoPath As String
            Property INI_BrandingName As String

            Property INI_HttpStack As String

            ' InkyMemory settings
            Property INI_InkyAutoOutlookDefault As System.Boolean
            Property INI_InkyAutoWordDefault As System.Boolean
            Property INI_InkyMemoryCap As Integer
            Property SP_Add_InkyMemory As String

            ' Document Assembly settings
            Property INI_AssemblePath As String
            Property INI_AssemblePathLocal As String
            Property INI_AssembleExecMaxChars As Integer
            Property INI_AssembleMaxContextSummaryChars As Integer
            Property SP_Assemble_Plan As String
            Property SP_Assemble_Execute As String
            Property SP_Assemble_Summarize As String

            ' Microsoft 365 / Graph integration (used by M365Service in CommonFeatures)
            Property INI_M365ClientId As String
            Property INI_M365TenantId As String
            Property INI_M365Scopes As String


        End Interface

        Public Sub New()
            ' Initialize the PromptTitles and PromptLibrary properties
            PromptTitles = New List(Of String)()
            PromptLibrary = New List(Of String)()
            INI_InkyAutoOutlookDefault = SharedMethods.DEFAULT_INKY_AUTO_OUTLOOK
            INI_InkyAutoWordDefault = SharedMethods.DEFAULT_INKY_AUTO_WORD
            INI_AutoPilotLogDiagnosticsMaxInputChars = SharedMethods.DEFAULT_AUTO_PILOT_LOG_DIAGNOSTICS_MAX_INPUT_CHARS
            INI_TextAnalyzeMaxSourceChars = SharedMethods.DEFAULT_TEXT_ANALYZE_MAX_SOURCE_CHARS
            INI_TextAnalyzeMaxInstructionChars = SharedMethods.DEFAULT_TEXT_ANALYZE_MAX_INSTRUCTION_CHARS
            INI_TextAnalyzeMaxAdditionalContextChars = SharedMethods.DEFAULT_TEXT_ANALYZE_MAX_ADDITIONAL_CONTEXT_CHARS
            INI_ToolResponseRecoveryBudgetChars = SharedMethods.DEFAULT_TOOL_RESPONSE_RECOVERY_BUDGET_CHARS
            INI_ToolResponseCompactOnlyAfterEmpty = SharedMethods.DEFAULT_TOOL_RESPONSE_COMPACT_ONLY_AFTER_EMPTY
            INI_ToolResponseKeepRecentFullCount = SharedMethods.DEFAULT_TOOL_RESPONSE_KEEP_RECENT_FULL_COUNT
            INI_ToolResultReferenceThresholdChars = SharedMethods.DEFAULT_TOOL_RESULT_REFERENCE_THRESHOLD_CHARS
            INI_ToolResultReferencePreviewChars = SharedMethods.DEFAULT_TOOL_RESULT_REFERENCE_PREVIEW_CHARS
            INI_SubAgentLargeToolResponseThresholdChars = SharedMethods.DEFAULT_SUB_AGENT_LARGE_TOOL_RESPONSE_THRESHOLD_CHARS
            INI_SubAgentLargeToolResponseExcerptChars = SharedMethods.DEFAULT_SUB_AGENT_LARGE_TOOL_RESPONSE_EXCERPT_CHARS
            INI_ContextExpandDefaultChars = SharedMethods.DEFAULT_CONTEXT_EXPAND_DEFAULT_CHARS
            INI_ContextExpandMaxChars = SharedMethods.DEFAULT_CONTEXT_EXPAND_MAX_CHARS
            INI_EvidenceReplayCoreMaxChars = SharedMethods.DEFAULT_EVIDENCE_REPLAY_CORE_MAX_CHARS
            INI_EvidenceReplayMaxExactStringChars = SharedMethods.DEFAULT_EVIDENCE_REPLAY_MAX_EXACT_STRING_CHARS
            INI_EvidenceReplayPreferredArrayItemProperties = SharedMethods.DEFAULT_EVIDENCE_REPLAY_PREFERRED_ARRAY_ITEM_PROPERTIES
            INI_SemanticArchiveCatalogPathLocal = SharedMethods.DEFAULT_SEMANTICARCHIVE_CATALOG_PATH_LOCAL
            INI_SemanticArchiveCatalogLibraryPath = SharedMethods.DEFAULT_SEMANTICARCHIVE_CATALOG_LIBRARY_PATH
            INI_SemanticArchiveBackgroundIndexing = SharedMethods.DEFAULT_SEMANTICARCHIVE_BACKGROUND_INDEXING_ENABLED
            INI_SemanticArchiveBackgroundIndexingWindow = SharedMethods.DEFAULT_SEMANTICARCHIVE_BACKGROUND_INDEXING_WINDOW
            INI_SemanticArchivePermissionMaintenanceEnabled = SharedMethods.DEFAULT_SEMANTICARCHIVE_PERMISSION_MAINTENANCE_ENABLED
            INI_SemanticArchivePermissionMaintenanceWindow = SharedMethods.DEFAULT_SEMANTICARCHIVE_PERMISSION_MAINTENANCE_WINDOW
        End Sub

        Public Property INI_APIKey As String Implements ISharedContext.INI_APIKey
        Public Property INI_APIKeyBack As String Implements ISharedContext.INI_APIKeyBack
        Public Property INI_Temperature As String Implements ISharedContext.INI_Temperature
        Public Property INI_Timeout As Long Implements ISharedContext.INI_Timeout
        Public Property INI_MaxOutputToken As Integer Implements ISharedContext.INI_MaxOutputToken
        Public Property INI_Model As String Implements ISharedContext.INI_Model
        Public Property INI_Endpoint As String Implements ISharedContext.INI_Endpoint
        Public Property INI_HeaderA As String Implements ISharedContext.INI_HeaderA
        Public Property INI_HeaderB As String Implements ISharedContext.INI_HeaderB
        Public Property INI_APICall As String Implements ISharedContext.INI_APICall
        Public Property INI_APICall_Object As String Implements ISharedContext.INI_APICall_Object
        Public Property INI_Response As String Implements ISharedContext.INI_Response
        Public Property INI_Anon As String Implements ISharedContext.INI_Anon
        Public Property INI_TokenCount As String Implements ISharedContext.INI_TokenCount
        Public Property INI_DoubleS As Boolean Implements ISharedContext.INI_DoubleS
        Public Property INI_Clean As Boolean Implements ISharedContext.INI_Clean
        Public Property INI_Ignore As Boolean Implements ISharedContext.INI_Ignore
        Public Property INI_Location As String Implements ISharedContext.INI_Location
        Public Property INI_NoDash As Boolean Implements ISharedContext.INI_NoDash
        Public Property INI_MarkdownBubbles As Boolean Implements ISharedContext.INI_MarkdownBubbles
        Public Property INI_PreCorrection As String Implements ISharedContext.INI_PreCorrection
        Public Property INI_PostCorrection As String Implements ISharedContext.INI_PostCorrection
        Public Property INI_APIEncrypted As Boolean Implements ISharedContext.INI_APIEncrypted
        Public Property INI_APIKeyPrefix As String Implements ISharedContext.INI_APIKeyPrefix
        Public Property INI_MarkupMethodOutlook As Integer Implements ISharedContext.INI_MarkupMethodOutlook
        Public Property INI_MarkupDiffCap As Integer Implements ISharedContext.INI_MarkupDiffCap
        Public Property INI_MarkupRegexCap As Integer Implements ISharedContext.INI_MarkupRegexCap
        Public Property INI_OAuth2 As Boolean Implements ISharedContext.INI_OAuth2
        Public Property INI_OAuth2ClientMail As String Implements ISharedContext.INI_OAuth2ClientMail
        Public Property INI_OAuth2Scopes As String Implements ISharedContext.INI_OAuth2Scopes
        Public Property INI_OAuth2Endpoint As String Implements ISharedContext.INI_OAuth2Endpoint
        Public Property INI_OAuth2ATExpiry As Long Implements ISharedContext.INI_OAuth2ATExpiry
        Public Property INI_SecondAPI As Boolean Implements ISharedContext.INI_SecondAPI
        Public Property INI_APIKey_2 As String Implements ISharedContext.INI_APIKey_2
        Public Property INI_APIKeyBack_2 As String Implements ISharedContext.INI_APIKeyBack_2
        Public Property INI_Temperature_2 As String Implements ISharedContext.INI_Temperature_2
        Public Property INI_Timeout_2 As Long Implements ISharedContext.INI_Timeout_2
        Public Property INI_MaxOutputToken_2 As Integer Implements ISharedContext.INI_MaxOutputToken_2
        Public Property INI_Model_2 As String Implements ISharedContext.INI_Model_2
        Public Property INI_Endpoint_2 As String Implements ISharedContext.INI_Endpoint_2
        Public Property INI_HeaderA_2 As String Implements ISharedContext.INI_HeaderA_2
        Public Property INI_HeaderB_2 As String Implements ISharedContext.INI_HeaderB_2
        Public Property INI_APICall_2 As String Implements ISharedContext.INI_APICall_2
        Public Property INI_APICall_Object_2 As String Implements ISharedContext.INI_APICall_Object_2
        Public Property INI_Response_2 As String Implements ISharedContext.INI_Response_2
        Public Property INI_Anon_2 As String Implements ISharedContext.INI_Anon_2
        Public Property INI_TokenCount_2 As String Implements ISharedContext.INI_TokenCount_2
        Public Property INI_APIEncrypted_2 As Boolean Implements ISharedContext.INI_APIEncrypted_2
        Public Property INI_APIKeyPrefix_2 As String Implements ISharedContext.INI_APIKeyPrefix_2
        Public Property INI_OAuth2_2 As Boolean Implements ISharedContext.INI_OAuth2_2
        Public Property INI_OAuth2ClientMail_2 As String Implements ISharedContext.INI_OAuth2ClientMail_2
        Public Property INI_OAuth2Scopes_2 As String Implements ISharedContext.INI_OAuth2Scopes_2
        Public Property INI_OAuth2Endpoint_2 As String Implements ISharedContext.INI_OAuth2Endpoint_2
        Public Property INI_OAuth2ATExpiry_2 As Long Implements ISharedContext.INI_OAuth2ATExpiry_2
        Public Property INI_APIDebug As Boolean Implements ISharedContext.INI_APIDebug
        Public Property INI_Crashlog As Boolean Implements ISharedContext.INI_Crashlog
        Public Property INI_UseHostColorOutlook As Boolean Implements ISharedContext.INI_UseHostColorOutlook
        Public Property INI_AutoPilotAutoStart As Boolean Implements ISharedContext.INI_AutoPilotAutoStart
        Public Property INI_AutoPilotSchedulerLocalChat As Boolean Implements ISharedContext.INI_AutoPilotSchedulerLocalChat
        Public Property INI_MonitorLink As String Implements ISharedContext.INI_MonitorLink
        Public Property INI_AutoPilotQueueMessage As String Implements ISharedContext.INI_AutoPilotQueueMessage
        Public Property INI_UsageRestrictions As String Implements ISharedContext.INI_UsageRestrictions
        Public Property INI_LogPath As String Implements ISharedContext.INI_LogPath
        Public Property INI_PythonAgentPath As String Implements ISharedContext.INI_PythonAgentPath
        Public Property INI_AllowLegacyDocFiles As Boolean Implements ISharedContext.INI_AllowLegacyDocFiles
        Public Property INI_JsRunDisable As Boolean Implements ISharedContext.INI_JsRunDisable
        Public Property INI_BrowserToolsDisable As Boolean Implements ISharedContext.INI_BrowserToolsDisable
        Public Property INI_PlayWrightPath As String Implements ISharedContext.INI_PlayWrightPath
        Public Property INI_PlayWrightUseLocalCache As Boolean Implements ISharedContext.INI_PlayWrightUseLocalCache
        Public Property INI_Language1 As String Implements ISharedContext.INI_Language1
        Public Property INI_Language2 As String Implements ISharedContext.INI_Language2
        Public Property INI_MarkdownConvert As Boolean Implements ISharedContext.INI_MarkdownConvert
        Public Property INI_DefaultPrefix As String Implements ISharedContext.INI_DefaultPrefix
        Public Property INI_KeepFormat1 As Boolean Implements ISharedContext.INI_KeepFormat1
        Public Property INI_KeepFormat2 As Boolean Implements ISharedContext.INI_KeepFormat2
        Public Property INI_KeepFormatCap As Integer Implements ISharedContext.INI_KeepFormatCap
        Public Property INI_KeepParaFormatInline As Boolean Implements ISharedContext.INI_KeepParaFormatInline
        Public Property INI_ReplaceText1 As Boolean Implements ISharedContext.INI_ReplaceText1
        Public Property INI_ReplaceText2 As Boolean Implements ISharedContext.INI_ReplaceText2
        Public Property INI_ReplaceText2Override As String Implements ISharedContext.INI_ReplaceText2Override
        Public Property INI_RestrictedModelAccessCode As String Implements ISharedContext.INI_RestrictedModelAccessCode
        Public Property INI_DoMarkupOutlook As Boolean Implements ISharedContext.INI_DoMarkupOutlook
        Public Property INI_DoMarkupWord As Boolean Implements ISharedContext.INI_DoMarkupWord
        Public Property INI_WordCommentSelectionTracking As System.Boolean Implements ISharedContext.INI_WordCommentSelectionTracking
        Public Property INI_ChunkOCR As Integer Implements ISharedContext.INI_ChunkOCR
        Public Property INI_RoastMe As Boolean Implements ISharedContext.INI_RoastMe
        Public Property INI_SimpleMenuOverride As Boolean Implements ISharedContext.INI_SimpleMenuOverride
        Public Property INI_SimpleMenuDefault As Boolean Implements ISharedContext.INI_SimpleMenuDefault
        Public Property INI_SimpleMenuHide As String Implements ISharedContext.INI_SimpleMenuHide
        Public Property INI_MenuBlock As String Implements ISharedContext.INI_MenuBlock
        Public Property INI_LogRedactionTerms As String Implements ISharedContext.INI_LogRedactionTerms
        Public Property INI_WebServerBlock As Integer Implements ISharedContext.INI_WebServerBlock
        Public Property DecodedAPI As String Implements ISharedContext.DecodedAPI
        Public Property DecodedAPI_2 As String Implements ISharedContext.DecodedAPI_2
        Public Property TokenExpiry As DateTime Implements ISharedContext.TokenExpiry
        Public Property TokenExpiry_2 As DateTime Implements ISharedContext.TokenExpiry_2
        Public Property Codebasis As String Implements ISharedContext.Codebasis

        Public Property GPTSetupError As Boolean Implements ISharedContext.GPTSetupError
        Public Property INIloaded As Boolean Implements ISharedContext.INIloaded
        Public Property RDV As String Implements ISharedContext.RDV
        Public Property InitialConfigFailed As Boolean Implements ISharedContext.InitialConfigFailed
        Public Property INI_ContextMenu As Boolean Implements ISharedContext.INI_ContextMenu
        Public Property INI_NoLocalConfig As Boolean Implements ISharedContext.INI_NoLocalConfig
        Public Property INI_ForceDrawioLocal As Boolean Implements ISharedContext.INI_ForceDrawioLocal
        Public Property INI_UpdateCheckInterval As Integer Implements ISharedContext.INI_UpdateCheckInterval
        Public Property INI_UpdatePath As String Implements ISharedContext.INI_UpdatePath
        Public Property INI_HelpMeInkyPath As String Implements ISharedContext.INI_HelpMeInkyPath
        Public Property INI_DiscussInkyPath As String Implements ISharedContext.INI_DiscussInkyPath
        Public Property INI_DiscussInkyPathLocal As String Implements ISharedContext.INI_DiscussInkyPathLocal
        Public Property INI_ExtractorPath As String Implements ISharedContext.INI_ExtractorPath
        Public Property INI_ExtractorPathLocal As String Implements ISharedContext.INI_ExtractorPathLocal
        Public Property INI_TabularReviewPath As System.String Implements ISharedContext.INI_TabularReviewPath
        Public Property INI_TabularReviewPathLocal As System.String Implements ISharedContext.INI_TabularReviewPathLocal
        Public Property INI_RenameLibPath As String Implements ISharedContext.INI_RenameLibPath
        Public Property INI_RenameLibPathLocal As String Implements ISharedContext.INI_RenameLibPathLocal
        Public Property INI_DataCollectorPath As String Implements ISharedContext.INI_DataCollectorPath
        Public Property INI_MailMoverPath As String Implements ISharedContext.INI_MailMoverPath
        Public Property INI_MailMoverPathLocal As String Implements ISharedContext.INI_MailMoverPathLocal
        Public Property INI_RedactionInstructionsPath As String Implements ISharedContext.INI_RedactionInstructionsPath
        Public Property INI_RedactionInstructionsPathLocal As String Implements ISharedContext.INI_RedactionInstructionsPathLocal
        Public Property INI_SpeechModelPath As String Implements ISharedContext.INI_SpeechModelPath
        Public Property INI_LocalModelPath As String Implements ISharedContext.INI_LocalModelPath
        Public Property INI_DictionaryPath As String Implements ISharedContext.INI_DictionaryPath
        Public Property INI_DictionaryPathLocal As String Implements ISharedContext.INI_DictionaryPathLocal
        Public Property INI_DictionarySegmentPrompt As Boolean Implements ISharedContext.INI_DictionarySegmentPrompt
        Public Property INI_TTSEndpoint As String Implements ISharedContext.INI_TTSEndpoint

        Public Property INI_STT_Google As String Implements ISharedContext.INI_STT_Google
        Public Property INI_STT_OpenAI As String Implements ISharedContext.INI_STT_OpenAI
        Public Property INI_STT_Azure As String Implements ISharedContext.INI_STT_Azure
        Public Property INI_STT_Google_ProjectID As String Implements ISharedContext.INI_STT_Google_ProjectID
        Public Property INI_STT_Azure_SpeechKey As String Implements ISharedContext.INI_STT_Azure_SpeechKey


        Public Property SP_Translate As String Implements ISharedContext.SP_Translate
        Public Property SP_Translate_Multi As String Implements ISharedContext.SP_Translate_Multi
        Public Property SP_Translate_Multi_Source As String Implements ISharedContext.SP_Translate_Multi_Source
        Public Property SP_Translate_Document As String Implements ISharedContext.SP_Translate_Document
        Public Property SP_Translate_Style_Close As String Implements ISharedContext.SP_Translate_Style_Close
        Public Property SP_Translate_Style_Natural As String Implements ISharedContext.SP_Translate_Style_Natural
        Public Property SP_Translate_Style_Adapt As String Implements ISharedContext.SP_Translate_Style_Adapt
        Public Property SP_Translate_Length_Flexible As String Implements ISharedContext.SP_Translate_Length_Flexible
        Public Property SP_Translate_Length_Similar As String Implements ISharedContext.SP_Translate_Length_Similar
        Public Property SP_Translate_Length_Fit As String Implements ISharedContext.SP_Translate_Length_Fit
        Public Property SP_Translate_Pdf_Line As String Implements ISharedContext.SP_Translate_Pdf_Line
        Public Property SP_Translate_Pdf_Group As String Implements ISharedContext.SP_Translate_Pdf_Group
        Public Property SP_Translate_Pdf_Retry As String Implements ISharedContext.SP_Translate_Pdf_Retry
        Public Property SP_Translate_Office_Retry As String Implements ISharedContext.SP_Translate_Office_Retry
        Public Property SP_Correct As String Implements ISharedContext.SP_Correct
        Public Property SP_Correct_Document As String Implements ISharedContext.SP_Correct_Document
        Public Property SP_Improve As String Implements ISharedContext.SP_Improve
        Public Property SP_Explain As String Implements ISharedContext.SP_Explain
        Public Property SP_FindClause As String Implements ISharedContext.SP_FindClause
        Public Property SP_FindClause_Clean As String Implements ISharedContext.SP_FindClause_Clean
        Public Property SP_ApplyDocStyle As String Implements ISharedContext.SP_ApplyDocStyle
        Public Property SP_ApplyDocStyle_NumberingHint As String Implements ISharedContext.SP_ApplyDocStyle_NumberingHint
        Public Property SP_DocCheck_Clause As String Implements ISharedContext.SP_DocCheck_Clause
        Public Property SP_DocCheck_MultiClause As String Implements ISharedContext.SP_DocCheck_MultiClause
        Public Property SP_DocCheck_MultiClauseSum As String Implements ISharedContext.SP_DocCheck_MultiClauseSum
        Public Property SP_DocCheck_MultiClauseSum_Bubbles As String Implements ISharedContext.SP_DocCheck_MultiClauseSum_Bubbles
        Public Property SP_SuggestTitles As String Implements ISharedContext.SP_SuggestTitles
        Public Property SP_Friendly As String Implements ISharedContext.SP_Friendly
        Public Property SP_Convincing As String Implements ISharedContext.SP_Convincing
        Public Property SP_NoFillers As String Implements ISharedContext.SP_NoFillers
        Public Property SP_Podcast As String Implements ISharedContext.SP_Podcast
        Public Property SP_Compact As String Implements ISharedContext.SP_Compact
        Public Property SP_MyStyle_Word As String Implements ISharedContext.SP_MyStyle_Word
        Public Property SP_MyStyle_Outlook As String Implements ISharedContext.SP_MyStyle_Outlook
        Public Property SP_MyStyle_Apply As String Implements ISharedContext.SP_MyStyle_Apply

        Public Property SP_Shorten As String Implements ISharedContext.SP_Shorten

        Public Property SP_Filibuster As String Implements ISharedContext.SP_Filibuster
        Public Property SP_ArgueAgainst As String Implements ISharedContext.SP_ArgueAgainst
        Public Property SP_InsertClipboard As String Implements ISharedContext.SP_InsertClipboard
        Public Property SP_Summarize As String Implements ISharedContext.SP_Summarize
        Public Property SP_Markup As String Implements ISharedContext.SP_Markup
        Public Property SP_JustifyMarkup As String Implements ISharedContext.SP_JustifyMarkup
        Public Property SP_MailReply As String Implements ISharedContext.SP_MailReply
        Public Property SP_MailSumup As String Implements ISharedContext.SP_MailSumup
        Public Property SP_MailSumup2 As String Implements ISharedContext.SP_MailSumup2
        Public Property SP_AIMailSearch1 As String Implements ISharedContext.SP_AIMailSearch1
        Public Property SP_AIMailSearch2 As String Implements ISharedContext.SP_AIMailSearch2
        Public Property SP_AIMailSearch3 As String Implements ISharedContext.SP_AIMailSearch3
        Public Property SP_FreestyleText As String Implements ISharedContext.SP_FreestyleText
        Public Property SP_FreestyleNoText As String Implements ISharedContext.SP_FreestyleNoText
        Public Property SP_Freestyle_Document As String Implements ISharedContext.SP_Freestyle_Document
        Public Property SP_SwitchParty As String Implements ISharedContext.SP_SwitchParty
        Public Property SP_Anonymize As String Implements ISharedContext.SP_Anonymize
        Public Property SP_SwitchParty_Document As String Implements ISharedContext.SP_SwitchParty_Document
        Public Property SP_Anonymize_Document As String Implements ISharedContext.SP_Anonymize_Document
        Public Property SP_Extract As String Implements ISharedContext.SP_Extract
        Public Property SP_ExtractBuilder As String Implements ISharedContext.SP_ExtractBuilder
        Public Property SP_ExtractSchema As String Implements ISharedContext.SP_ExtractSchema

        Public Property SP_MergeDateRows As String Implements ISharedContext.SP_MergeDateRows
        Public Property SP_Rename As String Implements ISharedContext.SP_Rename
        Public Property SP_Regex As String Implements ISharedContext.SP_Regex
        Public Property SP_RemoveClutter As String Implements ISharedContext.SP_RemoveClutter
        Public Property SP_Redact As String Implements ISharedContext.SP_Redact
        Public Property SP_CheckforII As String Implements ISharedContext.SP_CheckforII
        Public Property SP_CheckforPhishing As String Implements ISharedContext.SP_CheckforPhishing
        Public Property SP_ContextSearch As String Implements ISharedContext.SP_ContextSearch
        Public Property SP_ContextSearchMulti As String Implements ISharedContext.SP_ContextSearchMulti
        Public Property SP_RangeOfCells As String Implements ISharedContext.SP_RangeOfCells
        Public Property SP_ParseFile As String Implements ISharedContext.SP_ParseFile
        Public Property SP_Ignore As String Implements ISharedContext.SP_Ignore
        Public Property SP_WriteNeatly As String Implements ISharedContext.SP_WriteNeatly
        Public Property SP_Add_Tooling As String Implements ISharedContext.SP_Add_Tooling
        Public Property SP_Add_Markers As String Implements ISharedContext.SP_Add_Markers
        Public Property SP_Add_KeepFormulasIntact As String Implements ISharedContext.SP_Add_KeepFormulasIntact
        Public Property SP_Add_KeepHTMLIntact As String Implements ISharedContext.SP_Add_KeepHTMLIntact
        Public Property SP_Add_KeepInlineIntact As String Implements ISharedContext.SP_Add_KeepInlineIntact
        Public Property SP_Add_NoMarkdown As String Implements ISharedContext.SP_Add_NoMarkdown
        Public Property SP_Add_Bubbles As String Implements ISharedContext.SP_Add_Bubbles
        Public Property SP_Add_BubblesExtract As String Implements ISharedContext.SP_Add_BubblesExtract
        Public Property SP_Add_BubblesReply As String Implements ISharedContext.SP_Add_BubblesReply
        Public Property SP_Add_Bubbles_Format As String Implements ISharedContext.SP_Add_Bubbles_Format
        Public Property SP_Add_Batch As String Implements ISharedContext.SP_Add_Batch
        Public Property SP_Add_Slides As String Implements ISharedContext.SP_Add_Slides
        Public Property SP_Add_Chart As String Implements ISharedContext.SP_Add_Chart
        Public Property SP_Add_Chart_App As String Implements ISharedContext.SP_Add_Chart_App
        Public Property SP_Add_PrivacyProtection As String Implements ISharedContext.SP_Add_PrivacyProtection
        Public Property SP_BubblesExcel As String Implements ISharedContext.SP_BubblesExcel
        Public Property SP_Add_Revisions As String Implements ISharedContext.SP_Add_Revisions
        Public Property SP_MarkupRegex As String Implements ISharedContext.SP_MarkupRegex
        Public Property SP_ChatWord As String Implements ISharedContext.SP_ChatWord

        Public Property SP_Chat As String Implements ISharedContext.SP_Chat
        Public Property SP_HelpMe As String Implements ISharedContext.SP_HelpMe
        Public Property SP_DiscussThis_SortOut As String Implements ISharedContext.SP_DiscussThis_SortOut
        Public Property SP_DiscussThis_SumUp As String Implements ISharedContext.SP_DiscussThis_SumUp
        Public Property SP_MailMover As String Implements ISharedContext.SP_MailMover
        Public Property SP_InboxBoard As String Implements ISharedContext.SP_InboxBoard
        Public Property SP_SplitPDF As String Implements ISharedContext.SP_SplitPDF
        Public Property SP_ExhibitNumber As String Implements ISharedContext.SP_ExhibitNumber
        Public Property SP_MarkupReview_Compliance As String Implements ISharedContext.SP_MarkupReview_Compliance
        Public Property SP_MarkupReview_CrossClause As String Implements ISharedContext.SP_MarkupReview_CrossClause
        Public Property SP_AutoPilot As String Implements ISharedContext.SP_AutoPilot
        Public Property SP_AutoPilot_NoTools As String Implements ISharedContext.SP_AutoPilot_NoTools
        Public Property SP_Add_ChatWord_Commands As String Implements ISharedContext.SP_Add_ChatWord_Commands
        Public Property SP_Add_Chat_NoCommands As String Implements ISharedContext.SP_Add_Chat_NoCommands
        Public Property SP_ChatExcel As String Implements ISharedContext.SP_ChatExcel
        Public Property SP_Add_ChatExcel_Commands As String Implements ISharedContext.SP_Add_ChatExcel_Commands
        Public Property INI_ChatCap As Integer Implements ISharedContext.INI_ChatCap
        Public Property INI_ISearch As Boolean Implements ISharedContext.INI_ISearch
        Public Property INI_ISearch_Approve As Boolean Implements ISharedContext.INI_ISearch_Approve
        Public Property INI_ISearch_URL As String Implements ISharedContext.INI_ISearch_URL
        Public Property INI_ISearch_ResponseURLStart As String Implements ISharedContext.INI_ISearch_ResponseURLStart
        Public Property INI_ISearch_ResponseMask1 As String Implements ISharedContext.INI_ISearch_ResponseMask1
        Public Property INI_ISearch_ResponseMask2 As String Implements ISharedContext.INI_ISearch_ResponseMask2
        Public Property INI_ISearch_Name As String Implements ISharedContext.INI_ISearch_Name
        Public Property INI_ISearch_Tries As Integer Implements ISharedContext.INI_ISearch_Tries
        Public Property INI_ISearch_Results As Integer Implements ISharedContext.INI_ISearch_Results
        Public Property INI_ISearch_MaxDepth As Integer Implements ISharedContext.INI_ISearch_MaxDepth
        Public Property INI_ISearch_Timeout As Long Implements ISharedContext.INI_ISearch_Timeout
        Public Property INI_ISearch_SearchTerm_SP As String Implements ISharedContext.INI_ISearch_SearchTerm_SP
        Public Property INI_ISearch_Apply_SP As String Implements ISharedContext.INI_ISearch_Apply_SP
        Public Property INI_ISearch_Apply_SP_Markup As String Implements ISharedContext.INI_ISearch_Apply_SP_Markup
        Public Property INI_Lib As Boolean Implements ISharedContext.INI_Lib
        Public Property INI_Lib_File As String Implements ISharedContext.INI_Lib_File
        Public Property INI_Lib_Timeout As Long Implements ISharedContext.INI_Lib_Timeout
        Public Property INI_Lib_Find_SP As String Implements ISharedContext.INI_Lib_Find_SP
        Public Property INI_Lib_Apply_SP_Markup As String Implements ISharedContext.INI_Lib_Apply_SP_Markup
        Public Property INI_Lib_Apply_SP As String Implements ISharedContext.INI_Lib_Apply_SP
        Public Property INI_MarkupMethodHelper As Integer Implements ISharedContext.INI_MarkupMethodHelper
        Public Property INI_MarkupMethodWord As Integer Implements ISharedContext.INI_MarkupMethodWord
        Public Property INI_MarkupMethodWordOverride As String Implements ISharedContext.INI_MarkupMethodWordOverride
        Public Property INI_MarkupMethodOutlookOverride As String Implements ISharedContext.INI_MarkupMethodOutlookOverride
        Public Property INI_MarkupAuthor As String Implements ISharedContext.INI_MarkupAuthor
        Public Property INI_ShortcutsWordExcel As String Implements ISharedContext.INI_ShortcutsWordExcel
        Public Property INI_PromptLib As Boolean Implements ISharedContext.INI_PromptLib
        Public Property INI_PromptLibPath As String Implements ISharedContext.INI_PromptLibPath
        Public Property INI_PromptLibPathLocal As String Implements ISharedContext.INI_PromptLibPathLocal
        Public Property INI_MyStylePath As String Implements ISharedContext.INI_MyStylePath
        Public Property INI_AlternateModelPath As String Implements ISharedContext.INI_AlternateModelPath
        Public Property INI_SpecialServicePath As String Implements ISharedContext.INI_SpecialServicePath
        Public Property INI_FindClausePath As String Implements ISharedContext.INI_FindClausePath
        Public Property INI_FindClausePathLocal As String Implements ISharedContext.INI_FindClausePathLocal
        Public Property INI_AgentResourcesPath As String Implements ISharedContext.INI_AgentResourcesPath
        Public Property INI_AgentResourcesPathLocal As String Implements ISharedContext.INI_AgentResourcesPathLocal
        Public Property INI_WebAgentPath As String Implements ISharedContext.INI_WebAgentPath
        Public Property INI_WebAgentPathLocal As String Implements ISharedContext.INI_WebAgentPathLocal
        Public Property INI_SnapshotLibPath As String Implements ISharedContext.INI_SnapshotLibPath
        Public Property INI_SnapshotLibPathLocal As String Implements ISharedContext.INI_SnapshotLibPathLocal

        Public Property INI_DocCheckPath As String Implements ISharedContext.INI_DocCheckPath
        Public Property INI_DocCheckPathLocal As String Implements ISharedContext.INI_DocCheckPathLocal
        Public Property INI_SemanticArchiveCatalogPathLocal As System.String Implements ISharedContext.INI_SemanticArchiveCatalogPathLocal
        Public Property INI_SemanticArchiveCatalogLibraryPath As System.String Implements ISharedContext.INI_SemanticArchiveCatalogLibraryPath
        Public Property INI_SemanticArchiveBackgroundIndexing As System.Boolean Implements ISharedContext.INI_SemanticArchiveBackgroundIndexing
        Public Property INI_SemanticArchiveBackgroundIndexingWindow As System.String Implements ISharedContext.INI_SemanticArchiveBackgroundIndexingWindow
        Public Property INI_SemanticArchivePermissionMaintenanceEnabled As System.Boolean Implements ISharedContext.INI_SemanticArchivePermissionMaintenanceEnabled
        Public Property INI_SemanticArchivePermissionMaintenanceWindow As System.String Implements ISharedContext.INI_SemanticArchivePermissionMaintenanceWindow
        Public Property INI_KnowledgeStorePath As String Implements ISharedContext.INI_KnowledgeStorePath
        Public Property INI_KnowledgeStorePathLocal As String Implements ISharedContext.INI_KnowledgeStorePathLocal
        Public Property INI_KnowledgeStoreUseLLMIndex As Boolean Implements ISharedContext.INI_KnowledgeStoreUseLLMIndex
        Public Property INI_KnowledgeStoreOwner As String Implements ISharedContext.INI_KnowledgeStoreOwner

        Public Property INI_KnowledgeStoreBackgroundIndexing As Boolean Implements ISharedContext.INI_KnowledgeStoreBackgroundIndexing
        Public Property INI_KnowledgeStoreBackgroundIndexingWindow As String Implements ISharedContext.INI_KnowledgeStoreBackgroundIndexingWindow
        Public Property INI_FormulaInstruction As String Implements ISharedContext.INI_FormulaInstruction
        Public Property INI_DocStylePath As String Implements ISharedContext.INI_DocStylePath
        Public Property INI_DocStylePathLocal As String Implements ISharedContext.INI_DocStylePathLocal
        Public Property INI_PromptLibPath_Transcript As String Implements ISharedContext.INI_PromptLibPath_Transcript
        Public Property PromptLibrary() As List(Of String) Implements ISharedContext.PromptLibrary
        Public Property PromptTitles() As List(Of String) Implements ISharedContext.PromptTitles
        Public Property MenusAdded As Boolean Implements ISharedContext.MenusAdded
        Public Property INI_Model_Parameter1 As String Implements ISharedContext.INI_Model_Parameter1
        Public Property INI_Model_Parameter2 As String Implements ISharedContext.INI_Model_Parameter2
        Public Property INI_Model_Parameter3 As String Implements ISharedContext.INI_Model_Parameter3
        Public Property INI_Model_Parameter4 As String Implements ISharedContext.INI_Model_Parameter4

        Public Property SP_FindPrompts As String Implements ISharedContext.SP_FindPrompts
        Public Property SP_MergePrompt As String Implements ISharedContext.SP_MergePrompt
        Public Property SP_MergePrompt2 As String Implements ISharedContext.SP_MergePrompt2
        Public Property SP_Add_MergePrompt As String Implements ISharedContext.SP_Add_MergePrompt

        Public Property INI_NoHelperDownload As Boolean Implements ISharedContext.INI_NoHelperDownload
        Public Property INI_LicenseCounterPath As String Implements ISharedContext.INI_LicenseCounterPath
        Public Property INI_LicenseCounterMethod As String Implements ISharedContext.INI_LicenseCounterMethod
        Private _iniLicenseCounterIntervall As System.Int32 = SharedMethods.DEFAULT_LICENSECOUNTERINTERVALL
        Public Property INI_LicenseCounterIntervall As System.Int32 Implements ISharedContext.INI_LicenseCounterIntervall
            Get
                Return _iniLicenseCounterIntervall
            End Get
            Set(value As System.Int32)
                _iniLicenseCounterIntervall = SharedMethods.ParseLicenseCounterIntervall(value.ToString(System.Globalization.CultureInfo.InvariantCulture))
            End Set
        End Property
        Public Property INI_LicenseCounterAnon As Boolean Implements ISharedContext.INI_LicenseCounterAnon
        Public Property INI_UpdateIni As Boolean Implements ISharedContext.INI_UpdateIni
        Public Property INI_UpdateIniClients As String Implements ISharedContext.INI_UpdateIniClients
        Public Property INI_UpdateIniAllowRemote As Boolean Implements ISharedContext.INI_UpdateIniAllowRemote
        Public Property INI_UpdateIniNoSignature As Boolean Implements ISharedContext.INI_UpdateIniNoSignature
        Public Property INI_UpdateSource As String Implements ISharedContext.INI_UpdateSource
        Public Property INI_UpdateIniIgnoreOverride As String Implements ISharedContext.INI_UpdateIniIgnoreOverride
        Public Property INI_UpdateIniSilentMode As Integer Implements ISharedContext.INI_UpdateIniSilentMode
        Public Property INI_UpdateIniSilentLog As Boolean Implements ISharedContext.INI_UpdateIniSilentLog

        Public Property INI_CentralConfigClients As String Implements ISharedContext.INI_CentralConfigClients
        Public Property INI_CentralConfigPW As String Implements ISharedContext.INI_CentralConfigPW
        Public Property Ignore As String Implements ISharedContext.Ignore
        Public Property Location As String Implements ISharedContext.Location

        Public Property INI_AutoPilot As String Implements ISharedContext.INI_AutoPilot

        Public Property INI_EnablePrivacyForSearch As Boolean Implements ISharedContext.INI_EnablePrivacyForSearch

        ' Tooling / tool-call settings 
        Public Property INI_ToolingLogWindow As Boolean Implements ISharedContext.INI_ToolingLogWindow
        Public Property INI_ToolingDryRun As Boolean Implements ISharedContext.INI_ToolingDryRun
        Public Property INI_ToolingMaximumIterations As Integer Implements ISharedContext.INI_ToolingMaximumIterations
        Public Property INI_AutoPilotLogDiagnosticsMaxInputChars As System.Int32 Implements ISharedContext.INI_AutoPilotLogDiagnosticsMaxInputChars
        Public Property INI_TextAnalyzeMaxSourceChars As System.Int32 Implements ISharedContext.INI_TextAnalyzeMaxSourceChars
        Public Property INI_TextAnalyzeMaxInstructionChars As System.Int32 Implements ISharedContext.INI_TextAnalyzeMaxInstructionChars
        Public Property INI_TextAnalyzeMaxAdditionalContextChars As System.Int32 Implements ISharedContext.INI_TextAnalyzeMaxAdditionalContextChars
        Public Property INI_ToolResponseRecoveryBudgetChars As System.Int32 Implements ISharedContext.INI_ToolResponseRecoveryBudgetChars
        Public Property INI_ToolResponseCompactOnlyAfterEmpty As System.Boolean Implements ISharedContext.INI_ToolResponseCompactOnlyAfterEmpty
        Public Property INI_ToolResponseKeepRecentFullCount As System.Int32 Implements ISharedContext.INI_ToolResponseKeepRecentFullCount
        Public Property INI_ToolResultReferenceThresholdChars As System.Int32 Implements ISharedContext.INI_ToolResultReferenceThresholdChars
        Public Property INI_ToolResultReferencePreviewChars As System.Int32 Implements ISharedContext.INI_ToolResultReferencePreviewChars
        Public Property INI_SubAgentLargeToolResponseThresholdChars As System.Int32 Implements ISharedContext.INI_SubAgentLargeToolResponseThresholdChars
        Public Property INI_SubAgentLargeToolResponseExcerptChars As System.Int32 Implements ISharedContext.INI_SubAgentLargeToolResponseExcerptChars
        Public Property INI_ContextExpandDefaultChars As System.Int32 Implements ISharedContext.INI_ContextExpandDefaultChars
        Public Property INI_ContextExpandMaxChars As System.Int32 Implements ISharedContext.INI_ContextExpandMaxChars
        Public Property INI_EvidenceReplayCoreMaxChars As System.Int32 Implements ISharedContext.INI_EvidenceReplayCoreMaxChars
        Public Property INI_EvidenceReplayMaxExactStringChars As System.Int32 Implements ISharedContext.INI_EvidenceReplayMaxExactStringChars
        Public Property INI_EvidenceReplayPreferredArrayItemProperties As System.Int32 Implements ISharedContext.INI_EvidenceReplayPreferredArrayItemProperties
        Public Property INI_ToolResponsePayloadBudgetChars As Integer Implements ISharedContext.INI_ToolResponsePayloadBudgetChars
        Public Property INI_BudgetMediumCompactionThresholdChars As Integer Implements ISharedContext.INI_BudgetMediumCompactionThresholdChars
        Public Property INI_BudgetAggressiveCompactionThresholdChars As Integer Implements ISharedContext.INI_BudgetAggressiveCompactionThresholdChars
        Public Property INI_BudgetCompactionPreviewChars As Integer Implements ISharedContext.INI_BudgetCompactionPreviewChars
        Public Property INI_APICall_ToolInstructions_2 As String Implements ISharedContext.INI_APICall_ToolInstructions_2
        Public Property INI_APICall_ToolInstructions_Template_2 As String Implements ISharedContext.INI_APICall_ToolInstructions_Template_2
        Public Property INI_APICall_ToolResponses_2 As String Implements ISharedContext.INI_APICall_ToolResponses_2
        Public Property INI_APICall_ToolResponses_Template_2 As String Implements ISharedContext.INI_APICall_ToolResponses_Template_2
        Public Property INI_APICall_ToolCallPart_Template_2 As String Implements ISharedContext.INI_APICall_ToolCallPart_Template_2
        Public Property INI_ToolCallDetectionPattern_2 As String Implements ISharedContext.INI_ToolCallDetectionPattern_2
        Public Property INI_ToolCallExtractionMap_2 As String Implements ISharedContext.INI_ToolCallExtractionMap_2

        Public Property INI_LogoPathLarge As String Implements ISharedContext.INI_LogoPathLarge
        Public Property INI_LogoPathMedium As String Implements ISharedContext.INI_LogoPathMedium
        Public Property INI_LogoPath As String Implements ISharedContext.INI_LogoPath
        Public Property INI_BrandingName As String Implements ISharedContext.INI_BrandingName

        Public Property INI_HttpStack As String Implements ISharedContext.INI_HttpStack

        Public Property INI_InkyAutoOutlookDefault As System.Boolean Implements ISharedContext.INI_InkyAutoOutlookDefault
        Public Property INI_InkyAutoWordDefault As System.Boolean Implements ISharedContext.INI_InkyAutoWordDefault
        Public Property INI_InkyMemoryCap As Integer Implements ISharedContext.INI_InkyMemoryCap
        Public Property SP_Add_InkyMemory As String Implements ISharedContext.SP_Add_InkyMemory

        ' Document Assembly settings
        Public Property INI_AssemblePath As String Implements ISharedContext.INI_AssemblePath
        Public Property INI_AssemblePathLocal As String Implements ISharedContext.INI_AssemblePathLocal
        Public Property INI_AssembleExecMaxChars As Integer Implements ISharedContext.INI_AssembleExecMaxChars
        Public Property INI_AssembleMaxContextSummaryChars As Integer Implements ISharedContext.INI_AssembleMaxContextSummaryChars
        Public Property SP_Assemble_Plan As String Implements ISharedContext.SP_Assemble_Plan
        Public Property SP_Assemble_Execute As String Implements ISharedContext.SP_Assemble_Execute
        Public Property SP_Assemble_Summarize As String Implements ISharedContext.SP_Assemble_Summarize

        Public Property INI_M365ClientId As String Implements ISharedContext.INI_M365ClientId
        Public Property INI_M365TenantId As String Implements ISharedContext.INI_M365TenantId
        Public Property INI_M365Scopes As String Implements ISharedContext.INI_M365Scopes

    End Class
End Namespace
