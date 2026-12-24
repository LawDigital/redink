' Part of "Red Ink for Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: ThisAddIn.AutoPilot.Config.vb
' Purpose: Configuration data class and startup dialog for Inky AutoPilot.
'          Allows the user to select model, define filter rules, set restrictions,
'          choose tools, and confirm settings before starting an AutoPilot session.
'
' Architecture:
'  - Dialog flow collects model selection, mailbox, filters, subject trigger,
'    whitelist, rate limits, and tool selection (when supported).
'  - Additional session options:
'      * EnableWebGrounding — tells the model about its native web-search capability.
'      * EnableScheduler — activates the AutoPilot Task Scheduler for recurring tasks.
'      * EnableVoicemailProcessing — transcribes and processes incoming voicemails
'        (requires VoicemailSenderAddress and VoicemailCallerIdMapPath).
'      * ReprocessLookbackHours — re-proposes already-processed mails in catch-up.
'      * IsUnattended controls background UI and catch-up only.
'  - Settings are persisted to My.Settings and loaded as defaults for subsequent runs.
'  - Filter rule parsing is shared between the dialog and settings loader.
'  - The modeless countdown requests a text-only summary with the standard title icon.
' =============================================================================


Option Explicit On
Option Strict Off

Imports System.Diagnostics
Imports System.Text.RegularExpressions
Imports System.Windows.Forms
Imports SharedLibrary.SharedLibrary
Imports SharedLibrary.SharedLibrary.SharedMethods

Partial Public Class ThisAddIn

    ''' <summary>
    ''' Configuration for an AutoPilot session.
    ''' </summary>
    Public Class AutoPilotConfig
        ''' <summary>Filter rules (domain/sender/folder wildcards).</summary>
        Public Property FilterRules As New List(Of AutoPilotFilterRule)()

        ''' <summary>Whitelisted sender patterns (auto-send without approval).</summary>
        Public Property WhitelistedSenders As New List(Of String)()

        ''' <summary>Subject trigger word (if set, only mails containing this word are processed).</summary>
        Public Property SubjectTriggerWord As String = Nothing

        ''' <summary>Whether to require approval for non-whitelisted senders.</summary>
        Public Property RequireApprovalForNonWhitelisted As Boolean = True

        ''' <summary>Per-sender cooldown in seconds.</summary>
        Public Property CooldownSeconds As Integer = AP_DefaultCooldownSeconds

        ''' <summary>Maximum replies per session.</summary>
        Public Property MaxRepliesPerSession As Integer = AP_DefaultMaxRepliesPerSession

        ''' <summary>Maximum attachment size in bytes.</summary>
        Public Property MaxAttachmentBytes As Long = AP_DefaultMaxAttachmentBytes

        ''' <summary>Whether to use the second API (alternate model applied).</summary>
        Public Property UseSecondApi As Boolean = False

        ''' <summary>
        ''' The ModelDescription key of the selected alternate model (INI section name + note).
        ''' Empty/Nothing means the primary or default secondary model is used.
        ''' </summary>
        Public Property SelectedModelKey As String = ""

        ''' <summary>User-selected external tools (from specialservices/INI).</summary>
        Public Property SelectedExternalTools As List(Of ModelConfig) = Nothing

        ''' <summary>SMTP address of the mailbox to monitor (empty = default/all).</summary>
        Public Property MonitoredMailbox As String = ""

        ''' <summary>Custom footer text appended to every AutoPilot reply.</summary>
        Public Property FooterText As String = ""

        ''' <summary>
        ''' Host-generated evidence footer mode: "external" includes only positively
        ''' classified external evidence sources; "off" suppresses the block entirely.
        ''' </summary>
        Public Property SourcesFooterMode As String = "external"

        ''' <summary>
        ''' When True, the session was auto-started (timer expired) without explicit user interaction.
        ''' The timer skips the catch-up preview. Both start paths enforce the same approval policy.
        ''' </summary>
        Public Property IsUnattended As Boolean = False

        ''' <summary>
        ''' Number of hours to look back and re-propose already-processed mails for reprocessing.
        ''' 0 = disabled (only unprocessed mails are proposed in catch-up).
        ''' When > 0, mails within this window that match filters are shown in the catch-up dialog
        ''' even if they were already processed, allowing the operator to select them for reprocessing.
        ''' </summary>
        Public Property ReprocessLookbackHours As Integer = 0

        ''' <summary>
        ''' Number of hours after which answered incoming mails and all AutoPilot replies
        ''' in the same cleanup group are automatically deleted. 0 = disabled.
        ''' Deletion also covers items already moved to Deleted Items.
        ''' </summary>
        Public Property AutoDeleteAfterHours As Integer = 0

        ''' <summary>
        ''' When True, the system prompt tells the model it has built-in web search / grounding capability.
        ''' Only meaningful when the model natively supports web search (e.g. Gemini with grounding).
        ''' </summary>
        Public Property EnableWebGrounding As Boolean = False

        ''' <summary>
        ''' When True, incoming voicemails (audio attachments from the registered voicemail sender)
        ''' are transcribed and processed as instructions. Requires binary input support.
        ''' </summary>
        Public Property EnableVoicemailProcessing As Boolean = False

        Public Property EnableScanProcessing As System.Boolean = False

        ''' <summary>
        ''' SMTP address of the voicemail system (e.g. noreply@combox.swisscom.ch).
        ''' Only mails from this sender with audio attachments are treated as voicemails.
        ''' </summary>
        Public Property VoicemailSenderAddress As String = ""

        ''' <summary>
        ''' Path to a CSV file mapping caller IDs (phone numbers) to e-mail addresses.
        ''' Format: phone,email[,displayname]  (displayname is optional)
        ''' </summary>
        Public Property VoicemailCallerIdMapPath As String = ""

        ''' <summary>
        ''' When True, the AutoPilot Scheduler is enabled — tasks can be created, managed,
        ''' and executed automatically on schedule with results delivered by e-mail.
        ''' </summary>
        Public Property EnableScheduler As Boolean = False

        ''' <summary>
        ''' When True, per-user InkyMemory is enabled — the model learns from each user
        ''' and personalises responses. Users can opt in/out individually.
        ''' </summary>
        Public Property EnableUserMemory As Boolean = False

        ''' <summary>
        ''' When True, per-user home directory file storage is enabled — users can
        ''' store, retrieve, and manage persistent files for use in future requests.
        ''' </summary>
        Public Property EnableUserFiles As Boolean = False

        ''' <summary>
        ''' When True, privacy protections are enforced for web grounding and internet search tools.
        ''' The model is instructed not to include personal data, confidential information, or
        ''' non-public details in search queries sent to external services.
        ''' When False (default), no such restrictions are applied — the model may use any
        ''' information in search queries at the admin's discretion.
        ''' </summary>
        Public Property EnablePrivacyProtection As Boolean = False
        Public Property RequireAuthenticatedMail As System.Boolean = False
        Public Property LogMailAuthentication As System.Boolean = False
        Public Property MailAuthVerifier As System.String = "Exchange"
        Public Property MailAuthMailbox As System.String = ""

        ''' <summary>
        ''' Full path to the optional per-sender policy file. When set, the file hard-limits
        ''' (in code, not via the LLM) which tools/skills/agents/sources individual senders may use
        ''' and may additionally block access to internal designs and/or active design sets.
        ''' Empty = no per-sender policy (all senders may use every selected tool/resource).
        ''' </summary>
        Public Property SenderToolPolicyPath As String = ""

        ''' <summary>
        ''' Number of days that a sender's incoming attachments are retained so that
        ''' follow-up mails from the SAME sender in the SAME conversation can continue
        ''' the discussion with the earlier files still available. 0 = disabled.
        ''' Retention is applied only for whitelisted senders (AutoPilot session only).
        ''' </summary>
        Public Property ThreadRetentionDays As Integer = 0

        ''' <summary>
        ''' Recipient for periodic privacy-scrubbed AutoPilot engineering diagnostics reports.
        ''' Empty disables idle log analysis and reporting completely.
        ''' </summary>
        Public Property LogDiagnosticsReportEmail As String = ""

        ''' <summary>Retained compatibility field; normal diagnostics are now one daily digest at 20:00 local time.</summary>
        Public Property LogDiagnosticsReportIntervalDays As System.Int32 = 1

        ''' <summary>Optional input character cap per analysis call; 0 analyses the complete log.</summary>
        Public Property LogDiagnosticsMaxInputChars As System.Int32 = 0

        ''' <summary>Enables optional user-facing Inky request recommendations, independently of engineering reports.</summary>
        Public Property PromptCoachingEnabled As System.Boolean = False

        ''' <summary>True includes all accepted users by default; explicit per-user opt-out always wins.</summary>
        Public Property PromptCoachingDefaultForAllUsers As System.Boolean = False

        ''' <summary>System default schedule: True sends after analysis; False collects from 20:00 local time. Explicit per-user timing overrides this default.</summary>
        Public Property PromptCoachingImmediateDelivery As System.Boolean = False

        ''' <summary>Exact SMTP addresses included by the administrator; no wildcard or domain patterns.</summary>
        Public Property PromptCoachingIncludedUsers As System.String = System.String.Empty


    End Class

    ''' <summary>
    ''' Shows the AutoPilot configuration dialog. Returns a config object or Nothing if cancelled.
    ''' </summary>
    Private Function ShowAutoPilotConfigDialog() As AutoPilotConfig
        Dim config As New AutoPilotConfig()

        ' Restore the latest persisted AutoPilot configuration before reading defaults.
        TryRestoreAutoPilotSettingsFromRegistry()

        EnsureAutoPilotSettingsRestoredFromRegistry()

        ' Load persisted defaults so we can pre-populate the dialog fields
        Dim saved = LoadAutoPilotConfigDefaults()
        Dim previousMailbox As String = If(My.Settings.AP_MonitoredMailbox, "")

        ' ── Step 1: Model selection ──
        If INI_SecondAPI AndAlso Not String.IsNullOrWhiteSpace(INI_AlternateModelPath) Then
            ' Alternate models defined: pre-select the last used model
            If Not String.IsNullOrWhiteSpace(saved.SelectedModelKey) Then
                LastAlternateModel = saved.SelectedModelKey
            End If

            If Not ShowModelSelection(_context, INI_AlternateModelPath, $"{AN6} AutoPilot", "Select the model for AutoPilot:", "Reset to default model after AutoPilot stops") Then
                originalConfigLoaded = False
                Return Nothing
            End If
            config.UseSecondApi = True
            ' Capture the selected model key from the shared state set by ShowModelSelection
            config.SelectedModelKey = If(LastAlternateModel, "")
        ElseIf INI_SecondAPI Then
            ' Only primary/secondary available
            ' Pre-select based on persisted choice
            Dim modelChoice = ShowCustomYesNoBox(
                "Which AI model should " & AN6 & " AutoPilot use?",
                $"Primary ({INI_Model})",
                $"Secondary ({INI_Model_2})",
                header:=$"{AN6} AutoPilot Setup")
            If modelChoice = 0 Then Return Nothing
            config.UseSecondApi = (modelChoice = 2)
            config.SelectedModelKey = "" ' no alternate model key for primary/secondary toggle
        Else
            ' Only primary model available — no selection needed
            config.UseSecondApi = False
            config.SelectedModelKey = ""
        End If

        ' ── Step 1a: Check if the selected model supports tooling ──
        Dim modelSupportsTools As Boolean = True
        Dim baseConfig = GetCurrentConfig(_context)
        If Not ModelSupportsTooling(baseConfig) Then
            modelSupportsTools = False
            Dim modelLabel = If(Not String.IsNullOrWhiteSpace(config.SelectedModelKey), config.SelectedModelKey,
                             If(config.UseSecondApi, INI_Model_2, INI_Model))
            Dim proceed = ShowCustomYesNoBox(
                $"The selected model ({modelLabel}) does not support tool calling." & vbCrLf & vbCrLf &
                $"{AN6} AutoPilot will still respond to e-mails, but will not be able to " &
                $"use {Globals.ThisAddIn.ToolFriendlyName.ToLower} (databases, web retrieval, etc.) or process attachments " &
                "via built-in document tools." & vbCrLf & vbCrLf &
                "Do you want to proceed without tool support?",
                "Proceed without tools", "Cancel",
                header:=$"{AN6} AutoPilot — No Tool Support")
            If proceed <> 1 Then Return Nothing
        End If

        ' ── Step 1b: Mailbox selection ──
        Dim ns As Microsoft.Office.Interop.Outlook.NameSpace = Globals.ThisAddIn.Application.GetNamespace("MAPI")
        Dim accounts As Microsoft.Office.Interop.Outlook.Accounts = ns.Accounts
        If accounts.Count > 1 Then
            Dim accountItems As New List(Of SelectionItem)()
            accountItems.Add(New SelectionItem("(All mailboxes)", 0))
            For i As Integer = 1 To accounts.Count
                accountItems.Add(New SelectionItem(accounts(i).SmtpAddress, i))
            Next

            ' Pre-select last used mailbox
            Dim defaultValue As Integer = 0
            If Not String.IsNullOrWhiteSpace(previousMailbox) Then
                For i As Integer = 1 To accounts.Count
                    If accounts(i).SmtpAddress.Equals(previousMailbox, StringComparison.OrdinalIgnoreCase) Then
                        defaultValue = i
                        Exit For
                    End If
                Next
            End If

            Dim selected = SelectValue(
                accountItems,
                defaultValue,
                "Select the mailbox AutoPilot should monitor:",
                AN6 & " AutoPilot — Mailbox")

            If selected < 0 Then Return Nothing

            If selected = 0 Then
                config.MonitoredMailbox = ""
            Else
                config.MonitoredMailbox = accounts(selected).SmtpAddress
            End If
        End If

        ' Persist the selected mailbox immediately so subsequent runs and reinstall recovery remember it
        My.Settings.AP_MonitoredMailbox = If(config.MonitoredMailbox, "")
        SaveAutoPilotSettingsWithRegistryBackup()

        ' Determine whether the mailbox changed — if so, reset filter/whitelist to defaults
        Dim mailboxChanged As Boolean = Not String.Equals(
            If(previousMailbox, ""),
            If(config.MonitoredMailbox, ""),
            StringComparison.OrdinalIgnoreCase)

        ' ── Step 2: Filter rules ──
        Dim defaultFilter As String
        If mailboxChanged OrElse String.IsNullOrWhiteSpace(My.Settings.AP_FilterRules) Then
            defaultFilter = ""
            If Not String.IsNullOrWhiteSpace(config.MonitoredMailbox) AndAlso config.MonitoredMailbox.Contains("@") Then
                Dim domain = config.MonitoredMailbox.Substring(config.MonitoredMailbox.IndexOf("@"c))
                defaultFilter = domain
            End If
        Else
            defaultFilter = My.Settings.AP_FilterRules.Replace(vbLf, vbCrLf)
        End If

        Dim filterInput = ShowCustomInputBox(
            "Enter filter rules (one per line):" & vbCrLf & vbCrLf &
            "Formats:" & vbCrLf &
            "  @domain.com           — match sender domain" & vbCrLf &
            "  john@example.com      — match specific sender" & vbCrLf &
            "  *@*.example.com       — wildcard match" & vbCrLf &
            "  EXCLUDE @noreply.com  — exclude domain" & vbCrLf &
            "  FOLDER Inbox\Clients  — match folder" & vbCrLf & vbCrLf &
            "Leave empty to process all incoming mail.",
            $"{AN6} AutoPilot — Filters", False, defaultFilter)

        If filterInput Is Nothing Then Return Nothing

        If Not String.IsNullOrWhiteSpace(filterInput) Then
            config.FilterRules = ParseFilterRulesText(filterInput)
        End If

        ' ── Step 3: Subject trigger word ──
        Dim defaultTrigger As String = If(mailboxChanged, "", If(saved.SubjectTriggerWord, ""))

        Dim triggerInput = ShowCustomInputBox(
            "Enter a subject trigger word (optional):" & vbCrLf & vbCrLf &
            "If set, " & AN6 & " will only respond to mails whose subject contains this word." & vbCrLf &
            "Leave empty to respond to all mails that pass the filters.",
            $"{AN6} AutoPilot — Trigger Word", True, defaultTrigger)
        If triggerInput Is Nothing Then Return Nothing
        config.SubjectTriggerWord = If(String.IsNullOrWhiteSpace(triggerInput), Nothing, triggerInput.Trim())

        ' ── Step 4: Whitelist (auto-send senders) ──
        Dim defaultWhitelist As String
        If mailboxChanged OrElse String.IsNullOrWhiteSpace(My.Settings.AP_WhitelistedSenders) Then
            defaultWhitelist = ""
        Else
            defaultWhitelist = My.Settings.AP_WhitelistedSenders.Replace(vbLf, vbCrLf)
        End If

        Dim whitelistInput = ShowCustomInputBox(
            "Enter whitelisted senders/domains (one per line):" & vbCrLf & vbCrLf &
            "Mails from these senders will be auto-replied without approval." & vbCrLf &
            "All others will require your approval before sending." & vbCrLf & vbCrLf &
            "Examples:" & vbCrLf &
            "  *@mycompany.com              — all senders from this domain" & vbCrLf &
            "  trusted.partner@example.com  — specific sender" & vbCrLf &
            "  *@*.example.com              — all subdomains" & vbCrLf & vbCrLf &
            "Leave empty to require approval for all senders.",
            $"{AN6} AutoPilot — Whitelist", False, defaultWhitelist)
        If whitelistInput Is Nothing Then Return Nothing

        If Not String.IsNullOrWhiteSpace(whitelistInput) Then
            For Each line In whitelistInput.Split({vbCrLf, vbLf}, StringSplitOptions.RemoveEmptyEntries)
                Dim trimmed = line.Trim()
                If trimmed.Length > 0 AndAlso Not trimmed.StartsWith(";") Then
                    ' Auto-correct bare @domain patterns: @domain.com → *@domain.com
                    ' (bare @domain would fail WildcardMatch since it anchors with ^ and $)
                    If trimmed.StartsWith("@") Then
                        trimmed = "*" & trimmed
                    End If
                    config.WhitelistedSenders.Add(trimmed)
                End If
            Next
        End If

        config.RequireApprovalForNonWhitelisted = True

        ' ── Step 5: Rate limits ──
        Dim pCooldown As New InputParameter() With {
            .Name = "Cooldown (seconds)",
            .ToolTipText = $"Cooldown per sender (seconds, default {AP_DefaultCooldownSeconds})",
            .Value = saved.CooldownSeconds.ToString()
        }
        Dim pMaxReplies As New InputParameter() With {
            .Name = "Replies per session",
            .ToolTipText = $"Max replies per session (default {AP_DefaultMaxRepliesPerSession}; 0 = unlimited)",
            .Value = saved.MaxRepliesPerSession.ToString()
        }
        Dim pMaxAttachmentMb As New InputParameter() With {
            .Name = "Attachment limit (MB)",
            .ToolTipText = "Max attachment size (MB, default 10)",
            .Value = CInt(saved.MaxAttachmentBytes / 1024 / 1024).ToString()
        }
        Dim pReprocessLookback As New InputParameter() With {
            .Name = "Reprocess window (hours)",
            .ToolTipText = "Reprocess lookback (hours, 0 = only new mails)",
            .Value = saved.ReprocessLookbackHours.ToString()
        }
        Dim pAutoDeleteAfterHours As New InputParameter() With {
            .Name = "Delete answered mail (hours)",
            .ToolTipText = "Retention in hours (0 = disabled). Expired AutoPilot mails are deleted daily at 01:00 local time from account mailbox folders and Deleted Items; no daytime catch-up.",
            .Value = saved.AutoDeleteAfterHours.ToString()
        }
        Dim pEnableWebGrounding As New InputParameter() With {
            .Name = "Web grounding",
            .ToolTipText = "Add web grounding (if models are configured)",
            .Value = saved.EnableWebGrounding
        }
        Dim pEnableScan As New InputParameter() With {
            .Name = "AutoPilot Scan Handler",
            .ToolTipText = "Enable AutoPilot Scan Handler (manage under Expert Tools)",
            .Value = saved.EnableScanProcessing
        }
        Dim pEnableScheduler As New InputParameter() With {
            .Name = "Task scheduler",
            .ToolTipText = "Enable task scheduler (create && run scheduled tasks)",
            .Value = saved.EnableScheduler
        }
        Dim pEnableUserMemory As New InputParameter() With {
            .Name = "User memory",
            .ToolTipText = "Enable per-user memory (learn user preferences)",
            .Value = saved.EnableUserMemory
        }
        Dim pEnableUserFiles As New InputParameter() With {
            .Name = "User file storage",
            .ToolTipText = "Enable per-user file storage (home directory)",
            .Value = saved.EnableUserFiles
        }
        Dim pRequireAuth As New InputParameter() With {
            .Name = "Only internal or DKIM-verified mail",
            .ToolTipText = "Checked: process authenticated internal Exchange mail even without DKIM, or mail with verified DKIM for the sender domain. Other mail is skipped. Sender rules and approvals still apply.",
            .Value = saved.RequireAuthenticatedMail
        }
        Dim pLogAuth As New InputParameter() With {
            .Name = "Log checks (alone = test only)",
            .ToolTipText = "On its own this option only logs PASS or WOULD SKIP. With the restriction above it also logs accepted mail. Skipped mail is always logged.",
            .Value = saved.LogMailAuthentication
        }
        Dim pVerifier As New InputParameter() With {
            .Name = "Receiver (M365 = Exchange)",
            .ToolTipText = "Keep Exchange for Microsoft 365, Exchange Online or Exchange Server. It selects the verification method, not a server name. For IMAP use the receiving gateway’s exact Authentication-Results service ID and select one mailbox. The receiver must remove untrusted copies.",
            .Value = If(System.String.IsNullOrWhiteSpace(saved.MailAuthVerifier), AP_ExchangeVerifier, saved.MailAuthVerifier)
        }
        Dim pEnablePrivacyProtection As New InputParameter() With {
            .Name = "Privacy protection",
            .ToolTipText = "Enable privacy protection for web/search queries (restrict personal data in queries)",
            .Value = saved.EnablePrivacyProtection
        }
        Dim pIncludeSourcesFooter As New InputParameter() With {
            .Name = "Sources footer",
            .ToolTipText = "Include host-generated Sources used footer (external evidence sources only)",
            .Value = Not String.Equals(saved.SourcesFooterMode, "off", StringComparison.OrdinalIgnoreCase)
        }
        Dim pThreadRetentionDays As New InputParameter() With {
            .Name = "Thread retention (days)",
            .ToolTipText = "Retain a sender's attachments for follow-up discussion for N days (0 = disabled; whitelisted senders only)",
            .Value = saved.ThreadRetentionDays.ToString()
        }
        Dim pLogDiagnosticsReportEmail As New InputParameter() With {
            .Name = "Diagnostics recipient",
            .ToolTipText = "Engineering diagnostics recipient (confirmed High/Critical only; daily digest at 20:00 local time; new security issues immediately; empty = disabled)",
            .Value = If(saved.LogDiagnosticsReportEmail, "")
        }

        Dim pLogDiagnosticsMaxInputChars As New InputParameter() With {
            .Name = "Diagnostics log limit",
            .ToolTipText = "Engineering diagnostics maximum log characters per call (0 = complete log; otherwise at least 10000; positive AutoPilotLogDiagnosticsMaxInputChars in redink.ini overrides this preference)",
            .Value = saved.LogDiagnosticsMaxInputChars.ToString(System.Globalization.CultureInfo.InvariantCulture)
        }

        Dim pPromptCoachingEnabled As New InputParameter() With {
            .Name = "Inky recommendations",
            .ToolTipText = "Analyse completed requests for highly significant improvements. Only specific, evidence-bound advice passing a second quality review is sent; minor style suggestions do not trigger mail (independent of engineering diagnostics)",
            .Value = saved.PromptCoachingEnabled
        }
        Dim pPromptCoachingDefaultForAllUsers As New InputParameter() With {
            .Name = "Recommendations for all users",
            .ToolTipText = "On: all accepted users receive useful tips unless explicitly opted out. Off: only opted-in users and exact addresses on the inclusion list. Explicit opt-out always wins.",
            .Value = saved.PromptCoachingDefaultForAllUsers
        }
        Dim pPromptCoachingImmediateDelivery As New InputParameter() With {
            .Name = "Send recommendations immediately",
            .ToolTipText = "Default schedule for users without a personal timing choice. On: after a qualifying request is analysed. Off: one digest from 20:00 local host time. DAILY/IMMEDIATE override this default; SYSTEM restores it. No tips without a high-value improvement.",
            .Value = saved.PromptCoachingImmediateDelivery
        }
        Dim pPromptCoachingIncludedUsers As New InputParameter() With {
            .Name = "Additional recommendation users",
            .ToolTipText = "Exact e-mail addresses separated by semicolons, commas or newlines. No wildcards. Explicit user/admin opt-out overrides this list; unrelated mail recipients are never inferred.",
            .Value = If(saved.PromptCoachingIncludedUsers, System.String.Empty)
        }

        Dim paramsList As New List(Of InputParameter) From {
            pCooldown,
            pMaxReplies,
            pMaxAttachmentMb,
            pReprocessLookback,
            pAutoDeleteAfterHours,
            pEnableWebGrounding,
            pEnableScheduler,
            pEnableScan,
            pEnableUserMemory,
            pEnableUserFiles,
            pRequireAuth,
            pLogAuth,
            pVerifier,
            pEnablePrivacyProtection,
            pIncludeSourcesFooter,
            pThreadRetentionDays,
            pLogDiagnosticsReportEmail,
            pLogDiagnosticsMaxInputChars,
            pPromptCoachingEnabled,
            pPromptCoachingDefaultForAllUsers,
            pPromptCoachingImmediateDelivery,
            pPromptCoachingIncludedUsers
        }

        ' ── Voicemail processing (only if audio transcription is available) ──
        Dim audioTranscriptionAvailable As Boolean = IsAudioTranscriptionAvailable(_context)
        Dim pVoicemail As InputParameter = Nothing
        Dim pVoicemailSender As InputParameter = Nothing
        Dim pVoicemailMapPath As InputParameter = Nothing
        If audioTranscriptionAvailable Then
            pVoicemail = New InputParameter() With {
                .Name = "Process voicemails",
                .ToolTipText = "Process voicemails (transcribe & respond)",
                .Value = saved.EnableVoicemailProcessing
            }
            paramsList.Add(pVoicemail)

            pVoicemailSender = New InputParameter() With {
                .Name = "Voicemail sender",
                .ToolTipText = "Voicemail sender address (e.g. comboxmailer@swisscom.com)",
                .Value = If(saved.VoicemailSenderAddress, "")
            }
            paramsList.Add(pVoicemailSender)

            pVoicemailMapPath = New InputParameter() With {
                .Name = "Caller ID map (CSV)",
                .ToolTipText = "Caller ID → Email map file (CSV path)",
                .Value = If(saved.VoicemailCallerIdMapPath, "")
            }
            paramsList.Add(pVoicemailMapPath)
        End If

        Dim limitsOk = ShowCustomVariableInputForm(
            "Mail checks are optional. Keep Exchange for Microsoft 365 or Exchange Server. " &
            "Select only Log checks to test without skipping mail.",
            "Red Ink AutoPilot — Limits & Features",
            paramsList.ToArray(), labelMaxWidth:=250)

        If Not limitsOk Then Return Nothing

        config.RequireAuthenticatedMail = System.Convert.ToBoolean(pRequireAuth.Value)
        config.LogMailAuthentication = System.Convert.ToBoolean(pLogAuth.Value)
        config.MailAuthVerifier = System.Convert.ToString(pVerifier.Value).Trim()
        If config.MailAuthVerifier.Equals(AP_ExchangeVerifier, System.StringComparison.OrdinalIgnoreCase) Then
            config.MailAuthVerifier = AP_ExchangeVerifier
        ElseIf config.RequireAuthenticatedMail OrElse config.LogMailAuthentication Then
            If Not IsAPAuthDomain(config.MailAuthVerifier) Then
                ShowCustomMessageBox("Enter Exchange or the exact receiving authentication service name, such as mx.example.org.", AN)
                Return Nothing
            End If
            config.MailAuthMailbox = config.MonitoredMailbox
            If accounts.Count = 1 Then config.MailAuthMailbox = accounts.Item(1).SmtpAddress
            If APAuthMailboxDomain(config.MailAuthMailbox).Length = 0 Then
                ShowCustomMessageBox("Select one monitored mailbox to bind the named mail verifier to its receiving account.", AN)
                Return Nothing
            End If
        End If

        Dim cooldown As Integer
        If Integer.TryParse(pCooldown.Value?.ToString(), cooldown) AndAlso cooldown >= 0 Then
            config.CooldownSeconds = cooldown
        End If

        Dim maxReplies As Integer
        If Integer.TryParse(pMaxReplies.Value?.ToString(), maxReplies) AndAlso maxReplies >= 0 Then
            config.MaxRepliesPerSession = maxReplies
        End If

        Dim maxMb As Integer
        If Integer.TryParse(pMaxAttachmentMb.Value?.ToString(), maxMb) AndAlso maxMb > 0 Then
            config.MaxAttachmentBytes = CLng(maxMb) * 1024 * 1024
        End If

        Dim reprocessHours As Integer
        If Integer.TryParse(pReprocessLookback.Value?.ToString(), reprocessHours) AndAlso reprocessHours >= 0 Then
            config.ReprocessLookbackHours = reprocessHours
        End If

        Dim autoDeleteHours As Integer
        If Integer.TryParse(pAutoDeleteAfterHours.Value?.ToString(), autoDeleteHours) AndAlso autoDeleteHours >= 0 Then
            config.AutoDeleteAfterHours = autoDeleteHours
        End If

        config.EnableWebGrounding = CBool(If(pEnableWebGrounding.Value, False))
        config.EnableScheduler = CBool(If(pEnableScheduler.Value, False))
        config.EnableScanProcessing = CBool(If(pEnableScan.Value, False))
        If config.EnableScanProcessing Then
            Try
                CacheScanClassification(ScanInbox.Registry.Load(GetScanRegisterPath()))
            Catch ex As System.Exception
                ShowCustomMessageBox("Configure the AutoPilot Scan Handler under Expert Tools before enabling it: " & ex.Message, AN)
                Return Nothing
            End Try
        End If
        config.EnableUserMemory = CBool(If(pEnableUserMemory.Value, False))
        config.EnableUserFiles = CBool(If(pEnableUserFiles.Value, False))
        config.EnablePrivacyProtection = CBool(If(pEnablePrivacyProtection.Value, False))
        config.SourcesFooterMode = If(CBool(If(pIncludeSourcesFooter.Value, True)), "external", "off")

        Dim threadRetentionDays As Integer
        If Integer.TryParse(pThreadRetentionDays.Value?.ToString(), threadRetentionDays) AndAlso threadRetentionDays >= 0 Then
            config.ThreadRetentionDays = threadRetentionDays
        End If

        config.LogDiagnosticsReportIntervalDays = 1

        Dim diagnosticsMaxInputChars As System.Int32
        If Not System.Int32.TryParse(pLogDiagnosticsMaxInputChars.Value?.ToString(), diagnosticsMaxInputChars) OrElse diagnosticsMaxInputChars < 0 OrElse (diagnosticsMaxInputChars > 0 AndAlso diagnosticsMaxInputChars < 10000) Then
            ShowCustomMessageBox("The diagnostics input limit must be 0 (complete log) or a whole number of at least 10000 characters.", AN)
            Return Nothing
        End If
        config.LogDiagnosticsMaxInputChars = diagnosticsMaxInputChars

        Dim diagnosticsRecipientInput As System.String = If(pLogDiagnosticsReportEmail.Value?.ToString(), System.String.Empty).Trim()
        If diagnosticsRecipientInput.Length > 0 Then
            Dim normalizedDiagnosticsRecipient As System.String = NormalizeAutoPilotLogDiagnosticsRecipient(diagnosticsRecipientInput)
            If normalizedDiagnosticsRecipient.Length = 0 Then
                ShowCustomMessageBox(
                    "The engineering diagnostics report recipient must be a valid e-mail address, or left empty to disable the function.",
                    AN)
                Return Nothing
            End If
            config.LogDiagnosticsReportEmail = normalizedDiagnosticsRecipient
        Else
            config.LogDiagnosticsReportEmail = System.String.Empty
        End If

        config.PromptCoachingEnabled = CBool(If(pPromptCoachingEnabled.Value, False))
        config.PromptCoachingDefaultForAllUsers = CBool(If(pPromptCoachingDefaultForAllUsers.Value, False))
        config.PromptCoachingImmediateDelivery = CBool(If(pPromptCoachingImmediateDelivery.Value, False))
        Try
            config.PromptCoachingIncludedUsers = System.String.Join("; ", ParseAutoPilotPromptCoachingIncludedUsers(pPromptCoachingIncludedUsers.Value?.ToString()))
        Catch ex As System.ArgumentException
            ShowCustomMessageBox(ex.Message, AN)
            Return Nothing
        End Try

        ' Voicemail settings
        If audioTranscriptionAvailable AndAlso pVoicemail IsNot Nothing Then
            config.EnableVoicemailProcessing = CBool(If(pVoicemail.Value, False))
            config.VoicemailSenderAddress = If(pVoicemailSender?.Value?.ToString()?.Trim(), "")
            config.VoicemailCallerIdMapPath = If(pVoicemailMapPath?.Value?.ToString()?.Trim(), "").Trim(""""c)

            If config.EnableVoicemailProcessing Then
                If String.IsNullOrWhiteSpace(config.VoicemailSenderAddress) Then
                    ShowCustomMessageBox("Voicemail processing requires a voicemail sender address.", AN)
                    Return Nothing
                End If
                If String.IsNullOrWhiteSpace(config.VoicemailCallerIdMapPath) OrElse
                   Not IO.File.Exists(config.VoicemailCallerIdMapPath) Then
                    ShowCustomMessageBox("Voicemail processing requires a valid caller ID map file path." & vbCrLf &
                                         "File not found: " & If(config.VoicemailCallerIdMapPath, "(empty)"), AN)
                    Return Nothing
                End If
            End If
        End If

        ' ── Step 6: Source selection (only if model supports tooling) ──
        If modelSupportsTools Then
            Dim availableTools = GetAvailableToolsForAutoPilotSelection()
            If availableTools IsNot Nothing AndAlso availableTools.Count > 0 Then
                ' Restore the persisted selection against the catalog that existed when it was saved.
                ' Tools that are genuinely new since that catalog snapshot are selected automatically,
                ' while tools the user deliberately left unchecked remain unchecked.
                Dim previousToolNames As System.Collections.Generic.List(Of System.String) =
                    ResolveAutoPilotExternalToolSelectionNames(availableTools)

                Dim toolChoice = ShowCustomYesNoBox(
                    $"There are {availableTools.Count} {Globals.ThisAddIn.ToolFriendlyName.ToLower} available (web retrieval, etc.)." & vbCrLf &
                    If(previousToolNames.Count > 0,
                       $"Previously selected: {previousToolNames.Count} {Globals.ThisAddIn.ToolFriendlyName.ToLower}." & vbCrLf, "") &
                    "Would you like to enable them for AutoPilot?",
                    $"Yes, select {Globals.ThisAddIn.ToolFriendlyName.ToLower}", "No, skip",
                    header:=$"{AN6} AutoPilot — Optional {ToolFriendlyName}")

                If toolChoice = 1 Then
                    ' Use MultiModelSelectorForm with pre-selection if we have persisted names
                    If previousToolNames.Count > 0 Then
                        Using dlg As New SharedLibrary.SharedLibrary.MultiModelSelectorForm(
                            availableTools, Nothing,
                            title:=$"{AN6} AutoPilot {ToolFriendlyName}",
                            resetChecked:=False,
                            preselectMany:=previousToolNames,
                            instruction:=$"Select the optional {Globals.ThisAddIn.ToolFriendlyName.ToLower} to enable for AutoPilot:")
                            dlg.ConfigureGrouping(Global.SharedLibrary.SharedLibrary.SelectorGroupingStore.ForResourceRoots(
                                _context.INI_AgentResourcesPath, _context.INI_AgentResourcesPathLocal))
                            Dim __safeDialogOwner532 As System.Windows.Forms.IWin32Window = SharedLibrary.SharedLibrary.SharedMethods.ResolveSameThreadDialogOwner()
                            If If(__safeDialogOwner532 IsNot Nothing, dlg.ShowDialog(__safeDialogOwner532), dlg.ShowDialog()) = DialogResult.OK Then
                                config.SelectedExternalTools = dlg.SelectedModels
                            End If
                        End Using
                    Else
                        config.SelectedExternalTools = ShowToolSelectionDialog(availableTools, preselectAll:=True, FriendlyName:=$"{AN6} AutoPilot {ToolFriendlyName}")
                    End If
                End If
            End If
        End If

        ' ── Step 6b: Per-sender tool policy file (optional) ──
        Dim defaultPolicyPath As String = If(saved.SenderToolPolicyPath, "")
        Dim policyInput = ShowCustomInputBox(
            "Enter the full path to a per-sender AutoPilot policy file (optional). One rule per line; first matching rule wins:" & vbCrLf & vbCrLf &
            "  *@example.com = ALL" & vbCrLf &
            "  info@example.com = *, !knowledge*, !lexi*" & vbCrLf &
            "  person@example.com = ONLY skill_example" & vbCrLf &
            "  blocked@example.com = NONE" & vbCrLf &
            "  DEFAULT = *, !internal_*" & vbCrLf & vbCrLf &
            "TOOL RULES: ALL or * allows the selected AutoPilot tools; NONE keeps only the inability/safety path; ONLY <skill> confines the sender to that skill and its declared helpers. Comma-separated selectors support * and ? wildcards; prefix with ! or - to exclude." & vbCrLf & vbCrLf &
            "OPTIONAL DIRECTIVES (comma or semicolon separated):" & vbCrLf &
            "  designs=block|allow       Block/allow the internal named design repository." & vbCrLf &
            "  design_sets=block|allow   Block/allow active design-set routing; designs=block also blocks design sets." & vbCrLf &
            "  disclaimer=""text""        Host-appended disclaimer on every AutoPilot mail to the matching sender. Use \n for a line break. Quote values containing commas or semicolons." & vbCrLf & vbCrLf &
            "SYSTEM-PROMPT ADDITION: append || followed by a hard per-sender instruction, e.g.:" & vbCrLf &
            "  person@example.com = ONLY skill_example || Always answer through this skill." & vbCrLf & vbCrLf &
            "Combined example:" & vbCrLf &
            "  *@vischer.com = *, designs=block, design_sets=block, disclaimer=""Confidential.\nFor the intended recipient only.""" & vbCrLf & vbCrLf &
            "AutoPilot reads the file for each mail. After three failed reads it uses the last valid rules for that path or blocks protected work until the file loads. It does not change intake filters or the auto-send whitelist. AutoPilotLogTopics.txt is automatically created beside this file for diagnostics exclusions and WATCH topics. Leave empty to disable per-sender policy restrictions.",
            $"{AN6} AutoPilot — Per-Sender Rules", True, defaultPolicyPath)
        If policyInput Is Nothing Then Return Nothing
        config.SenderToolPolicyPath = If(String.IsNullOrWhiteSpace(policyInput), "", policyInput.Trim())

        ' ── Step 7: Confirmation ──
        Dim confirmModelLabel As String
        If Not String.IsNullOrWhiteSpace(config.SelectedModelKey) Then
            confirmModelLabel = config.SelectedModelKey
        ElseIf config.UseSecondApi Then
            confirmModelLabel = INI_Model_2
        Else
            confirmModelLabel = INI_Model
        End If

        Dim summaryBuilder As New System.Text.StringBuilder()
        summaryBuilder.AppendLine($"Model: {confirmModelLabel}")
        If Not modelSupportsTools Then
            summaryBuilder.AppendLine("⚠ Model does not support tool calling — running without tools")
        End If
        summaryBuilder.AppendLine($"Filters: {config.FilterRules.Count} rule(s)")
        summaryBuilder.AppendLine($"Trigger word: {If(String.IsNullOrWhiteSpace(config.SubjectTriggerWord), "(none)", config.SubjectTriggerWord)}")
        summaryBuilder.AppendLine($"Whitelisted senders: {config.WhitelistedSenders.Count}")
        summaryBuilder.AppendLine($"Cooldown: {config.CooldownSeconds}s per sender")
        summaryBuilder.AppendLine($"Max replies: {If(config.MaxRepliesPerSession = 0, "unlimited", config.MaxRepliesPerSession.ToString())} per session")
        summaryBuilder.AppendLine($"Max attachment: {config.MaxAttachmentBytes / 1024 / 1024:F0} MB")
        summaryBuilder.AppendLine($"Auto-delete: {If(config.AutoDeleteAfterHours > 0, $"enabled after {config.AutoDeleteAfterHours}h", "disabled")}")
        summaryBuilder.AppendLine($"Web grounding: {If(config.EnableWebGrounding, "enabled", "disabled")}")
        summaryBuilder.AppendLine($"Task scheduler: {If(config.EnableScheduler, "enabled", "disabled")}")
        summaryBuilder.AppendLine($"Sources used footer: {If(String.Equals(config.SourcesFooterMode, "off", StringComparison.OrdinalIgnoreCase), "disabled", "external evidence only")}")
        summaryBuilder.AppendLine($"User memory: {If(config.EnableUserMemory, "enabled", "disabled")}")
        summaryBuilder.AppendLine($"User file storage: {If(config.EnableUserFiles, "enabled", "disabled")}")
        summaryBuilder.AppendLine(APAuthenticationSummary(config))
        If config.RequireAuthenticatedMail Then
            summaryBuilder.AppendLine("Use only if your inbound mail service protects its authentication headers against forgery. Missing or ambiguous proof skips the message, including scans and voicemail.")
        End If
        summaryBuilder.AppendLine($"Privacy protection: {If(config.EnablePrivacyProtection, "enabled (queries sanitized)", "disabled (unrestricted)")}")
        summaryBuilder.AppendLine($"Sender tool policy: {If(String.IsNullOrWhiteSpace(config.SenderToolPolicyPath), "disabled", config.SenderToolPolicyPath)}")
        summaryBuilder.AppendLine($"Engineering diagnostics: {If(String.IsNullOrWhiteSpace(config.LogDiagnosticsReportEmail), "disabled", "enabled → " & config.LogDiagnosticsReportEmail)}")
        summaryBuilder.AppendLine("Engineering diagnostics: one collected High/Critical report at 20:00 local time; no empty report; confirmed new security findings immediately. Topics: AutoPilotLogTopics.txt beside the per-sender rules (otherwise %APPDATA%\RedInk).")
        summaryBuilder.AppendLine("Engineering diagnostics input: " & If(config.LogDiagnosticsMaxInputChars = 0, "complete log in one call", config.LogDiagnosticsMaxInputChars.ToString(System.Globalization.CultureInfo.InvariantCulture) & " characters per part") & "; at most two failed analyses per run.")
        summaryBuilder.AppendLine("Inky recommendations: " & If(config.PromptCoachingEnabled, "enabled", "disabled") & "; " &
                                  If(config.PromptCoachingDefaultForAllUsers, "all accepted users by default", "opted-in users and inclusion list only") & "; " &
                                  If(config.PromptCoachingImmediateDelivery, "default: after completed-request analysis", "default: daily digest from 20:00 local time") & "; personal timing overrides this default")
        summaryBuilder.AppendLine("Recommendation inclusion list: " & ParseAutoPilotPromptCoachingIncludedUsers(config.PromptCoachingIncludedUsers).Count.ToString(System.Globalization.CultureInfo.InvariantCulture) &
                                  " exact address(es); explicit opt-out always wins. User control: INKY_TIPS ON / OFF / STATUS / DEFAULT. Admin control: User Dashboard.")
        If config.EnableVoicemailProcessing Then
            summaryBuilder.AppendLine($"Voicemail processing: enabled (from {config.VoicemailSenderAddress})")
        End If
        If config.ReprocessLookbackHours > 0 Then
            summaryBuilder.AppendLine($"Reprocess lookback: {config.ReprocessLookbackHours}h (already-processed mails re-proposed)")
        Else
            summaryBuilder.AppendLine("Reprocess lookback: disabled (only new mails)")
        End If
        summaryBuilder.AppendLine($"{ToolFriendlyName}: {If(config.SelectedExternalTools?.Count, 0)}")
        If modelSupportsTools Then
            Dim internalToolCount As Integer = 0
            Try : internalToolCount = GetAutoPilotInternalTools().Count : Catch : End Try
            summaryBuilder.AppendLine($"Internal tools: {internalToolCount} (document processing, PDF extraction, etc.)")
        End If
        summaryBuilder.AppendLine()
        summaryBuilder.AppendLine($"Mode: Auto-send for {config.WhitelistedSenders.Count} whitelisted pattern(s); approval required for others.")

        Dim confirm = ShowCustomYesNoBox(
            summaryBuilder.ToString().TrimEnd(),
            $"Start {AN6} AutoPilot", "Cancel",
            header:=$"{AN6} AutoPilot — Confirm")

        If confirm <> 1 Then Return Nothing

        Return config
    End Function

    ''' <summary>
    ''' Parses multi-line filter rules text into a list of AutoPilotFilterRule objects.
    ''' Shared between the config dialog and LoadAutoPilotConfigDefaults.
    ''' </summary>
    Private Shared Function ParseFilterRulesText(filterText As String) As List(Of AutoPilotFilterRule)
        Dim rules As New List(Of AutoPilotFilterRule)()
        If String.IsNullOrWhiteSpace(filterText) Then Return rules

        For Each line In filterText.Split({vbCrLf, vbLf}, StringSplitOptions.RemoveEmptyEntries)
            Dim trimmed = line.Trim()
            If trimmed.Length = 0 OrElse trimmed.StartsWith(";") Then Continue For

            Dim rule As New AutoPilotFilterRule()
            rule.IsNegative = False

            If trimmed.StartsWith("EXCLUDE ", StringComparison.OrdinalIgnoreCase) Then
                rule.IsNegative = True
                trimmed = trimmed.Substring(8).Trim()
            End If

            If trimmed.StartsWith("FOLDER ", StringComparison.OrdinalIgnoreCase) Then
                rule.RuleType = AutoPilotFilterRuleType.Folder
                rule.Pattern = trimmed.Substring(7).Trim()
            ElseIf trimmed.StartsWith("@") OrElse trimmed.StartsWith("*@") Then
                rule.RuleType = AutoPilotFilterRuleType.Domain
                rule.Pattern = trimmed
            Else
                rule.RuleType = AutoPilotFilterRuleType.Sender
                rule.Pattern = trimmed
            End If

            rules.Add(rule)
        Next

        Return rules
    End Function

    ''' <summary>
    ''' One-time bridge from the legacy selected-names-only format to catalog snapshots.
    ''' After the first save with AP_AvailableExternalToolNames populated, all future
    ''' additions are detected generically by catalog difference.
    ''' </summary>
    Private Shared ReadOnly AutoPilotLegacyCatalogMigrationDefaultToolNames As System.String() = {
        SharedLibrary.Agents.LogCountTool.ToolName
    }

    Private Shared Function ParseAutoPilotToolNameSetting(value As System.String) As System.Collections.Generic.List(Of System.String)
        If System.String.IsNullOrWhiteSpace(value) Then
            Return New System.Collections.Generic.List(Of System.String)()
        End If

        Return value.Split({vbLf}, System.StringSplitOptions.RemoveEmptyEntries).
            Select(Function(item As System.String) item.Trim()).
            Where(Function(item As System.String) item.Length > 0).
            Distinct(System.StringComparer.OrdinalIgnoreCase).
            ToList()
    End Function

    Private Shared Function GetAutoPilotToolCanonicalName(tool As ModelConfig) As System.String
        If tool Is Nothing Then Return System.String.Empty
        If Not System.String.IsNullOrWhiteSpace(tool.ToolName) Then Return tool.ToolName.Trim()
        If Not System.String.IsNullOrWhiteSpace(tool.ModelDescription) Then Return tool.ModelDescription.Trim()
        If Not System.String.IsNullOrWhiteSpace(tool.Model) Then Return tool.Model.Trim()
        Return System.String.Empty
    End Function

    Private Shared Function GetAutoPilotCatalogToolNames(availableTools As System.Collections.Generic.IEnumerable(Of ModelConfig)) As System.Collections.Generic.List(Of System.String)
        If availableTools Is Nothing Then
            Return New System.Collections.Generic.List(Of System.String)()
        End If

        Return availableTools.
            Select(Function(tool As ModelConfig) GetAutoPilotToolCanonicalName(tool)).
            Where(Function(name As System.String) Not System.String.IsNullOrWhiteSpace(name)).
            Distinct(System.StringComparer.OrdinalIgnoreCase).
            OrderBy(Function(name As System.String) name, System.StringComparer.OrdinalIgnoreCase).
            ToList()
    End Function

    ''' <summary>
    ''' Resolves the persisted AutoPilot selection without changing previous user choices.
    ''' Existing tools keep their selected/deselected state. Tools absent from the catalog
    ''' snapshot are new and therefore become selected automatically.
    ''' </summary>
    Private Function ResolveAutoPilotExternalToolSelectionNames(availableTools As System.Collections.Generic.List(Of ModelConfig)) As System.Collections.Generic.List(Of System.String)
        Dim currentCatalogNames As System.Collections.Generic.List(Of System.String) = GetAutoPilotCatalogToolNames(availableTools)
        Dim currentCatalogSet As New System.Collections.Generic.HashSet(Of System.String)(currentCatalogNames, System.StringComparer.OrdinalIgnoreCase)
        Dim savedSelectedNames As System.Collections.Generic.List(Of System.String) = ParseAutoPilotToolNameSetting(My.Settings.AP_SelectedExternalToolNames)
        Dim savedCatalogNames As System.Collections.Generic.List(Of System.String) = ParseAutoPilotToolNameSetting(My.Settings.AP_AvailableExternalToolNames)
        Dim resolved As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)

        For Each name As System.String In savedSelectedNames
            If currentCatalogSet.Contains(name) Then resolved.Add(name)
        Next

        If savedCatalogNames.Count > 0 Then
            Dim savedCatalogSet As New System.Collections.Generic.HashSet(Of System.String)(savedCatalogNames, System.StringComparer.OrdinalIgnoreCase)
            For Each name As System.String In currentCatalogNames
                If Not savedCatalogSet.Contains(name) Then resolved.Add(name)
            Next
        ElseIf savedSelectedNames.Count > 0 OrElse HasSavedAutoPilotConfig() Then
            ' Legacy installations did not persist the catalog, so a historical deselection
            ' cannot be distinguished from a tool introduced by this upgrade. Only the tools
            ' introduced together with catalog snapshots are bridged once here. Thereafter
            ' every new tool is detected generically by the saved-catalog difference above.
            For Each migrationName As System.String In AutoPilotLegacyCatalogMigrationDefaultToolNames
                If currentCatalogSet.Contains(migrationName) Then resolved.Add(migrationName)
            Next
        End If

        Return currentCatalogNames.Where(Function(name As System.String) resolved.Contains(name)).ToList()
    End Function

    Private Shared Function MatchAutoPilotToolsByNames(availableTools As System.Collections.Generic.List(Of ModelConfig),
                                                       selectedNames As System.Collections.Generic.IEnumerable(Of System.String)) As System.Collections.Generic.List(Of ModelConfig)
        Dim result As New System.Collections.Generic.List(Of ModelConfig)()
        If availableTools Is Nothing OrElse selectedNames Is Nothing Then Return result

        Dim selectedSet As New System.Collections.Generic.HashSet(Of System.String)(selectedNames, System.StringComparer.OrdinalIgnoreCase)
        For Each tool As ModelConfig In availableTools
            Dim canonicalName As System.String = GetAutoPilotToolCanonicalName(tool)
            If canonicalName.Length > 0 AndAlso selectedSet.Contains(canonicalName) Then
                result.Add(tool)
            End If
        Next

        Return result
    End Function

    ''' <summary>Persists the AutoPilot config to My.Settings.</summary>
    Private Sub SaveAutoPilotConfigToSettings(config As AutoPilotConfig)
        My.Settings.AP_FilterRules = String.Join(vbLf, config.FilterRules.Select(
            Function(r) $"{If(r.IsNegative, "EXCLUDE ", "")}{If(r.RuleType = AutoPilotFilterRuleType.Folder, "FOLDER ", "")}{r.Pattern}"))
        My.Settings.AP_WhitelistedSenders = String.Join(vbLf, config.WhitelistedSenders)
        My.Settings.AP_SubjectTriggerWord = If(config.SubjectTriggerWord, "")
        My.Settings.AP_CooldownSeconds = config.CooldownSeconds
        My.Settings.AP_MaxRepliesPerSession = config.MaxRepliesPerSession
        My.Settings.AP_MaxAttachmentMB = CInt(config.MaxAttachmentBytes / 1024 / 1024)
        My.Settings.AP_FooterText = If(config.FooterText, "")
        My.Settings.AP_RequireApproval = config.RequireApprovalForNonWhitelisted
        My.Settings.AP_MonitoredMailbox = If(config.MonitoredMailbox, "")
        My.Settings.AP_SelectedModelKey = If(config.SelectedModelKey, "")
        My.Settings.AP_UseSecondApi = config.UseSecondApi
        My.Settings.AP_ReprocessLookbackHours = config.ReprocessLookbackHours
        My.Settings.AP_EnableWebGrounding = config.EnableWebGrounding
        My.Settings.AP_EnableVoicemailProcessing = config.EnableVoicemailProcessing
        My.Settings.AP_EnableScanProcessing = config.EnableScanProcessing
        My.Settings.AP_VoicemailSenderAddress = If(config.VoicemailSenderAddress, "")
        My.Settings.AP_VoicemailCallerIdMapPath = If(config.VoicemailCallerIdMapPath, "")
        My.Settings.AP_EnableScheduler = config.EnableScheduler
        My.Settings.AP_EnableUserMemory = config.EnableUserMemory
        My.Settings.AP_EnableUserFiles = config.EnableUserFiles
        My.Settings.AP_EnablePrivacyProtection = config.EnablePrivacyProtection
        My.Settings.AP_RequireAuthenticatedMail = config.RequireAuthenticatedMail
        My.Settings.AP_LogMailAuthentication = config.LogMailAuthentication
        My.Settings.AP_MailAuthVerifier = config.MailAuthVerifier
        My.Settings.AP_MailAuthMailbox = config.MailAuthMailbox
        My.Settings.AP_AutoDeleteAfterHours = config.AutoDeleteAfterHours
        My.Settings.AP_SenderToolPolicyPath = If(config.SenderToolPolicyPath, "")
        My.Settings.AP_ThreadRetentionDays = config.ThreadRetentionDays
        My.Settings.AP_LogDiagnosticsMaxInputChars = config.LogDiagnosticsMaxInputChars
        My.Settings.AP_LogDiagnosticsReportIntervalDays = 1
        My.Settings.AP_LogDiagnosticsReportEmail = If(config.LogDiagnosticsReportEmail, "")
        My.Settings.AP_PromptCoachingEnabled = config.PromptCoachingEnabled
        My.Settings.AP_PromptCoachingDefaultForAllUsers = config.PromptCoachingDefaultForAllUsers
        My.Settings.AP_PromptCoachingImmediateDelivery = config.PromptCoachingImmediateDelivery
        My.Settings.AP_PromptCoachingIncludedUsers = If(config.PromptCoachingIncludedUsers, System.String.Empty)

        ' Persist the explicit user selection exactly as before. In addition, persist the
        ' catalog against which that selection was made so newly introduced tools can be
        ' auto-selected later without re-enabling previously deselected tools.
        If config.SelectedExternalTools IsNot Nothing AndAlso config.SelectedExternalTools.Count > 0 Then
            Dim toolNames As System.Collections.Generic.List(Of System.String) =
                GetAutoPilotCatalogToolNames(config.SelectedExternalTools)
            My.Settings.AP_SelectedExternalToolNames = System.String.Join(vbLf, toolNames)
        Else
            My.Settings.AP_SelectedExternalToolNames = System.String.Empty
        End If

        Try
            Dim availableTools As System.Collections.Generic.List(Of ModelConfig) = GetAvailableToolsForAutoPilotSelection()
            My.Settings.AP_AvailableExternalToolNames =
                System.String.Join(vbLf, GetAutoPilotCatalogToolNames(availableTools))
        Catch ex As System.Exception
            Debug.WriteLine($"[AutoPilot] Failed to persist external tool catalog snapshot: {ex.Message}")
        End Try

        SaveAutoPilotSettingsWithRegistryBackup()
        SaveAutoPilotSourcesFooterMode(config.SourcesFooterMode)
    End Sub

    ''' <summary>Loads previously saved config as defaults for the dialog.</summary>
    Private Function LoadAutoPilotConfigDefaults() As AutoPilotConfig
        Dim config As New AutoPilotConfig()
        config.SourcesFooterMode = LoadAutoPilotSourcesFooterMode()
        config.SubjectTriggerWord = If(String.IsNullOrWhiteSpace(My.Settings.AP_SubjectTriggerWord), Nothing, My.Settings.AP_SubjectTriggerWord)
        config.CooldownSeconds = If(My.Settings.AP_CooldownSeconds > 0, CInt(My.Settings.AP_CooldownSeconds), AP_DefaultCooldownSeconds)
        config.MaxRepliesPerSession = If(My.Settings.AP_MaxRepliesPerSession >= 0, My.Settings.AP_MaxRepliesPerSession, AP_DefaultMaxRepliesPerSession)
        config.MaxAttachmentBytes = CLng(If(My.Settings.AP_MaxAttachmentMB > 0, My.Settings.AP_MaxAttachmentMB, 10)) * 1024 * 1024
        config.FooterText = If(My.Settings.AP_FooterText, "")
        config.RequireApprovalForNonWhitelisted = My.Settings.AP_RequireApproval
        config.MonitoredMailbox = If(My.Settings.AP_MonitoredMailbox, "")
        config.SelectedModelKey = If(My.Settings.AP_SelectedModelKey, "")
        config.UseSecondApi = My.Settings.AP_UseSecondApi
        config.ReprocessLookbackHours = If(My.Settings.AP_ReprocessLookbackHours >= 0, My.Settings.AP_ReprocessLookbackHours, 0)
        config.EnableWebGrounding = My.Settings.AP_EnableWebGrounding
        config.EnableVoicemailProcessing = My.Settings.AP_EnableVoicemailProcessing
        config.EnableScanProcessing = My.Settings.AP_EnableScanProcessing
        config.VoicemailSenderAddress = If(My.Settings.AP_VoicemailSenderAddress, "")
        config.VoicemailCallerIdMapPath = If(My.Settings.AP_VoicemailCallerIdMapPath, "")
        config.EnableScheduler = My.Settings.AP_EnableScheduler
        config.EnableUserMemory = My.Settings.AP_EnableUserMemory
        config.EnableUserFiles = My.Settings.AP_EnableUserFiles
        config.EnablePrivacyProtection = My.Settings.AP_EnablePrivacyProtection
        config.RequireAuthenticatedMail = My.Settings.AP_RequireAuthenticatedMail
        config.LogMailAuthentication = My.Settings.AP_LogMailAuthentication
        config.MailAuthVerifier = My.Settings.AP_MailAuthVerifier
        config.MailAuthMailbox = My.Settings.AP_MailAuthMailbox
        config.AutoDeleteAfterHours = If(My.Settings.AP_AutoDeleteAfterHours >= 0, My.Settings.AP_AutoDeleteAfterHours, 0)
        config.SenderToolPolicyPath = If(My.Settings.AP_SenderToolPolicyPath, "")
        config.ThreadRetentionDays = If(My.Settings.AP_ThreadRetentionDays >= 0, My.Settings.AP_ThreadRetentionDays, 0)
        config.LogDiagnosticsReportEmail = If(My.Settings.AP_LogDiagnosticsReportEmail, "")
        config.LogDiagnosticsMaxInputChars = If(My.Settings.AP_LogDiagnosticsMaxInputChars >= 10000, My.Settings.AP_LogDiagnosticsMaxInputChars, 0)
        config.LogDiagnosticsReportIntervalDays = 1
        config.PromptCoachingEnabled = My.Settings.AP_PromptCoachingEnabled
        config.PromptCoachingDefaultForAllUsers = My.Settings.AP_PromptCoachingDefaultForAllUsers
        config.PromptCoachingImmediateDelivery = My.Settings.AP_PromptCoachingImmediateDelivery
        config.PromptCoachingIncludedUsers = If(My.Settings.AP_PromptCoachingIncludedUsers, System.String.Empty)
        Try
            config.PromptCoachingIncludedUsers = System.String.Join("; ", ParseAutoPilotPromptCoachingIncludedUsers(config.PromptCoachingIncludedUsers))
        Catch ex As System.ArgumentException
            config.PromptCoachingEnabled = False
            System.Diagnostics.Debug.WriteLine("Inky recommendations disabled because the saved inclusion list is invalid: " & ex.Message)
        End Try

        ' Restore filter rules using the shared parser
        If Not String.IsNullOrWhiteSpace(My.Settings.AP_FilterRules) Then
            config.FilterRules = ParseFilterRulesText(My.Settings.AP_FilterRules)
        End If

        ' Restore whitelist
        If Not String.IsNullOrWhiteSpace(My.Settings.AP_WhitelistedSenders) Then
            config.WhitelistedSenders = My.Settings.AP_WhitelistedSenders.Split({vbLf}, StringSplitOptions.RemoveEmptyEntries).
                Select(Function(s) s.Trim()).Where(Function(s) s.Length > 0).ToList()
        End If

        ' Restore the external-tool selection against the current AutoPilot-selectable
        ' catalog. New tools are selected automatically; prior explicit deselections remain.
        Try
            Dim availableTools As System.Collections.Generic.List(Of ModelConfig) = GetAvailableToolsForAutoPilotSelection()
            If availableTools IsNot Nothing AndAlso availableTools.Count > 0 Then
                Dim selectedNames As System.Collections.Generic.List(Of System.String) =
                    ResolveAutoPilotExternalToolSelectionNames(availableTools)
                Dim matched As System.Collections.Generic.List(Of ModelConfig) =
                    MatchAutoPilotToolsByNames(availableTools, selectedNames)
                If matched.Count > 0 Then config.SelectedExternalTools = matched
            End If
        Catch ex As System.Exception
            Debug.WriteLine($"[AutoPilot] Failed to restore external tool selection: {ex.Message}")
        End Try

        Return config
    End Function

    ''' <summary>
    ''' Returns True if there is a previously saved AutoPilot configuration with at least
    ''' a filter rule or monitored mailbox — i.e., the user has run AutoPilot before.
    ''' </summary>
    Private Function HasSavedAutoPilotConfig() As Boolean
        ' We consider a config "saved" if at least the filter rules or monitored mailbox
        ' were persisted, indicating a prior completed config dialog run.
        Return Not String.IsNullOrWhiteSpace(My.Settings.AP_FilterRules) OrElse
               Not String.IsNullOrWhiteSpace(My.Settings.AP_MonitoredMailbox) OrElse
               Not String.IsNullOrWhiteSpace(My.Settings.AP_WhitelistedSenders)
    End Function

    ''' <summary>
    ''' Attempts to auto-start AutoPilot using the last saved configuration.
    ''' Shows a 30-second countdown dialog allowing the user to cancel or configure manually.
    ''' Called from <see cref="DelayedStartupTasks"/> when <c>INI_AutoPilotAutoStart</c> is True.
    ''' </summary>
    Private Function ChooseAutoPilotStartupAsync(message As System.String) As System.Threading.Tasks.Task(Of System.Int32)
        Dim completion As New System.Threading.Tasks.TaskCompletionSource(Of System.Int32)(System.Threading.Tasks.TaskCreationOptions.RunContinuationsAsynchronously)
        Dim form As New OfficeStartupNoticeForm(AN6 & " AutoPilot — Auto Start", message, fitTextOnly:=True)
        Dim clock As New System.Windows.Forms.Timer With {.Interval = 250}
        Dim choice As System.Int32 = 0
        Try
            AddHandler form.Disposed, Sub()
                                          clock.Dispose()
                                          completion.TrySetResult(choice)
                                      End Sub
            Dim finish As System.Action(Of System.Int32) = Sub(value)
                                                               choice = value
                                                               form.Close()
                                                           End Sub
            form.CancelButton = form.AddChoice("Cancel", Sub() finish(0))
            form.AddChoice("Configure", Sub() finish(2))
            Const countdownSeconds As System.Int32 = 30
            Dim startButton = form.AddChoice($"Start AutoPilot ({countdownSeconds}s)", Sub() finish(1))
            Dim elapsed = System.Diagnostics.Stopwatch.StartNew()
            AddHandler clock.Tick, Sub()
                                       Dim remaining = System.Math.Max(0, countdownSeconds - CInt(System.Math.Floor(elapsed.Elapsed.TotalSeconds)))
                                       startButton.Text = $"Start AutoPilot ({remaining}s)"
                                       If remaining = 0 Then finish(3)
                                   End Sub
            ShowHostModelessForm(form)
            If Not form.IsDisposed Then clock.Start()
            Return completion.Task
        Catch
            form.Dispose()
            Throw
        End Try
    End Function

    Public Async Sub TryAutoStartAutoPilot()
        Try
            ' Gate: INI flag must be enabled and user must be licensed/permitted
            If Not INI_AutoPilotAutoStart Then Return
            Await Global.SharedLibrary.SharedLibrary.SharedMethods.SwitchToHostUiThread()
            If Not IsAutoPilotLicenseValid() Then Return
            If Not IsAutoPilotPermitted() Then Return
            If _apActive Then Return

            EnsureAutoPilotSettingsRestoredFromRegistry()

            ' A completed setup may use authentication as its only incoming filter.
            If Not HasSavedAutoPilotConfig() AndAlso Not My.Settings.AP_RequireAuthenticatedMail AndAlso
               Not My.Settings.AP_LogMailAuthentication Then Return

            ' Load the last saved configuration
            Dim config = LoadAutoPilotConfigDefaults()

            ' Build a human-readable summary for the countdown dialog
            Dim modelLabel As String
            If Not String.IsNullOrWhiteSpace(config.SelectedModelKey) Then
                modelLabel = config.SelectedModelKey
            ElseIf config.UseSecondApi Then
                modelLabel = INI_Model_2
            Else
                modelLabel = INI_Model
            End If

            Dim summary As New System.Text.StringBuilder()
            summary.AppendLine($"{AN6} AutoPilot will start automatically with the last used settings:")
            summary.AppendLine()
            summary.AppendLine($"Model: {modelLabel}")
            summary.AppendLine(APAuthenticationSummary(config))
            summary.AppendLine($"Filters: {config.FilterRules.Count} rule(s)")
            summary.AppendLine($"Whitelisted senders: {config.WhitelistedSenders.Count}")
            summary.AppendLine("New non-whitelisted requests require dashboard approval, including after the countdown.")
            summary.AppendLine($"Cooldown: {config.CooldownSeconds}s | Max replies: {If(config.MaxRepliesPerSession = 0, "unlimited", config.MaxRepliesPerSession.ToString())}")
            summary.AppendLine($"Auto-delete: {If(config.AutoDeleteAfterHours > 0, $"{config.AutoDeleteAfterHours}h", "disabled")}")
            If Not String.IsNullOrWhiteSpace(config.MonitoredMailbox) Then
                summary.AppendLine($"Mailbox: {config.MonitoredMailbox}")
            End If
            summary.AppendLine()
            summary.AppendLine("Press 'Configure' to open the full setup dialog instead.")

            ' Show a 30-second auto-close dialog (returns 1=Start, 2=Configure, 3=auto-close)
            Dim choice = Await ChooseAutoPilotStartupAsync(summary.ToString().TrimEnd()).ConfigureAwait(False)
            Await Global.SharedLibrary.SharedLibrary.SharedMethods.SwitchToHostUiThread()
            If startupStopping OrElse IsHostModelessClosing OrElse _apActive OrElse Not StartupCommandsAvailable Then Return
            If Not IsAutoPilotLicenseValid() OrElse Not IsAutoPilotPermitted() Then Return

            If choice = 2 Then
                ' User chose to configure manually — fall through to the normal dialog
                StartAutoPilot()
                Return
            End If

            If choice = 0 Then
                ' Dialog was closed/cancelled — do not start
                Return
            End If

            ' The setup always requires approval. Ignore legacy auto-send settings at startup.
            config.IsUnattended = (choice = 3)
            config.RequireApprovalForNonWhitelisted = True

            ' Apply the saved model configuration to the context before starting.
            ' This replicates what ShowModelSelection does interactively.
            If config.UseSecondApi AndAlso Not String.IsNullOrWhiteSpace(config.SelectedModelKey) Then
                ' Alternate model: find and apply it from the INI file
                If INI_SecondAPI AndAlso Not String.IsNullOrWhiteSpace(INI_AlternateModelPath) Then
                    Try
                        Dim models = LoadAlternativeModels(INI_AlternateModelPath, _context)
                        If models IsNot Nothing Then
                            Dim match = models.FirstOrDefault(
                                Function(m) String.Equals(
                                    If(Not String.IsNullOrWhiteSpace(m.ModelDescription), m.ModelDescription, m.Model),
                                    config.SelectedModelKey, StringComparison.OrdinalIgnoreCase))
                            If match IsNot Nothing Then
                                originalConfig = GetCurrentConfig(_context)
                                originalConfigLoaded = True
                                ApplyModelConfig(_context, match)
                                LastAlternateModel = config.SelectedModelKey
                            End If
                        End If
                    Catch
                        ' If model application fails, proceed with default — StartAutoPilotWithConfig
                        ' will capture whatever config is active at that point
                    End Try
                End If
            ElseIf config.UseSecondApi Then
                ' Secondary API without alternate model path — just ensure SecondAPI is active
                ' (the context should already have the secondary config from INI)
            End If

            SaveAutoPilotConfigToSettings(config)
            StartAutoPilotWithConfig(config)

        Catch ex As System.OperationCanceledException When HostWindowLifetimeToken.IsCancellationRequested
            Return
        Catch ex As System.Exception
            ' Auto-start is best-effort; do not block Outlook startup on failure
            RecordOptionalStartupNotice("AutoPilot could not start. " & ex.Message)
            Debug.WriteLine($"AutoPilot auto-start failed: {ex.Message}")
        End Try
    End Sub

End Class
