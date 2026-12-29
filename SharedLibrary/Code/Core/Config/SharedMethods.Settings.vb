' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: SharedMethods.Settings.vb
' Purpose:
'   Provides Windows Forms UI and helper methods to view and modify runtime configuration values stored
'   on `ISharedContext` and to persist configuration changes to disk and/or `My.Settings`.
'
' Architecture:
'   - Settings UI (curated subset):
'       `ShowSettingsWindow` builds a modal settings dialog dynamically from two dictionaries:
'         - `Settings`:     settingKey -> label template (may contain "{model}" and "{model2}")
'         - `SettingsTips`: settingKey -> tooltip text
'       The UI creates a control per key (TextBox or CheckBox) based on `IsBooleanSetting`,
'       supports model switching, and integrates update and helper install/remove actions.
'
'   - Import / download actions:
'       Supports loading provider settings, other settings, and sample files via `IniImportManager`
'       and refreshes UI/context on reload.
'
'   - Expert configuration UI (arbitrary variables):
'       `ShowExpertConfiguration` materializes a variable name/value dictionary from the current `ISharedContext`,
'       shows it via `ShowVariableConfigurationWindow`, then maps edited values back into `ISharedContext`.
'       `ShowVariableConfigurationWindow` displays an editable two-column grid and provides:
'         - Configuration Wizard access (`ConfigWizardEngine`)
'         - Editing of `.ini` and library files (`ShowTextFileEditor`)
'         - Import-from-source flow for INI updates
'
'   - In-memory configuration access:
'       `GetSettingValue` and `SetSettingValue` provide string-based mapping between UI setting keys and
'       concrete properties on `ISharedContext`. `SetSettingValue` performs parsing for numeric/Boolean keys
'       and updates derived context flags (`INI_PromptLib`, `Ignore`).
'
'   - Model switching:
'       `SwitchModels` swaps primary and secondary ("_2") configuration values directly on `ISharedContext`.
'
'   - Persisting configuration:
'       `UpdateAppConfig` rewrites configuration content using a read/transform/write approach:
'         1) Resolves the active `.ini` input file path using:
'              - Registry setting (`RegPath_IniPath`) and precedence (`RegPath_IniPrio`)
'              - Per-application default path (`GetDefaultINIPath(context.RDV)`)
'              - Word default path fallback (`GetDefaultINIPath("Word")`)
'         2) Reads the resolved `IniFilePath` and updates known keys from an `expectedKeys` dictionary.
'         3) Skips selected keys when their values equal defaults (`KeysToSkipWhenDefault`).
'         4) Persists a small, explicit subset of keys to `My.Settings` instead of the `.ini`
'            (`SaveToMySettings` / `pendingMySettings`).
'         5) Writes the updated configuration to a temporary file and replaces the local default `.ini`
'            (`DefaultPath`) by moving the temporary file into place.
'
'       `ResetLocalAppConfig` rewrites the per-application default `.ini` file to contain only a defined
'       set of keys, preserving comment/empty lines where encountered.
'
'       `GetActiveConfigFilePath` exposes the resolved active configuration file path using the same path
'       precedence rules used by `UpdateAppConfig`.
'
' External dependencies (within `SharedMethods` / SharedLibrary):
'   - Configuration bootstrap and persistence helpers: `InitializeConfig`, `GetDefaultINIPath`, `RemoveCR`,
'     registry helpers (`GetFromRegistry`, `RegPath_Base`, `RegPath_IniPath`, `RegPath_IniPrio`).
'   - UI helpers: `ShowCustomMessageBox`, `ShowCustomYesNoBox`, `ShowSelectionForm`, `ShowTextFileEditor`,
'     and related forms/modules.
'   - Update workflow integration: `UpdateHandler` (invoked from the settings UI when applicable).
' =============================================================================


Option Strict On
Option Explicit On

Imports System.Deployment.Application
Imports System.Drawing
Imports System.IO
Imports System.Net.Http
Imports System.Reflection.Emit
Imports System.Runtime.InteropServices
Imports System.Text
Imports System.Threading
Imports System.Windows.Forms
Imports Markdig.Extensions
Imports Microsoft.Office.Interop
Imports Microsoft.Office.Tools
Imports SharedLibrary.SharedLibrary.SharedContext

Namespace SharedLibrary

    Partial Public Class SharedMethods

        Public Shared Function ChatHistoryPeriod(days As System.Int32) As System.String
            Return days.ToString(System.Globalization.CultureInfo.InvariantCulture) & If(days = 1, " day", " days")
        End Function

        ' The host supplies the actual retention scope and owns the dialog, then
        ' rechecks the session before committing the choice or scheduling cleanup.
        Public Shared Function ChooseChatRetentionDays(current As System.Int32, title As System.String,
                description As System.String, affected As System.String) As System.Int32
            Dim answer As System.String = ShowCustomInputBox(description & " Default 3.", title, True,
                current.ToString(System.Globalization.CultureInfo.InvariantCulture))
            If System.String.IsNullOrWhiteSpace(answer) Then Return current
            Dim days As System.Int32
            If Not System.Int32.TryParse(answer.Trim(), System.Globalization.NumberStyles.None,
                    System.Globalization.CultureInfo.InvariantCulture, days) OrElse days < 1 Then
                ShowCustomMessageBox("Enter a positive whole number of days.")
                Return current
            End If
            If days < current AndAlso ShowCustomYesNoBox("Shorten the retention period and delete " & affected &
                    " aged " & ChatHistoryPeriod(days) & " or more?", "Shorten and delete", "Cancel") <> 1 Then Return current
            Return days
        End Function

        Public Shared Function ChatHistoryExpired(ticks As System.Int64, now As System.DateTime, days As System.Int32) As System.Boolean
            ' Divide the elapsed time so even a large valid day count cannot overflow.
            Return ticks > 0 AndAlso ticks <= now.Ticks AndAlso (now.Ticks - ticks) \ System.TimeSpan.TicksPerDay >= days
        End Function

        ''' <summary>
        ''' Shows a modal settings dialog that allows temporarily editing a subset of configuration values.
        ''' Values are read from and written to <paramref name="context"/> via <see cref="GetSettingValue"/> and
        ''' <see cref="SetSettingValue"/>.
        ''' </summary>
        ''' <param name="Settings">
        ''' Map of setting key to label text template. Templates may contain "{model}" and "{model2}" placeholders.
        ''' </param>
        ''' <param name="SettingsTips">Map of setting key to tooltip text.</param>
        ''' <param name="context">Shared context containing the current in-memory configuration values.</param>
        Public Shared Sub ShowSettingsWindow(Settings As Dictionary(Of String, String), SettingsTips As Dictionary(Of String, String), ByRef context As ISharedContext)
            ShowSettingsWithPreferences(Settings, SettingsTips, context, System.Array.Empty(Of System.String)(), Nothing, Nothing)
        End Sub

        Public Shared Sub ShowSettingsWindow(Settings As Dictionary(Of String, String), SettingsTips As Dictionary(Of String, String),
                ByRef context As ISharedContext, localTitle As System.String, localInitial As System.Boolean, persistLocal As System.Action(Of System.Boolean))

            If persistLocal Is Nothing Then
                ShowSettingsWindow(Settings, SettingsTips, context)
                Return
            End If
            ShowSettingsWithPreferences(Settings, SettingsTips, context, New System.String() {localTitle},
                Function() New System.Boolean() {localInitial},
                Sub(changes) persistLocal.Invoke(changes(0).Value))
        End Sub

        ' Read after configuration has loaded. A missing value in the callback
        ' means unchanged, so a host can keep inheriting its configured default.
        Public Shared Sub ShowSettingsWithPreferences(Settings As System.Collections.Generic.Dictionary(Of System.String, System.String),
                SettingsTips As System.Collections.Generic.Dictionary(Of System.String, System.String), ByRef context As ISharedContext,
                titles As System.String(), readValues As System.Func(Of System.Boolean()),
                saveChanges As System.Action(Of System.Nullable(Of System.Boolean)()))

            InitializeConfig(context, False, False)
            If context.INIloaded = False Then Return

            Dim settingsForm As New System.Windows.Forms.Form()
            settingsForm.Text = $"{AN} Settings"
            settingsForm.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
            settingsForm.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen
            settingsForm.MaximizeBox = False
            settingsForm.MinimizeBox = False
            settingsForm.ShowInTaskbar = False
            settingsForm.TopMost = True

            Global.SharedLibrary.SharedLibrary.SharedMethods.ApplyStandardDialogIcon(settingsForm)

            Dim standardFont As New System.Drawing.Font("Segoe UI", 9.0F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            settingsForm.Font = standardFont

            Dim descriptionLabel As New System.Windows.Forms.Label()
            descriptionLabel.Text = "You can temporarily change the following values (save to keep them):"
            descriptionLabel.AutoSize = True
            descriptionLabel.Location = New System.Drawing.Point(10, 20)
            settingsForm.Controls.Add(descriptionLabel)

            Dim labelControls As New Dictionary(Of String, System.Windows.Forms.Label)
            Dim settingControls As New Dictionary(Of String, System.Windows.Forms.Control)

            ' Display local preferences with the same labels, measurements and controls as context settings.
            Dim rows As New System.Collections.Generic.List(Of System.Collections.Generic.KeyValuePair(Of System.String, System.String))(Settings)
            Dim anchor As System.String = If(Settings.ContainsKey("ChunkOCR"), "ChunkOCR", "DictionarySegmentPrompt")
            Dim position As System.Int32 = rows.FindIndex(Function(row) row.Key = anchor)
            rows.Insert(If(position < 0, rows.Count, position + 1),
                New System.Collections.Generic.KeyValuePair(Of System.String, System.String)(WindowsOcrPreference, "Always use Windows OCR when available (local preference)"))
            Dim originalOcrPreference As System.Boolean = PreferWindowsOcr()
            Dim windowsOcrCheck As System.Windows.Forms.CheckBox = Nothing

            ' Keep host preferences out of the INI controls and submit all changes together.
            Dim initialValues As System.Boolean() = If(readValues Is Nothing, System.Array.Empty(Of System.Boolean)(), readValues.Invoke())
            If initialValues.Length <> titles.Length OrElse (titles.Length > 0 AndAlso saveChanges Is Nothing) Then
                Throw New System.ArgumentException("Incomplete local preference definition.")
            End If
            Dim localRows As New System.Collections.Generic.Dictionary(Of System.String, System.Int32)()
            Dim toggles As New System.Collections.Generic.List(Of System.Windows.Forms.CheckBox)()
            Dim menuIndex As System.Int32 = rows.FindIndex(Function(row) row.Key = "SimpleMenuOverride")
            For index As System.Int32 = 0 To titles.Length - 1
                Dim localKey As System.String = "HostLocalPreference" & index.ToString(System.Globalization.CultureInfo.InvariantCulture)
                localRows.Add(localKey, index)
                rows.Insert(menuIndex + 1 + index,
                    New System.Collections.Generic.KeyValuePair(Of System.String, System.String)(localKey, titles(index)))
            Next

            Dim maxLabelWidth As Integer = 0
            For Each setting In rows
                Dim textSize As System.Drawing.Size
                If context.INI_SecondAPI Then
                    textSize = TextRenderer.MeasureText(setting.Value.Replace("{model}", context.INI_Model).Replace("{model2}", context.INI_Model_2) & ":", standardFont)
                Else
                    textSize = TextRenderer.MeasureText(setting.Value.Replace("{model}", context.INI_Model).Replace("{model2}", "2nd model (none)") & ":", standardFont)
                End If
                maxLabelWidth = Math.Max(maxLabelWidth, textSize.Width)
            Next

            ' --- sizes / layout core ---
            Dim controlXOffset As Integer = maxLabelWidth + 20

            ' (1) Widen input fields a bit more
            Dim defaultControlWidth As Integer = 400

            Dim lineSpacing As Integer = CInt(TextRenderer.MeasureText("Sample", standardFont).Height * 1.5)

            ' (2) Scrollable panel with extra width padding to prevent horizontal scrollbar
            Dim scrollPanel As New Panel() With {
                .AutoScroll = True,
                .Location = New System.Drawing.Point(10, descriptionLabel.Bottom + 20),
                .Width = controlXOffset + defaultControlWidth + 10 + SystemInformation.VerticalScrollBarWidth + 8
            }
            settingsForm.Controls.Add(scrollPanel)

            Dim rowPadding As System.Int32 = System.Math.Max(2, standardFont.Height \ 8)
            Dim yPos As System.Int32 = 0
            For Each setting In rows
                Dim localIndex As System.Int32
                Dim isHostPreference As System.Boolean = localRows.TryGetValue(setting.Key, localIndex)
                Dim editor As System.Windows.Forms.Control
                Dim isLocalOcr As System.Boolean = (setting.Key = WindowsOcrPreference)
                Dim label As New System.Windows.Forms.Label()
                Dim ToolTip As New System.Windows.Forms.ToolTip()
                If context.INI_SecondAPI Then
                    label.Text = setting.Value.Replace("{model}", context.INI_Model).Replace("{model2}", context.INI_Model_2) & ":"
                Else
                    label.Text = setting.Value.Replace("{model}", context.INI_Model).Replace("{model2}", "2nd model (none)") & ":"
                End If
                label.AutoSize = True
                label.Font = standardFont
                scrollPanel.Controls.Add(label)
                Dim ToolTipText As System.String
                If isHostPreference Then
                    label.UseMnemonic = False
                    ToolTipText = "Your personal choice takes precedence over the administrator's default."
                Else
                    labelControls.Add(setting.Key, label)
                    ToolTipText = If(isLocalOcr,
                        "Use Windows OCR whenever available, including in unattended runs. Saved for this Windows user.",
                        SettingsTips(setting.Key))
                End If
                ToolTip.SetToolTip(label, ToolTipText)

                If isHostPreference OrElse isLocalOcr OrElse IsBooleanSetting(setting.Key) Then
                    Dim checkBox As New System.Windows.Forms.CheckBox With {.AutoSize = True}
                    If isHostPreference Then
                        toggles.Add(checkBox)
                        checkBox.Checked = initialValues(localIndex)
                    ElseIf isLocalOcr Then
                        windowsOcrCheck = checkBox
                        checkBox.Checked = originalOcrPreference
                    Else
                        checkBox.Checked = Boolean.Parse(GetSettingValue(setting.Key, context))
                        settingControls.Add(setting.Key, checkBox)
                    End If
                    editor = checkBox
                Else
                    Dim textBox As New System.Windows.Forms.TextBox()
                    textBox.Text = GetSettingValue(setting.Key, context)
                    textBox.Width = defaultControlWidth
                    settingControls.Add(setting.Key, textBox)
                    editor = textBox
                End If
                editor.Enabled = Not (setting.Key.Contains("_2") AndAlso Not context.INI_SecondAPI)
                scrollPanel.Controls.Add(editor)
                ToolTip.SetToolTip(editor, ToolTipText)

                ' Measure after parenting so the current font and DPI apply. Keep
                ' the entire first glyph inside the scrollable client rectangle.
                Dim labelHeight As System.Int32 = label.PreferredSize.Height
                Dim editorHeight As System.Int32 = editor.PreferredSize.Height
                Dim rowHeight As System.Int32 = System.Math.Max(lineSpacing, System.Math.Max(labelHeight, editorHeight) + 2 * rowPadding)
                label.Location = New System.Drawing.Point(0, yPos + (rowHeight - labelHeight) \ 2)
                editor.Location = New System.Drawing.Point(controlXOffset, yPos + (rowHeight - editorHeight) \ 2)
                yPos += rowHeight
            Next

            Dim saveLocalPreferences As System.Func(Of System.Boolean) =
                Function()
                    If toggles.Count > 0 Then
                        Dim changes(toggles.Count - 1) As System.Nullable(Of System.Boolean)
                        Dim changed As System.Boolean = False
                        For index As System.Int32 = 0 To toggles.Count - 1
                            If toggles(index).Checked = initialValues(index) Then Continue For
                            changes(index) = toggles(index).Checked
                            changed = True
                        Next
                        If changed Then
                            Try
                                saveChanges.Invoke(changes)
                                For index As System.Int32 = 0 To toggles.Count - 1
                                    If changes(index).HasValue Then initialValues(index) = changes(index).Value
                                Next
                            Catch ex As System.Exception
                                System.Diagnostics.Trace.WriteLine("Local preference: " & ex.GetType().Name)
                                Using SharedMethods.PushDialogOwner(settingsForm)
                                    ShowCustomMessageBox("Cannot save local preferences. Check your user settings.")
                                End Using
                                Return False
                            End Try
                        End If
                    End If
                    If windowsOcrCheck.Checked = originalOcrPreference Then Return True
                    Try
                        SaveWindowsOcrPreference(windowsOcrCheck.Checked)
                        originalOcrPreference = windowsOcrCheck.Checked
                        Return True
                    Catch ex As System.Exception
                        Using SharedMethods.PushDialogOwner(settingsForm)
                            ShowCustomMessageBox("The local Windows OCR preference could not be saved: " & ex.Message)
                        End Using
                        Return False
                    End Try
                End Function

            ' After populating:
            Dim contentHeight As Integer = yPos

            ' (3) Dynamic max height (up to 70% of working area minus space for buttons), fallback to previous if smaller)
            Dim workArea = Screen.FromPoint(Cursor.Position).WorkingArea
            Dim reservedBelow As Integer = 180   ' space for buttons + margins
            Dim dynamicCap As Integer = Math.Max(450, CInt(workArea.Height * 0.7) - reservedBelow) ' ensure at least a bit taller than old 400
            Dim maxPanelHeight As Integer = dynamicCap

            scrollPanel.Height = If(contentHeight > maxPanelHeight, maxPanelHeight, contentHeight)

            ' (4) Buttons below panel 

            ' Top of button row
            Dim topButtonYPos As Integer = scrollPanel.Bottom + 20
            ' Height of one button row (derived once, reused)
            Dim buttonRowHeight As Integer = TextRenderer.MeasureText("Sample", standardFont).Height + 10
            ' Dim buttonYPos As Integer = scrollPanel.Bottom + 20
            Dim buttonYPos As Integer = topButtonYPos + buttonRowHeight + 10

            Dim buttonSpacing As Integer = 10

            ' --- INI Importer Buttons -------------------------------------------------

            Dim getMoreStuffButton As New System.Windows.Forms.Button()
            getMoreStuffButton.Text = "Get More"
            Dim getMoreStuffSize As System.Drawing.Size = TextRenderer.MeasureText(getMoreStuffButton.Text, standardFont)
            getMoreStuffButton.Size = New System.Drawing.Size(getMoreStuffSize.Width + 20, getMoreStuffSize.Height + 10)
            getMoreStuffButton.Location = New System.Drawing.Point(10, topButtonYPos)
            settingsForm.Controls.Add(getMoreStuffButton)

            Dim getMoreStuffButtonToolTip As New System.Windows.Forms.ToolTip()
            getMoreStuffButtonToolTip.SetToolTip(
                    getMoreStuffButton,
                    $"Will open {GetMoreStuffURL} to show you additional AI models, Special Services and other settings you can load into your configuration."
                )

            Dim loadProviderSettingsButton As New System.Windows.Forms.Button()
            loadProviderSettingsButton.Text = "Get Model/Special Service"
            Dim loadProviderSettingsSize As System.Drawing.Size = TextRenderer.MeasureText(loadProviderSettingsButton.Text, standardFont)
            loadProviderSettingsButton.Size = New System.Drawing.Size(loadProviderSettingsSize.Width + 20, loadProviderSettingsSize.Height + 10)
            loadProviderSettingsButton.Location = New System.Drawing.Point(getMoreStuffButton.Right + buttonSpacing, topButtonYPos)
            settingsForm.Controls.Add(loadProviderSettingsButton)

            Dim loadProviderSettingsToolTip As New System.Windows.Forms.ToolTip()
            loadProviderSettingsToolTip.SetToolTip(
                    loadProviderSettingsButton,
                    $"Allows you to configure AI models and Special Services based on an URL (or file) you provide. See '{getMoreStuffButton.Text}' for URLs."
                )

            Dim loadOtherSettingsButton As New System.Windows.Forms.Button()
            loadOtherSettingsButton.Text = "Get Settings"
            Dim loadOtherSettingsSize As System.Drawing.Size = TextRenderer.MeasureText(loadOtherSettingsButton.Text, standardFont)
            loadOtherSettingsButton.Size = New System.Drawing.Size(loadOtherSettingsSize.Width + 20, loadOtherSettingsSize.Height + 10)
            loadOtherSettingsButton.Location = New System.Drawing.Point(loadProviderSettingsButton.Right + buttonSpacing, topButtonYPos)
            settingsForm.Controls.Add(loadOtherSettingsButton)

            Dim loadOtherSettingsToolTip As New System.Windows.Forms.ToolTip()
            loadOtherSettingsToolTip.SetToolTip(
                        loadOtherSettingsButton,
                        $"Allows you to add configuration settings for {AN} based on an URL (or file) you provide. See '{getMoreStuffButton.Text}' for URLs."
                    )

            Dim downloadSampleFilesButton As New System.Windows.Forms.Button()
            downloadSampleFilesButton.Text = "Get Sample Files"
            Dim downloadSampleFilesSize As System.Drawing.Size = TextRenderer.MeasureText(downloadSampleFilesButton.Text, standardFont)
            downloadSampleFilesButton.Size = New System.Drawing.Size(downloadSampleFilesSize.Width + 20, downloadSampleFilesSize.Height + 10)
            downloadSampleFilesButton.Location = New System.Drawing.Point(loadOtherSettingsButton.Right + buttonSpacing, topButtonYPos)
            settingsForm.Controls.Add(downloadSampleFilesButton)

            Dim downloadSampleFilesToolTip As New System.Windows.Forms.ToolTip()
            downloadSampleFilesToolTip.SetToolTip(
                            downloadSampleFilesButton,
                            $"Downloads from {AppsUrl} sample files you can use with {AN} and update your configuration, if necessary."
                        )


            Dim activeIniPath As String = GetActiveConfigFilePath(context)
            Dim canUseImportButtons As Boolean = IniImportManager.CanUseImportFeature(context, activeIniPath, "") AndAlso Not context.INI_NoLocalConfig
            If Not canUseImportButtons Then
                getMoreStuffButton.Enabled = False
                loadProviderSettingsButton.Enabled = False
                loadOtherSettingsButton.Enabled = False
                downloadSampleFilesButton.Enabled = False
            End If

            ' ------------------------------------------------------------------------

            Dim switchButton As New System.Windows.Forms.Button()
            switchButton.Text = "Switch Model"
            Dim switchButtonSize As System.Drawing.Size = TextRenderer.MeasureText(switchButton.Text, standardFont)
            switchButton.Size = New System.Drawing.Size(switchButtonSize.Width + 20, switchButtonSize.Height + 10)
            switchButton.Location = New System.Drawing.Point(10, buttonYPos)
            switchButton.Enabled = context.INI_SecondAPI
            settingsForm.Controls.Add(switchButton)

            Dim SwitchButtonToolTip As New System.Windows.Forms.ToolTip()
            SwitchButtonToolTip.SetToolTip(switchButton, "Will accept the current settings and switch the primary model with the secondary model.")

            Dim expertConfigButton As New System.Windows.Forms.Button()
            expertConfigButton.Text = "Expert Config"
            Dim expertButtonSize As System.Drawing.Size = TextRenderer.MeasureText(expertConfigButton.Text, standardFont)
            expertConfigButton.Size = New System.Drawing.Size(expertButtonSize.Width + 20, expertButtonSize.Height + 10)
            expertConfigButton.Location = New System.Drawing.Point(switchButton.Right + buttonSpacing, buttonYPos)
            settingsForm.Controls.Add(expertConfigButton)

            Dim expertConfigButtonToolTip As New System.Windows.Forms.ToolTip()
            If context.INI_NoLocalConfig Then
                ' With no local configuration enforced, Expert Config only makes sense when central-configuration access
                ' is configured (a 'CentralConfigClients' entry or a 'CentralConfigPW' password).
                expertConfigButton.Enabled = IsCentralConfigUnlockConfigured(context)
                expertConfigButtonToolTip.SetToolTip(expertConfigButton, $"Will allow you to enter into the Expert mode if you have the necessary permissions (parameters 'CentralConfigClients' or 'CentralConfigPW').")
            Else
                expertConfigButtonToolTip.SetToolTip(expertConfigButton, $"Will accept the current settings and in a separate window let you amend all configuration variables from '{AN2}.ini'.")
            End If

            Dim saveConfigButton As New System.Windows.Forms.Button()
            saveConfigButton.Text = "Save Config"
            Dim saveButtonSize As System.Drawing.Size = TextRenderer.MeasureText(saveConfigButton.Text, standardFont)
            saveConfigButton.Size = New System.Drawing.Size(saveButtonSize.Width + 20, saveButtonSize.Height + 10)
            saveConfigButton.Location = New System.Drawing.Point(expertConfigButton.Right + buttonSpacing, buttonYPos)
            settingsForm.Controls.Add(saveConfigButton)
            If context.INI_NoLocalConfig Then
                saveConfigButton.Enabled = False
            End If

            Dim saveConfigToolTip As New System.Windows.Forms.ToolTip()
            saveConfigToolTip.SetToolTip(saveConfigButton, $"Will save the current configuration to a local copy of '{AN2}.ini' (overwriting any existing such file).")

            Dim centralRegistrySource As String = GetConfigurationRegistryValue(RegPath_IniPath)
            Dim CentralConfigAvailable As Boolean = False
            If Not String.IsNullOrWhiteSpace(centralRegistrySource) Then
                If ConfigurationResourceLoader.ClassifyConfigurationSource(centralRegistrySource) = ConfigurationSourceKind.Https Then
                    CentralConfigAvailable = True
                Else
                    CentralConfigAvailable = System.IO.File.Exists(ResolveRegistryConfigurationSource(centralRegistrySource))
                End If
            End If
            Dim delLocalConfigButton As New System.Windows.Forms.Button()
            Dim LocalConfigAvailable As Boolean = System.IO.File.Exists(GetDefaultINIPath(context.RDV))
            If CentralConfigAvailable Then
                delLocalConfigButton.Text = "Give Up Local Config"
            Else
                delLocalConfigButton.Text = "Reset Optional Values"
            End If
            Dim delLocalButtonSize As System.Drawing.Size = TextRenderer.MeasureText(delLocalConfigButton.Text, standardFont)
            delLocalConfigButton.Size = New System.Drawing.Size(delLocalButtonSize.Width + 20, delLocalButtonSize.Height + 10)
            delLocalConfigButton.Location = New System.Drawing.Point(saveConfigButton.Right + buttonSpacing, buttonYPos)
            settingsForm.Controls.Add(delLocalConfigButton)
            Dim selectedConfiguration As PriorityConfiguration = Nothing
            If Not LocalConfigAvailable OrElse (priorityConfigurations.TryGetValue(context, selectedConfiguration) AndAlso Not selectedConfiguration.IsCentral) Then
                delLocalConfigButton.Enabled = False
            End If

            Dim delLocalConfigToolTip As New System.Windows.Forms.ToolTip()
            If CentralConfigAvailable Then
                If Left(context.RDV, 4) = "Word" Then
                    delLocalConfigToolTip.SetToolTip(delLocalConfigButton, $"This will deactivate the local configuration in '{AN2}.ini' (by renaming it to '.bak', overwriting any existing such file) and have the central configuration file applied going forward.")
                Else
                    delLocalConfigToolTip.SetToolTip(delLocalConfigButton, $"This will deactivate the local configuration in '{AN2}.ini' (by renaming it to '.bak', overwriting any existing such file), and have the configuration file of your 'Word' add-in (if available) and otherwise the central one applied going forward.")
                End If
            Else
                delLocalConfigToolTip.SetToolTip(delLocalConfigButton, $"This will reset all parameters that are not mandatory by removing them from your local configuration file '{AN2}.ini'. A copy will be saved beforehand to a timestamped '.bak' file.")
            End If

            Dim okButton As New System.Windows.Forms.Button()
            okButton.Text = "OK"
            Dim okButtonSize As System.Drawing.Size = TextRenderer.MeasureText(okButton.Text, standardFont)
            okButton.Size = New System.Drawing.Size(okButtonSize.Width + 20, okButtonSize.Height + 10)
            okButton.Location = New System.Drawing.Point(10, buttonYPos + 50)
            settingsForm.Controls.Add(okButton)

            Dim cancelButton As New System.Windows.Forms.Button()
            cancelButton.Text = "Cancel"
            Dim cancelButtonSize As System.Drawing.Size = TextRenderer.MeasureText(cancelButton.Text, standardFont)
            cancelButton.Size = New System.Drawing.Size(cancelButtonSize.Width + 20, cancelButtonSize.Height + 10)
            cancelButton.Location = New System.Drawing.Point(okButton.Right + buttonSpacing, buttonYPos + 50)
            settingsForm.Controls.Add(cancelButton)

            Dim aboutButton As New System.Windows.Forms.Button()
            aboutButton.Text = $"About {AN}"
            Dim aboutButtonSize As System.Drawing.Size = TextRenderer.MeasureText(aboutButton.Text, standardFont)
            aboutButton.Size = New System.Drawing.Size(aboutButtonSize.Width + 20, aboutButtonSize.Height + 10)
            aboutButton.Location = New System.Drawing.Point(cancelButton.Right + buttonSpacing, cancelButton.Top)
            settingsForm.Controls.Add(aboutButton)

            Dim RightSide As Integer = aboutButton.Right

            Dim updateButton As New System.Windows.Forms.Button()
            updateButton.Text = "Check for Updates"
            If Not String.IsNullOrWhiteSpace(context.INI_UpdatePath) Then
                updateButton.Text = "Do Local Update"
            End If
            Dim updateButtonSize As System.Drawing.Size = TextRenderer.MeasureText(updateButton.Text, standardFont)
            updateButton.Size = New System.Drawing.Size(updateButtonSize.Width + 20, updateButtonSize.Height + 10)
            updateButton.Location = New System.Drawing.Point(aboutButton.Right + buttonSpacing, cancelButton.Top)
            If ApplicationDeployment.IsNetworkDeployed OrElse Not String.IsNullOrWhiteSpace(context.INI_UpdatePath) OrElse (context.INI_UpdateIniSilentMode = 0 AndAlso context.INI_UpdateIni) Then
                settingsForm.Controls.Add(updateButton)
                RightSide = updateButton.Right
            End If

            Dim CapturedContext As ISharedContext = context
            Dim originalNoLocalConfigValue As Boolean = context.INI_NoLocalConfig
            Dim temporaryNoLocalConfigSessionUnlocked As Boolean = False
            Dim helperDownloadSessionUnlocked As Boolean = False

            Dim FilePath As String = ""
            Dim IsExcel As Boolean = True
            Dim helperSupported As Boolean = False
            If context.RDV.Contains("Word") Then
                FilePath = ExpandEnvironmentVariables(HelperPaths("Word"))
                IsExcel = False
                helperSupported = True
            ElseIf context.RDV.Contains("Excel") Then
                FilePath = ExpandEnvironmentVariables(HelperPaths("Excel"))
                helperSupported = True
            End If
            Debug.WriteLine("Filepath=" & FilePath)

            ' The Python Agent (used to execute Python scripts in agentic mode) is available for Word and Outlook.
            Dim pythonAgentSupported As Boolean = context.RDV.Contains("Word") OrElse context.RDV.Contains("Outlook")

            ' Determines the button caption based on which helpers are supported and already installed.
            Dim GetHelperButtonText As System.Func(Of String) =
                Function()
                    Dim helperName As String = If(IsExcel, "Excel Helper", "Word Helper")
                    If helperSupported AndAlso pythonAgentSupported Then
                        Return "Manage Helpers"
                    ElseIf pythonAgentSupported Then
                        Return If(IsPythonAgentInstalled(CapturedContext), "Handle Python Agent", "Install Python Agent")
                    Else
                        Return If(System.IO.File.Exists(FilePath), $"Remove {helperName}", $"Install {helperName}")
                    End If
                End Function

            Dim helperButton As New System.Windows.Forms.Button()
            If helperSupported OrElse pythonAgentSupported Then
                Dim helperInstalled As Boolean = helperSupported AndAlso System.IO.File.Exists(FilePath)
                Dim pythonInstalled As Boolean = pythonAgentSupported AndAlso IsPythonAgentInstalled(CapturedContext)

                helperButton.Text = GetHelperButtonText()

                ' Installing requires a download. When NoHelperDownload enforces central control and nothing is installed
                ' that could merely be removed, the button is only enabled if central-configuration access is configured
                ' (a 'CentralConfigClients' entry or a 'CentralConfigPW' password). On click, the same unlock as Expert
                ' Config is applied: explicitly allowed clients pass directly, otherwise the password is requested.
                If context.INI_NoHelperDownload AndAlso Not (helperInstalled OrElse pythonInstalled) Then
                    helperButton.Enabled = IsCentralConfigUnlockConfigured(CapturedContext)
                End If

                Dim HelperButtonSize As System.Drawing.Size = TextRenderer.MeasureText(helperButton.Text, standardFont)
                helperButton.Size = New System.Drawing.Size(HelperButtonSize.Width + 20, HelperButtonSize.Height + 10)
                helperButton.Location = New System.Drawing.Point(RightSide + buttonSpacing, cancelButton.Top)
                settingsForm.Controls.Add(helperButton)
            End If

            Dim updateNoLocalConfigDependentButtons As System.Action =
                Sub()
                    Dim canUseImportButtonsNow As Boolean = False

                    Try
                        Dim currentActiveIniPath As String = GetActiveConfigFilePath(CapturedContext)
                        canUseImportButtonsNow = IniImportManager.CanUseImportFeature(CapturedContext, currentActiveIniPath, "") AndAlso Not CapturedContext.INI_NoLocalConfig
                    Catch
                        canUseImportButtonsNow = False
                    End Try

                    getMoreStuffButton.Enabled = canUseImportButtonsNow
                    loadProviderSettingsButton.Enabled = canUseImportButtonsNow
                    loadOtherSettingsButton.Enabled = canUseImportButtonsNow
                    downloadSampleFilesButton.Enabled = canUseImportButtonsNow
                    saveConfigButton.Enabled = Not CapturedContext.INI_NoLocalConfig
                End Sub

            AddHandler getMoreStuffButton.Click, Sub(sender, e)
                                                     Try
                                                         System.Diagnostics.Process.Start(New System.Diagnostics.ProcessStartInfo With {
                                                                .FileName = GetMoreStuffURL,
                                                                .UseShellExecute = True
                                                            })
                                                     Catch ex As System.Exception
                                                         ShowCustomMessageBox($"Unable to open browser. Try opening {GetMoreStuffURL} on your own.")
                                                     End Try
                                                 End Sub

            AddHandler loadProviderSettingsButton.Click, Sub(sender, e)
                                                             If IniImportManager.RunInteractiveImportProvidersOnly(CapturedContext, settingsForm) Then
                                                                 Dim answer = ShowCustomYesNoBox("Your main configuration settings have changed. You need to reload them for them to become active. Proceed?", "Yes, reload", "No, load later")
                                                                 If answer = 1 Then
                                                                     ' Mark config as not loaded so InitializeConfig will re-read from disk
                                                                     CapturedContext.INIloaded = False
                                                                     ' Reload configuration from disk into memory
                                                                     InitializeConfig(CapturedContext, False, True)
                                                                     ' Refresh the UI with the newly loaded values
                                                                     RefreshFormValues(settingControls, labelControls, CapturedContext, Settings)
                                                                     switchButton.Enabled = CapturedContext.INI_SecondAPI
                                                                     CapturedContext.MenusAdded = False
                                                                 End If
                                                             End If
                                                         End Sub

            AddHandler loadOtherSettingsButton.Click, Sub(sender, e)
                                                          If IniImportManager.RunInteractiveImportOtherParameters(CapturedContext, settingsForm) Then
                                                              Dim answer = ShowCustomYesNoBox("Your main configuration settings have changed. You need to reload them for them to become active. Proceed?", "Yes, reload", "No, load later")
                                                              If answer = 1 Then
                                                                  ' Mark config as not loaded so InitializeConfig will re-read from disk
                                                                  CapturedContext.INIloaded = False
                                                                  ' Reload configuration from disk into memory
                                                                  InitializeConfig(CapturedContext, False, True)
                                                                  ' Refresh the UI with the newly loaded values
                                                                  RefreshFormValues(settingControls, labelControls, CapturedContext, Settings)
                                                                  switchButton.Enabled = CapturedContext.INI_SecondAPI
                                                                  CapturedContext.MenusAdded = False
                                                              End If
                                                          End If
                                                      End Sub

            AddHandler downloadSampleFilesButton.Click, Sub(sender, e)

                                                            If IniImportManager.RunDownloadSampleFiles(CapturedContext, settingsForm) Then
                                                                Dim answer = ShowCustomYesNoBox("Your main configuration settings have changed. You need to reload them for them to become active. Proceed?", "Yes, reload", "No, load later")
                                                                If answer = 1 Then
                                                                    ' Mark config as not loaded so InitializeConfig will re-read from disk
                                                                    CapturedContext.INIloaded = False
                                                                    ' Reload configuration from disk into memory
                                                                    InitializeConfig(CapturedContext, False, True)
                                                                    ' Refresh the UI with the newly loaded values
                                                                    RefreshFormValues(settingControls, labelControls, CapturedContext, Settings)
                                                                    switchButton.Enabled = CapturedContext.INI_SecondAPI
                                                                    CapturedContext.MenusAdded = False
                                                                End If
                                                            End If
                                                        End Sub

            AddHandler switchButton.Click, Sub(sender, e)
                                               If CapturedContext.INI_SecondAPI Then
                                                   For Each settingKey In settingControls.Keys
                                                       Dim control = settingControls(settingKey)
                                                       If TypeOf control Is System.Windows.Forms.TextBox Then
                                                           Dim textValue As String = DirectCast(control, System.Windows.Forms.TextBox).Text
                                                           SetSettingValue(settingKey, textValue, CapturedContext)
                                                       ElseIf TypeOf control Is System.Windows.Forms.CheckBox Then
                                                           Dim boolValue As Boolean = DirectCast(control, System.Windows.Forms.CheckBox).Checked
                                                           SetSettingValue(settingKey, boolValue.ToString(), CapturedContext)
                                                       Else
                                                           Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox($"Error in ShowSettingsWindow - unsupported control type for setting '{settingKey}' in ShowSettingsWindow (Switch).", "Error")
                                                       End If
                                                   Next
                                                   SwitchModels(CapturedContext)
                                                   RefreshFormValues(settingControls, labelControls, CapturedContext, Settings)
                                                   switchButton.Enabled = CapturedContext.INI_SecondAPI
                                               End If
                                               CapturedContext.MenusAdded = False
                                           End Sub

            AddHandler expertConfigButton.Click, Sub(sender, e)
                                                     For Each settingKey In settingControls.Keys
                                                         Dim control = settingControls(settingKey)
                                                         If TypeOf control Is System.Windows.Forms.TextBox Then
                                                             Dim textValue As String = DirectCast(control, System.Windows.Forms.TextBox).Text
                                                             SetSettingValue(settingKey, textValue, CapturedContext)
                                                         ElseIf TypeOf control Is System.Windows.Forms.CheckBox Then
                                                             Dim boolValue As Boolean = DirectCast(control, System.Windows.Forms.CheckBox).Checked
                                                             SetSettingValue(settingKey, boolValue.ToString(), CapturedContext)
                                                         Else
                                                             ShowCustomMessageBox($"Error in ShowSettingsWindow - unsupported control type for setting '{settingKey}' in ShowSettingsWindow (ExpertConfig).")
                                                         End If
                                                     Next

                                                     If CapturedContext.INI_NoLocalConfig AndAlso Not temporaryNoLocalConfigSessionUnlocked Then
                                                         If Not TryUnlockCentralConfig(CapturedContext, settingsForm, "Enter the central configuration password to open Expert Config:", "Expert Config") Then
                                                             Exit Sub
                                                         End If
                                                         temporaryNoLocalConfigSessionUnlocked = True
                                                         NoLocalConfigSessionUnlocked = True
                                                         expertConfigButtonToolTip.SetToolTip(expertConfigButton, $"Will accept the current settings and in a separate window let you amend all configuration variables from '{AN2}.ini'.")
                                                     End If

                                                     If temporaryNoLocalConfigSessionUnlocked Then
                                                         CapturedContext.INI_NoLocalConfig = False
                                                         updateNoLocalConfigDependentButtons()
                                                     End If

                                                     ShowExpertConfiguration(CapturedContext, settingsForm, temporaryNoLocalConfigSessionUnlocked, originalNoLocalConfigValue)

                                                     If temporaryNoLocalConfigSessionUnlocked Then
                                                         CapturedContext.INI_NoLocalConfig = False
                                                         updateNoLocalConfigDependentButtons()
                                                     End If

                                                     RefreshFormValues(settingControls, labelControls, CapturedContext, Settings)
                                                     switchButton.Enabled = CapturedContext.INI_SecondAPI
                                                     CapturedContext.MenusAdded = False
                                                 End Sub

            AddHandler saveConfigButton.Click, Sub(sender, e)
                                                   If Not saveLocalPreferences() Then Return
                                                   For Each settingKey In settingControls.Keys
                                                       Dim control = settingControls(settingKey)
                                                       If TypeOf control Is System.Windows.Forms.TextBox Then
                                                           Dim textValue As String = DirectCast(control, System.Windows.Forms.TextBox).Text
                                                           SetSettingValue(settingKey, textValue, CapturedContext)
                                                       ElseIf TypeOf control Is System.Windows.Forms.CheckBox Then
                                                           Dim boolValue As Boolean = DirectCast(control, System.Windows.Forms.CheckBox).Checked
                                                           SetSettingValue(settingKey, boolValue.ToString(), CapturedContext)
                                                       Else
                                                           Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox($"Error in ShowSettingsWindow - unsupported control type for setting '{settingKey}' in ShowSettingsWindow (Save).", "Error")
                                                       End If
                                                   Next

                                                   If temporaryNoLocalConfigSessionUnlocked Then
                                                       CapturedContext.INI_NoLocalConfig = originalNoLocalConfigValue
                                                   End If

                                                   UpdateAppConfig(CapturedContext)

                                                   If temporaryNoLocalConfigSessionUnlocked Then
                                                       CapturedContext.INI_NoLocalConfig = False
                                                       updateNoLocalConfigDependentButtons()
                                                   End If

                                                   ' Immediately apply the running background state without a restart
                                                   KnowledgeStoreIdleService.SetEnabled(CapturedContext.INI_KnowledgeStoreBackgroundIndexing)
                                                   SemanticArchiveMaintenanceProvider.ApplyCurrentSettings(CapturedContext)
                                                   SemanticArchivePermissionMaintenanceProvider.ApplyCurrentSettings()

                                                   CapturedContext.MenusAdded = False
                                               End Sub

            AddHandler delLocalConfigButton.Click, Sub(sender, e)
                                                       If CentralConfigAvailable Then
                                                           If ShowCustomYesNoBox($"Do you really want to deactivate your local configuration file? The file '{AN2}.ini' will be renamed to '.bak' overwriting any existing such file", "Yes", "No") = 1 Then
                                                               If RenameFileToBak(GetDefaultINIPath(CapturedContext.RDV)) Then
                                                                   ShowCustomMessageBox("Local configuration deactivated. The central configuration will be applied going forward.", "OK")
                                                                   InitializeConfig(CapturedContext, False, True)
                                                               End If
                                                           End If
                                                       Else
                                                           If ShowCustomYesNoBox($"Do you really want to reset your local configuration file by removing non-mandatory entries? The current configuration file '{AN2}.ini' will beforehand be saved to a timestamped '.bak' file.", "Yes", "No") = 1 Then
                                                               ResetLocalAppConfig(CapturedContext)
                                                           End If
                                                       End If
                                                       RefreshFormValues(settingControls, labelControls, CapturedContext, Settings)
                                                       switchButton.Enabled = CapturedContext.INI_SecondAPI
                                                       CapturedContext.MenusAdded = False
                                                   End Sub

            AddHandler helperButton.Click, Async Sub(sender, e)
                                               Dim performHelper As Boolean = False
                                               Dim performPython As Boolean = False

                                               ' When downloads are disabled (NoHelperDownload), require the same central-configuration unlock as Expert
                                               ' Config before managing helpers. The unlock is enforced whenever central-configuration access is actually
                                               ' configured (a 'CentralConfigClients' entry or a 'CentralConfigPW' password); if neither is configured, the
                                               ' button was only enabled to allow removal of an already-installed helper, so no prompt is shown.
                                               If CapturedContext.INI_NoHelperDownload AndAlso Not helperDownloadSessionUnlocked AndAlso IsCentralConfigUnlockConfigured(CapturedContext) Then
                                                   If Not TryUnlockCentralConfig(CapturedContext, settingsForm, "Enter the central configuration password to download and manage helpers:", "Manage Helpers") Then
                                                       Return
                                                   End If
                                                   helperDownloadSessionUnlocked = True
                                               End If

                                               If helperSupported AndAlso pythonAgentSupported Then
                                                   Dim helperName As String = If(IsExcel, "Excel Helper", "Word Helper")
                                                   Dim helperOption As String = If(System.IO.File.Exists(FilePath), $"Remove {helperName}", $"Install {helperName}")
                                                   Dim pythonOption As String = "Manage Python Agent"
                                                   Dim choice As String = ShowSelectionForm("Select the action you would like to perform:", $"{AN} Helpers", New String() {helperOption, pythonOption})
                                                   If String.IsNullOrEmpty(choice) OrElse choice = "ESC" Then Return
                                                   performHelper = (choice = helperOption)
                                                   performPython = (choice = pythonOption)
                                               ElseIf helperSupported Then
                                                   performHelper = True
                                               ElseIf pythonAgentSupported Then
                                                   performPython = True
                                               End If

                                               If performHelper Then
                                                   Await ProcessHelperInstallRemove(FilePath, IsExcel, CapturedContext)
                                               ElseIf performPython Then
                                                   Await ProcessPythonAgentInstallRemove(CapturedContext)
                                               End If

                                               helperButton.Text = GetHelperButtonText()
                                               Dim helperButtonSizeUpdated As System.Drawing.Size = TextRenderer.MeasureText(helperButton.Text, standardFont)
                                               helperButton.Size = New System.Drawing.Size(helperButtonSizeUpdated.Width + 20, helperButtonSizeUpdated.Height + 10)

                                               RefreshFormValues(settingControls, labelControls, CapturedContext, Settings)
                                               switchButton.Enabled = CapturedContext.INI_SecondAPI
                                               CapturedContext.MenusAdded = False
                                           End Sub

            AddHandler aboutButton.Click, Sub(sender, e)

                                              ShowAboutWindow(settingsForm, CapturedContext)
                                          End Sub

            If ApplicationDeployment.IsNetworkDeployed OrElse Not String.IsNullOrWhiteSpace(CapturedContext.INI_UpdatePath) OrElse (context.INI_UpdateIniSilentMode = 0 AndAlso context.INI_UpdateIni) Then
                AddHandler updateButton.Click,
                    Sub(sender, e)
                        Using dialogOwner As System.IDisposable = SharedMethods.PushDialogOwner(settingsForm)
                            Dim updater As New UpdateHandler()
                            updater.CheckAndInstallUpdates(CapturedContext.RDV, CapturedContext.INI_UpdatePath, CapturedContext, settingsForm)
                        End Using
                    End Sub
            End If

            AddHandler okButton.Click, Sub(sender, e)
                                           If Not saveLocalPreferences() Then Return

                                           Dim SaveToMySettings As New Dictionary(Of String, String) From {
                                                     {"DefaultPrefix", "DefaultPrefix"},
                                                     {"ReplaceText2Override", "ReplaceText2Override"},
                                                     {"RestrictedModelAccessCode", "RestrictedModelAccessCode"},
                                                     {"MarkupMethodWordOverride", "MarkupMethodWordOverride"},
                                                     {"MarkupMethodOutlookOverride", "MarkupMethodOutlookOverride"},
                                                     {"MarkupAuthor", "MarkupAuthor"},
                                                     {"KnowledgeStoreBackgroundIndexing", "EnableKBBackgroundIndexing"},
                                                     {"KnowledgeStoreBackgroundIndexingWindow", "KnowledgeStoreBackgroundIndexingWindow"},
                                                     {"FormulaInstruction", "FormulaInstruction"},
                                                     {"SimpleMenuOverride", "SimpleMenuOverride"}
                                                 }

                                           For Each settingKey In settingControls.Keys
                                               Dim control = settingControls(settingKey)
                                               If TypeOf control Is System.Windows.Forms.TextBox Then
                                                   Dim textValue As String = DirectCast(control, System.Windows.Forms.TextBox).Text
                                                   SetSettingValue(settingKey, textValue, CapturedContext)
                                               ElseIf TypeOf control Is System.Windows.Forms.CheckBox Then
                                                   Dim boolValue As Boolean = DirectCast(control, System.Windows.Forms.CheckBox).Checked
                                                   SetSettingValue(settingKey, boolValue.ToString(), CapturedContext)
                                               Else
                                                   Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox($"Error in ShowSettingsWindow - unsupported control type for setting '{settingKey}' in ShowSettingsWindow (OK).", "Error")
                                               End If
                                           Next

                                           ' Persist the current values of keys mapped to My.Settings (do not alter file persistence logic)
                                           If SaveToMySettings.Count > 0 Then
                                               For Each kvp In SaveToMySettings
                                                   Dim iniKey = kvp.Key
                                                   Dim mySettingsKey = kvp.Value
                                                   Dim currentValue As String = ""

                                                   If settingControls.ContainsKey(iniKey) Then
                                                       Dim ctrl = settingControls(iniKey)
                                                       If TypeOf ctrl Is System.Windows.Forms.TextBox Then
                                                           currentValue = DirectCast(ctrl, System.Windows.Forms.TextBox).Text
                                                       ElseIf TypeOf ctrl Is System.Windows.Forms.CheckBox Then
                                                           currentValue = DirectCast(ctrl, System.Windows.Forms.CheckBox).Checked.ToString()
                                                       Else
                                                           currentValue = GetSettingValue(iniKey, CapturedContext)
                                                       End If
                                                   Else
                                                       currentValue = GetSettingValue(iniKey, CapturedContext)
                                                   End If

                                                   Try
                                                       Dim isBool As Boolean
                                                       If Boolean.TryParse(currentValue, isBool) Then
                                                           My.Settings.Item(mySettingsKey) = isBool
                                                       ElseIf currentValue = "True" OrElse currentValue = "False" Then
                                                           My.Settings.Item(mySettingsKey) = CBool(currentValue)
                                                       Else
                                                           My.Settings.Item(mySettingsKey) = currentValue
                                                       End If
                                                   Catch
                                                       ' Ignore if the My.Settings entry does not exist
                                                   End Try
                                               Next
                                               Try
                                                   If settingControls.ContainsKey("SimpleMenuOverride") Then
                                                       My.Settings.Item("SimpleMenuOverrideIsSet") = True
                                                   End If
                                               Catch
                                                   ' Ignore if the My.Settings entry does not exist
                                               End Try

                                               Try
                                                   My.Settings.Save()
                                                   BackupSharedUserSettingsToRegistry()
                                               Catch
                                                   ' Ignore save errors silently
                                               End Try
                                           End If

                                           If temporaryNoLocalConfigSessionUnlocked Then
                                               CapturedContext.INI_NoLocalConfig = originalNoLocalConfigValue
                                           End If

                                           Try
                                               SemanticArchiveConfiguration.SavePendingUserSettings(CapturedContext)
                                           Catch ex As System.Exception
                                               Using SharedMethods.PushDialogOwner(settingsForm)
                                                   ShowCustomMessageBox("The Semantic Archive preferences could not be saved: " & ex.Message)
                                               End Using
                                               Return
                                           End Try

                                           ' Immediately apply the running background state without a restart
                                           KnowledgeStoreIdleService.SetEnabled(CapturedContext.INI_KnowledgeStoreBackgroundIndexing)
                                           SemanticArchiveMaintenanceProvider.ApplyCurrentSettings(CapturedContext)
                                           SemanticArchivePermissionMaintenanceProvider.ApplyCurrentSettings()

                                           CapturedContext.MenusAdded = False
                                           settingsForm.Close()
                                       End Sub

            AddHandler cancelButton.Click, Sub(sender, e)
                                               If temporaryNoLocalConfigSessionUnlocked Then
                                                   CapturedContext.INI_NoLocalConfig = originalNoLocalConfigValue
                                               End If
                                               settingsForm.Close()
                                           End Sub


            AddHandler settingsForm.FormClosed,
                Sub(sender As System.Object, e As System.Windows.Forms.FormClosedEventArgs)
                    Try
                        ' Switch/expert actions may have staged SA edits before the user cancels or closes this dialog.
                        SemanticArchiveConfiguration.DiscardPendingUserSettings(CapturedContext)
                    Catch ex As System.Exception
                        ' Pending writes have already been removed even when reloading user preferences fails.
                        System.Diagnostics.Trace.TraceError("Semantic Archive settings draft discarded; effective preferences could not be reloaded: " & ex.Message)
                    End Try
                End Sub

            ' (5) Recalculate final form size AFTER buttons are placed
            settingsForm.ClientSize = New System.Drawing.Size(
                scrollPanel.Left + scrollPanel.Width + 20,
                cancelButton.Bottom + 20
            )

            AddHandler settingsForm.Shown,
                Sub()
                    settingsForm.TopMost = True
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ForceDialogToForeground(settingsForm)
                    Global.SharedLibrary.SharedLibrary.SharedMethods.AttachForeignForegroundWatchdog(settingsForm)
                End Sub
            Dim __safeDialogOwner789 As System.Windows.Forms.IWin32Window = Global.SharedLibrary.SharedLibrary.SharedMethods.ResolveSameThreadDialogOwner()
            If __safeDialogOwner789 IsNot Nothing Then
                settingsForm.ShowDialog(__safeDialogOwner789)
            Else
                settingsForm.ShowDialog()
            End If

            If temporaryNoLocalConfigSessionUnlocked Then
                CapturedContext.INI_NoLocalConfig = originalNoLocalConfigValue
            End If
            NoLocalConfigSessionUnlocked = False
        End Sub

        ''' <summary>
        ''' Checks whether the current machine is allowed to launch the Configuration Wizard
        ''' based on the CentralConfigClients INI key (same pattern as IsClientAllowedToUpdate).
        ''' </summary>
        Public Shared Function IsClientAllowedToExpertConfig(context As ISharedContext) As Boolean
            Try
                Dim centralConfigClients As String = ""
                Try
                    centralConfigClients = GetSettingValue("CentralConfigClients", context)
                Catch
                    ' Key does not exist yet on context; treat as empty = allow all
                End Try

                If String.IsNullOrWhiteSpace(centralConfigClients) Then
                    ' Fall back: read directly from the active INI file
                    Try
                        Dim iniPath As String = GetActiveConfigFilePath(context)
                        If File.Exists(iniPath) Then
                            For Each line In File.ReadAllLines(iniPath)
                                Dim trimmed = line.Trim()
                                If trimmed.StartsWith("CentralConfigClients", StringComparison.OrdinalIgnoreCase) Then
                                    Dim parts = trimmed.Split({"="c}, 2)
                                    If parts.Length = 2 Then
                                        centralConfigClients = parts(1).Trim()
                                    End If
                                    Exit For
                                End If
                            Next
                        End If
                    Catch
                    End Try
                End If

                If String.IsNullOrWhiteSpace(centralConfigClients) Then
                    Return True
                End If

                Dim currentClient As String = GetCurrentClientIdentifier()
                If String.IsNullOrWhiteSpace(currentClient) Then
                    Return True
                End If

                Dim allowedClients = centralConfigClients.Split(","c).
                    Select(Function(c) c.Trim()).
                    Where(Function(c) Not String.IsNullOrWhiteSpace(c)).
                    ToList()

                If allowedClients.Count = 0 Then
                    Return True
                End If

                Return allowedClients.Any(Function(c) c.Equals(currentClient, StringComparison.OrdinalIgnoreCase))

            Catch
                Return True
            End Try
        End Function

        ''' <summary>
        ''' Indicates whether central resource (skill/agent) writing may be enabled. When local configuration is not
        ''' enforced (<c>INI_NoLocalConfig = False</c>) it is always allowed; otherwise it is only possible when central
        ''' access is configured via <c>CentralConfigClients</c> or <c>CentralConfigPW</c> (same rule as Expert Config).
        ''' </summary>
        Public Shared Function CanEnableCentralResourceWrites(context As ISharedContext) As Boolean
            If context Is Nothing Then Return True
            If Not context.INI_NoLocalConfig Then Return True
            Return IsCentralConfigUnlockConfigured(context)
        End Function

        ''' <summary>
        ''' Applies the central-configuration unlock before enabling central resource writes. When local configuration is
        ''' not enforced the unlock passes directly; otherwise an explicitly allowed client passes and any other client is
        ''' prompted for the configured <c>CentralConfigPW</c>. Mirrors the Expert Config / Manage Helpers unlock.
        ''' </summary>
        Public Shared Function TryUnlockCentralResourceWrites(context As ISharedContext, ownerForm As Form) As Boolean
            If context Is Nothing Then Return True
            If Not context.INI_NoLocalConfig Then Return True
            Return TryUnlockCentralConfig(context, ownerForm,
                                          "Enter the central configuration password to allow writing to the shared/central resource folder:",
                                          "Central Skill Authoring")
        End Function

        Private Shared Function ResolveCentralConfigPasswordForExpertConfig(context As ISharedContext) As String
            Dim password As String = RemoveCR(If(context.INI_CentralConfigPW, "")).Trim()

            If String.IsNullOrWhiteSpace(password) Then
                Return ""
            End If

            If Not String.IsNullOrWhiteSpace(context.Codebasis) Then
                password = RemoveCR(RealAPIKey(password, False, False, context)).Trim()
            End If

            Return password
        End Function

        ''' <summary>
        ''' Returns the configured <c>CentralConfigClients</c> value, reading it from the in-memory context first and
        ''' falling back to the active INI file. Returns an empty string when none is configured.
        ''' </summary>
        Private Shared Function GetConfiguredCentralConfigClients(context As ISharedContext) As String
            Dim centralConfigClients As String = ""
            Try
                centralConfigClients = GetSettingValue("CentralConfigClients", context)
            Catch
            End Try

            If String.IsNullOrWhiteSpace(centralConfigClients) Then
                Try
                    Dim iniPath As String = GetActiveConfigFilePath(context)
                    If File.Exists(iniPath) Then
                        For Each line In File.ReadAllLines(iniPath)
                            Dim trimmed = line.Trim()
                            If trimmed.StartsWith("CentralConfigClients", StringComparison.OrdinalIgnoreCase) Then
                                Dim parts = trimmed.Split({"="c}, 2)
                                If parts.Length = 2 Then
                                    centralConfigClients = parts(1).Trim()
                                End If
                                Exit For
                            End If
                        Next
                    End If
                Catch
                End Try
            End If

            Return If(centralConfigClients, "").Trim()
        End Function

        ''' <summary>
        ''' Determines whether the current client is explicitly listed in <c>CentralConfigClients</c>. Unlike
        ''' <see cref="IsClientAllowedToExpertConfig"/>, an empty client list is treated as "not authorized" so that a
        ''' password (when configured) is still required.
        ''' </summary>
        Private Shared Function IsClientExplicitlyAllowed(context As ISharedContext) As Boolean
            Dim centralConfigClients As String = GetConfiguredCentralConfigClients(context)
            If String.IsNullOrWhiteSpace(centralConfigClients) Then
                Return False
            End If

            Dim currentClient As String = GetCurrentClientIdentifier()
            If String.IsNullOrWhiteSpace(currentClient) Then
                Return False
            End If

            Dim allowedClients = centralConfigClients.Split(","c).
                Select(Function(c) c.Trim()).
                Where(Function(c) Not String.IsNullOrWhiteSpace(c)).
                ToList()

            Return allowedClients.Any(Function(c) c.Equals(currentClient, StringComparison.OrdinalIgnoreCase))
        End Function

        ''' <summary>
        ''' Indicates whether central-configuration access is configured at all, i.e. either a
        ''' <c>CentralConfigClients</c> entry or a <c>CentralConfigPW</c> password exists. Used to enable/disable the
        ''' Expert Config and Manage Helpers actions when local configuration or helper downloads are centrally enforced.
        ''' </summary>
        Private Shared Function IsCentralConfigUnlockConfigured(context As ISharedContext) As Boolean
            If Not String.IsNullOrWhiteSpace(GetConfiguredCentralConfigClients(context)) Then
                Return True
            End If

            Return Not String.IsNullOrWhiteSpace(ResolveCentralConfigPasswordForExpertConfig(context))
        End Function

        ''' <summary>
        ''' Applies the central-configuration unlock. Explicitly allowed clients pass directly; otherwise the configured
        ''' <c>CentralConfigPW</c> password is requested. When neither a client nor a password is configured, the action
        ''' is blocked. Shared by Expert Config and Manage Helpers.
        ''' </summary>
        ''' <param name="context">Shared context providing the central configuration settings.</param>
        ''' <param name="ownerForm">Owner form used for the password prompt.</param>
        ''' <param name="prompt">Prompt text shown in the password dialog.</param>
        ''' <param name="title">Title shown in the password dialog.</param>
        ''' <returns><c>True</c> if access is authorized; otherwise, <c>False</c>.</returns>
        Private Shared Function TryUnlockCentralConfig(context As ISharedContext, ownerForm As Form, prompt As String, title As String) As Boolean
            If IsClientExplicitlyAllowed(context) Then
                Return True
            End If

            Dim expectedPassword As String = ResolveCentralConfigPasswordForExpertConfig(context)
            If String.IsNullOrWhiteSpace(expectedPassword) Then
                ShowCustomMessageBox("This action is blocked because no central configuration password or client is configured (use parameters 'CentralConfigClients' or 'CentralConfigPW').")
                Return False
            End If

            Dim enteredPassword As String = ShowPasswordPrompt(ownerForm, prompt, title)
            If enteredPassword Is Nothing Then
                Return False
            End If

            If Not String.Equals(RemoveCR(enteredPassword).Trim(), expectedPassword, StringComparison.Ordinal) Then
                ShowCustomMessageBox("Incorrect password.")
                Return False
            End If

            Return True
        End Function

        Private Shared Function ShowPasswordPrompt(ownerForm As Form, prompt As String, title As String) As String
            Using passwordForm As New System.Windows.Forms.Form()
                Dim standardFont As New System.Drawing.Font("Segoe UI", 9.0F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim workArea As System.Drawing.Rectangle = Screen.FromPoint(Cursor.Position).WorkingArea
                Dim dialogWidth As Integer = Math.Min(Math.Max(220, CInt(workArea.Width * 0.15)), Math.Max(220, workArea.Width - 80))

                passwordForm.Text = title
                passwordForm.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
                passwordForm.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen
                passwordForm.MaximizeBox = False
                passwordForm.MinimizeBox = False
                passwordForm.ShowInTaskbar = False
                passwordForm.TopMost = True
                passwordForm.Font = standardFont
                passwordForm.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
                passwordForm.AutoSize = True
                passwordForm.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink

                Try
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ApplyStandardDialogIcon(passwordForm)
                Catch
                End Try

                Dim mainLayout As New System.Windows.Forms.TableLayoutPanel() With {
                    .Dock = System.Windows.Forms.DockStyle.Fill,
                    .AutoSize = True,
                    .AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink,
                    .ColumnCount = 1,
                    .RowCount = 3,
                    .Padding = New System.Windows.Forms.Padding(20),
                    .MaximumSize = New System.Drawing.Size(dialogWidth + 40, 0)
                }
                mainLayout.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100.0F))

                Dim promptLabel As New System.Windows.Forms.Label() With {
                    .Text = prompt,
                    .AutoSize = True,
                    .MaximumSize = New System.Drawing.Size(dialogWidth, 0),
                    .Margin = New System.Windows.Forms.Padding(0, 0, 0, 12)
                }
                mainLayout.Controls.Add(promptLabel, 0, 0)

                Dim passwordRow As New System.Windows.Forms.TableLayoutPanel() With {
                    .Dock = System.Windows.Forms.DockStyle.Top,
                    .AutoSize = True,
                    .AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink,
                    .ColumnCount = 2,
                    .RowCount = 1,
                    .Margin = New System.Windows.Forms.Padding(0)
                }
                passwordRow.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100.0F))
                passwordRow.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.AutoSize))

                Dim passwordTextBox As New System.Windows.Forms.TextBox() With {
                    .UseSystemPasswordChar = True,
                    .Anchor = System.Windows.Forms.AnchorStyles.Left Or System.Windows.Forms.AnchorStyles.Right,
                    .Margin = New System.Windows.Forms.Padding(0, 0, 10, 0),
                    .Width = Math.Max(260, dialogWidth - 90)
                }
                passwordRow.Controls.Add(passwordTextBox, 0, 0)

                Dim showPasswordCheckBox As New System.Windows.Forms.CheckBox() With {
                    .Text = "Show",
                    .AutoSize = True,
                    .Anchor = System.Windows.Forms.AnchorStyles.Left,
                    .Margin = New System.Windows.Forms.Padding(0, 2, 0, 0)
                }
                AddHandler showPasswordCheckBox.CheckedChanged,
                    Sub()
                        passwordTextBox.UseSystemPasswordChar = Not showPasswordCheckBox.Checked
                    End Sub
                passwordRow.Controls.Add(showPasswordCheckBox, 1, 0)

                mainLayout.Controls.Add(passwordRow, 0, 1)

                Dim buttonFlow As New System.Windows.Forms.FlowLayoutPanel() With {
                    .FlowDirection = System.Windows.Forms.FlowDirection.RightToLeft,
                    .Dock = System.Windows.Forms.DockStyle.Top,
                    .AutoSize = True,
                    .AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink,
                    .WrapContents = False,
                    .Margin = New System.Windows.Forms.Padding(0, 16, 0, 0)
                }

                Dim okButton As New System.Windows.Forms.Button() With {
                    .Text = "OK",
                    .AutoSize = True
                }

                Dim cancelButton As New System.Windows.Forms.Button() With {
                    .Text = "Cancel",
                    .AutoSize = True
                }

                AddHandler okButton.Click,
                    Sub()
                        passwordForm.DialogResult = System.Windows.Forms.DialogResult.OK
                        passwordForm.Close()
                    End Sub

                AddHandler cancelButton.Click,
                    Sub()
                        passwordForm.DialogResult = System.Windows.Forms.DialogResult.Cancel
                        passwordForm.Close()
                    End Sub

                buttonFlow.Controls.Add(cancelButton)
                buttonFlow.Controls.Add(okButton)
                mainLayout.Controls.Add(buttonFlow, 0, 2)

                passwordForm.AcceptButton = okButton
                passwordForm.CancelButton = cancelButton
                passwordForm.Controls.Add(mainLayout)

                ' Inspect and same-thread filter the caller-supplied owner before using it as a
                ' modal owner. A foreign (cross-thread/cross-process) owner would be disabled by
                ' ShowDialog and never re-enabled, deadlocking that host. InspectDialogOwner logs
                ' the attempt; IfOwnerOnCurrentThread rejects a cross-thread owner so we fall back
                ' to an ownerless dialog instead of deadlocking.
                Dim effectiveOwner As System.Windows.Forms.IWin32Window = ownerForm
                If effectiveOwner IsNot Nothing Then
                    OfficeWindowWatchdog.InspectDialogOwner(effectiveOwner, "ShowPasswordPrompt", "ShowPasswordPrompt")
                    effectiveOwner = IfOwnerOnCurrentThread(effectiveOwner)
                End If

                Dim result As System.Windows.Forms.DialogResult
                If effectiveOwner IsNot Nothing Then
                    result = passwordForm.ShowDialog(effectiveOwner)
                Else
                    result = passwordForm.ShowDialog()
                End If

                If result = System.Windows.Forms.DialogResult.OK Then
                    Return passwordTextBox.Text
                End If

                Return Nothing
            End Using
        End Function

        ''' <summary>
        ''' Unloads an Excel COM add-in from the currently running Excel instance (if available).
        ''' If no running Excel instance exists, a new hidden instance is created and used.
        ''' </summary>
        ''' <param name="addinName">
        ''' Substring matched (case-insensitively) against <see cref="Excel.AddIn.FullName"/> to select the add-in.
        ''' </param>
        Public Shared Sub UnloadExcelAddin(addinName As String)
            Dim excelApp As Excel.Application = Nothing
            Dim foundAddin As Boolean = False
            Try
                ' Start or get running instance of Excel
                excelApp = TryCast(System.Runtime.InteropServices.Marshal.GetActiveObject("Excel.Application"), Excel.Application)
                If excelApp Is Nothing Then
                    excelApp = New Excel.Application()
                    excelApp.Visible = False
                End If

                For Each addin As Excel.AddIn In excelApp.AddIns2
                    Try
                        If addin.FullName.ToLower().Contains(addinName.ToLower()) Then
                            Debug.WriteLine("Unloading add-in: " & addin.FullName)
                            addin.Installed = False  ' Unload the add-in
                            foundAddin = True
                            Exit For
                        End If
                    Finally
                        ' Release each AddIn COM object
                        Marshal.ReleaseComObject(addin)
                    End Try
                Next

                If foundAddin Then
                    GC.Collect()
                    GC.WaitForPendingFinalizers()
                    Debug.WriteLine("Waiting for Excel to release file lock...")
                    Thread.Sleep(1000)
                End If

            Catch ex As Exception
                Debug.WriteLine("Error unloading Excel add-In: " & ex.Message)
            Finally
                If excelApp IsNot Nothing Then
                    Marshal.ReleaseComObject(excelApp)
                    excelApp = Nothing
                End If
            End Try
        End Sub

        ''' <summary>
        ''' Unloads a Word COM add-in from the currently running Word instance (if available).
        ''' </summary>
        ''' <param name="addInName">
        ''' Add-in name matched (case-insensitively) against <see cref="Microsoft.Office.Interop.Word.AddIn.Name"/>.
        ''' </param>
        Public Shared Sub UnloadWordAddin(addInName As String)
            Try
                ' Attempt to get the active (running) Word Application instance.
                Dim wordApp As Microsoft.Office.Interop.Word.Application = CType(Marshal.GetActiveObject("Word.Application"), Microsoft.Office.Interop.Word.Application)

                ' Iterate through all loaded AddIns in Word.
                For Each addIn As Microsoft.Office.Interop.Word.AddIn In wordApp.AddIns
                    ' Compare names in a case-insensitive manner (if desired).
                    Debug.WriteLine("Addin: " & addIn.Name)
                    If addIn.Name.Equals(addInName, StringComparison.OrdinalIgnoreCase) Then
                        ' Unload the add-in from the current Word session.
                        addIn.Installed = False
                        addIn.Delete()
                        Debug.WriteLine("Deleted!")
                        Exit For
                    End If
                Next

            Catch ex As System.Exception
                Debug.WriteLine("Error unloading Word add-in: " & ex.Message)
            End Try
        End Sub

        ''' <summary>
        ''' Returns the resolved Python Agent executable path (first segment of <c>PythonAgentPath</c>, environment expanded).
        ''' </summary>
        Private Shared Function GetPythonAgentExePath(context As ISharedContext) As String
            Dim raw As String = If(context.INI_PythonAgentPath, "")
            If String.IsNullOrWhiteSpace(raw) Then Return ""
            Dim firstSegment As String = raw.Split(";"c)(0).Trim()
            If String.IsNullOrWhiteSpace(firstSegment) Then Return ""
            Return ExpandEnvironmentVariables(firstSegment)
        End Function

        ''' <summary>
        ''' Returns the directory that currently hosts the Python Agent executable, or an empty string if none is configured.
        ''' </summary>
        Private Shared Function GetPythonAgentDirectory(context As ISharedContext) As String
            Dim exePath As String = GetPythonAgentExePath(context)
            If String.IsNullOrEmpty(exePath) Then Return ""
            Try
                Return System.IO.Path.GetDirectoryName(exePath)
            Catch
                Return ""
            End Try
        End Function

        ''' <summary>
        ''' Indicates whether the Python Agent executable configured in <c>PythonAgentPath</c> currently exists on disk.
        ''' </summary>
        Public Shared Function IsPythonAgentInstalled(context As ISharedContext) As Boolean
            Dim exePath As String = GetPythonAgentExePath(context)
            Return Not String.IsNullOrEmpty(exePath) AndAlso System.IO.File.Exists(exePath)
        End Function

        ''' <summary>
        ''' Sets or removes the <c>PythonAgentPath</c> entry in the active configuration file via
        ''' <see cref="ConfigWizardEngine"/> (which creates a timestamped backup), then refreshes the
        ''' in-memory configuration.
        ''' </summary>
        Private Shared Sub WritePythonAgentPathToIni(context As ISharedContext, value As String)
            Try
                Dim iniPath As String = GetWritableLocalConfigPath(context)

                If String.IsNullOrEmpty(value) Then
                    ConfigWizardEngine.RemoveIniValues(iniPath, New String() {"PythonAgentPath"})
                Else
                    Dim edits As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase) From {
                        {"PythonAgentPath", value}
                    }
                    ConfigWizardEngine.WriteIniValues(iniPath, edits)
                End If

                context.INI_PythonAgentPath = If(value, "")
                context.INIloaded = False
                InitializeConfig(context, False, True)
            Catch ex As System.Exception
                ShowCustomMessageBox($"Error updating the configuration file with the Python Agent path: {ex.Message}")
            End Try
        End Sub

        ''' <summary>
        ''' Installs or removes the VBA helper (Word/Excel) depending on whether it is currently present on disk.
        ''' </summary>
        Private Shared Async Function ProcessHelperInstallRemove(FilePath As String, IsExcel As Boolean, context As ISharedContext) As System.Threading.Tasks.Task
            If System.IO.File.Exists(FilePath) Then
                If ShowCustomYesNoBox($"Do you really want to remove the helper file '{FilePath}' from your system? It will be unloaded and deleted. You can re-install it later.", "Yes", "No") = 1 Then
                    If IsExcel Then UnloadExcelAddin(ExcelHelper) Else UnloadWordAddin(WordHelper)
                    Try
                        System.IO.File.Delete(FilePath)
                    Catch ex As System.Exception
                    End Try
                    If System.IO.File.Exists(FilePath) Then
                        ShowCustomMessageBox($"The helper file could not be deleted. Try to manually delete the file '{FilePath}' after having closed the application.")
                    Else
                        ShowCustomMessageBox("The helper file was successfully deleted.")
                        context.MenusAdded = False
                        RemoveMenu = True
                    End If
                End If
            Else
                If ShowCustomYesNoBox($"Do you really want to download the helper file from {AppsUrl} and have it installed to '{FilePath}'? Next time you start the application, it will be automatically loaded.", "Yes", "No") = 1 Then
                    Dim DownloadUrl As String = If(IsExcel, ExcelHelperUrl, WordHelperUrl)
                    Try
                        Using client As New System.Net.Http.HttpClient(New System.Net.Http.HttpClientHandler() With {.AllowAutoRedirect = False})
                            client.Timeout = TimeSpan.FromMinutes(10)
                            client.DefaultRequestHeaders.AcceptEncoding.Clear()
                            Using response As HttpResponseMessage = Await client.GetAsync(DownloadUrl, HttpCompletionOption.ResponseHeadersRead)
                                response.EnsureSuccessStatusCode()
                                Using fileStream As FileStream = New FileStream(FilePath, FileMode.Create, FileAccess.Write, FileShare.None)
                                    Using httpStream As Stream = Await response.Content.ReadAsStreamAsync()
                                        Dim buffer(8192) As Byte
                                        Dim bytesRead As Integer
                                        Do
                                            bytesRead = Await httpStream.ReadAsync(buffer, 0, buffer.Length)
                                            If bytesRead = 0 Then Exit Do
                                            Await fileStream.WriteAsync(buffer, 0, bytesRead)
                                        Loop
                                    End Using
                                End Using
                            End Using
                        End Using
                        ShowCustomMessageBox($"Download to '{FilePath}' completed. You must restart the application for it to be loaded.")
                    Catch ex As System.Exception
                        ShowCustomMessageBox($"Error when downloading from '{DownloadUrl}' to '{FilePath}'. You may have to download and install the helper file manually.")
                    End Try
                End If
            End If
        End Function

        ''' <summary>
        ''' Presents the Python Agent management sub-menu (install/update/remove/release notes) and dispatches the
        ''' selected action. Install downloads and extracts the ZIP package into a user-chosen directory (default
        ''' <c>%APPDATA%\Microsoft\Word</c>) and sets <c>PythonAgentPath</c> to the extracted executable followed by the
        ''' signer marker (stored with the unexpanded environment variable). Update downloads the latest version and
        ''' overwrites the existing files without changing the configuration. Remove deletes the deployed files and the
        ''' INI entry. Release notes are downloaded and shown in the internal text editor.
        ''' </summary>
        Private Shared Async Function ProcessPythonAgentInstallRemove(context As ISharedContext) As System.Threading.Tasks.Task
            Dim installed As Boolean = IsPythonAgentInstalled(context)

            Const installOption As String = "Install Python Agent"
            Const updateOption As String = "Update Python Agent (keep configuration)"
            Const removeOption As String = "Remove Python Agent"
            Const versionOption As String = "Show Python Agent Version / Protocol"
            Const releaseNotesOption As String = "Show Current Release Notes (online)"

            Dim options As New List(Of String)()
            If installed Then
                options.Add(updateOption)
                options.Add(removeOption)
                options.Add(versionOption)
            Else
                options.Add(installOption)
            End If
            options.Add(releaseNotesOption)

            Dim choice As String = ShowSelectionForm("Select the Python Agent action you would like to perform:", $"{AN} Python Agent", options)
            If String.IsNullOrEmpty(choice) OrElse choice = "ESC" Then Return

            If choice = installOption Then
                Await InstallOrUpdatePythonAgent(context, False)
            ElseIf choice = updateOption Then
                Await InstallOrUpdatePythonAgent(context, True)
            ElseIf choice = removeOption Then
                RemovePythonAgent(context)
            ElseIf choice = versionOption Then
                ShowPythonAgentVersionInfo(context)
            ElseIf choice = releaseNotesOption Then
                Await ShowPythonAgentReleaseNotes()
            End If
        End Function

        ''' <summary>
        ''' Queries the installed Python Agent for its semantic version and shows it alongside the minimum
        ''' required and minimum recommended version and protocol values. Protocol compatibility itself is
        ''' enforced separately through the request/response contract; only the required and recommended
        ''' protocol minimums are shown here for reference.
        ''' </summary>
        Private Shared Sub ShowPythonAgentVersionInfo(context As ISharedContext)
            Dim exePath As String = GetPythonAgentExePath(context)
            If String.IsNullOrEmpty(exePath) OrElse Not System.IO.File.Exists(exePath) Then
                ShowCustomMessageBox("The Python Agent is not installed or its configured path could not be found.")
                Return
            End If

            Dim status As Agents.PythonAgentVersionStatus = Agents.PythonExecuteToolCore.QueryVersionStatus(exePath)

            Dim message As New System.Text.StringBuilder()
            If status.Succeeded Then
                message.AppendLine($"Installed version: {status.Version}")
            Else
                message.AppendLine("The installed version could not be determined.")
                If Not String.IsNullOrWhiteSpace(status.ErrorMessage) Then
                    message.AppendLine(status.ErrorMessage)
                End If
            End If
            message.AppendLine()
            message.AppendLine($"Minimum required version: {PythonAgentMinRequiredVersion} (protocol {PythonAgentMinRequiredProtocolVersion})")
            message.AppendLine($"Minimum recommended version: {PythonAgentMinRecommendedVersion} (protocol {PythonAgentMinRecommendedProtocolVersion})")

            If status.Succeeded Then
                message.AppendLine()
                If Not status.MeetsRequired Then
                    message.AppendLine("This version is below the minimum required. The Python Agent will not be available until it is updated.")
                ElseIf Not status.MeetsRecommended Then
                    message.AppendLine("This version works, but an update to the recommended version is advisable.")
                Else
                    message.AppendLine("This version meets the recommended requirements.")
                End If
            End If

            ShowCustomMessageBox(message.ToString().TrimEnd())
        End Sub

        ''' <summary>
        ''' Downloads and installs (or updates) the Python Agent. On install, the user chooses the target directory
        ''' (default <c>%APPDATA%\Microsoft\Word</c>) and the configuration is updated. On update, the existing directory
        ''' is reused, the files are overwritten and the configuration is left unchanged. A progress splash reports the
        ''' individual steps (download, extract, copy).
        ''' </summary>
        Private Shared Async Function InstallOrUpdatePythonAgent(context As ISharedContext, isUpdate As Boolean) As System.Threading.Tasks.Task
            Dim targetDir As String

            If isUpdate Then
                targetDir = GetPythonAgentDirectory(context)
                If String.IsNullOrWhiteSpace(targetDir) Then targetDir = ExpandEnvironmentVariables(PythonAgentDefaultDir)
                If ShowCustomYesNoBox($"Do you really want to update the {AN} Python Agent in '{targetDir}' by downloading the latest version from {PythonAgentUrl} and overwriting the existing files? Your configuration ('PythonAgentPath') will not be changed.", "Yes", "No") <> 1 Then Return
            Else
                targetDir = ExpandEnvironmentVariables(PythonAgentDefaultDir)
                Using dlg As New FolderBrowserDialog()
                    dlg.Description = "Select the folder into which the Python Agent should be installed (Cancel to use the default location)."
                    dlg.ShowNewFolderButton = True
                    Try
                        If System.IO.Directory.Exists(targetDir) Then dlg.SelectedPath = targetDir
                    Catch
                    End Try
                    Dim __safeDialogOwner1433 As System.Windows.Forms.IWin32Window = Global.SharedLibrary.SharedLibrary.SharedMethods.ResolveSameThreadDialogOwner()
                    If If(__safeDialogOwner1433 IsNot Nothing, dlg.ShowDialog(__safeDialogOwner1433), dlg.ShowDialog()) = DialogResult.OK AndAlso Not String.IsNullOrWhiteSpace(dlg.SelectedPath) Then
                        targetDir = dlg.SelectedPath
                    End If
                End Using

                If ShowCustomYesNoBox($"Do you really want to download the {AN} Python Agent from {PythonAgentUrl} and install it to '{targetDir}'? It is used to execute Python scripts in agentic mode.", "Yes", "No") <> 1 Then Return
            End If

            Dim extractedExe As String = Await DownloadAndExtractPythonAgent(targetDir)

            If String.IsNullOrEmpty(extractedExe) OrElse Not System.IO.File.Exists(extractedExe) Then
                Dim actionWord As String = If(isUpdate, "updated", "installed")
                ShowCustomMessageBox($"The Python Agent could not be {actionWord}. Either '{PythonAgentExe}' was not found in the downloaded package, or its signature could not be verified. See any preceding message for details.")
                Return
            End If

            If isUpdate Then
                ShowCustomMessageBox($"The Python Agent in '{targetDir}' was successfully updated to the latest version and its signature was verified as signed by '{PythonAgentSigner}'. Your configuration was left unchanged. You must restart the application for the update to become active.")
            Else
                Dim storableExe As String = System.IO.Path.Combine(ConvertToIniStorablePath(targetDir), System.IO.Path.GetFileName(extractedExe))
                Dim packedValue As String = $"{storableExe}; signer={PythonAgentSigner}"
                WritePythonAgentPathToIni(context, packedValue)
                ShowCustomMessageBox($"The Python Agent was successfully installed to '{targetDir}' and its signature was verified as signed by '{PythonAgentSigner}'. Your configuration was updated. You must restart the application for it to become active.")
            End If
        End Function

        ''' <summary>
        ''' Downloads the Python Agent ZIP package, extracts it and flattens all files into <paramref name="targetDir"/>,
        ''' reporting the individual steps through the shared progress splash. Returns the full (environment-expanded)
        ''' path to the extracted executable, or an empty string on failure.
        ''' </summary>
        Private Shared Async Function DownloadAndExtractPythonAgent(targetDir As String) As System.Threading.Tasks.Task(Of String)
            Dim extractedExe As String = ""
            Dim tempZip As String = System.IO.Path.Combine(System.IO.Path.GetTempPath(), $"{AN2}-pythonagent-{System.Guid.NewGuid().ToString("N")}.zip")
            Dim tempExtractDir As String = System.IO.Path.Combine(System.IO.Path.GetTempPath(), $"{AN2}-pythonagent-extract-{System.Guid.NewGuid().ToString("N")}")
            Dim downloadOk As Boolean = False

            ProgressBarModule.CancelOperation = False
            ProgressBarModule.GlobalProgressMax = 4
            ProgressBarModule.GlobalProgressValue = 0
            ProgressBarModule.GlobalProgressLabel = "Downloading the Python Agent..."
            ShowProgressBarInSeparateThread($"{AN} Python Agent", "Downloading the Python Agent...")

            Try
                If Not System.IO.Directory.Exists(targetDir) Then System.IO.Directory.CreateDirectory(targetDir)

                Using client As New System.Net.Http.HttpClient(New System.Net.Http.HttpClientHandler() With {.AllowAutoRedirect = False})
                    client.Timeout = TimeSpan.FromMinutes(10)
                    client.DefaultRequestHeaders.AcceptEncoding.Clear()
                    Using response As HttpResponseMessage = Await client.GetAsync(PythonAgentUrl, HttpCompletionOption.ResponseHeadersRead)
                        response.EnsureSuccessStatusCode()
                        Using fileStream As FileStream = New FileStream(tempZip, FileMode.Create, FileAccess.Write, FileShare.None)
                            Using httpStream As Stream = Await response.Content.ReadAsStreamAsync()
                                Dim buffer(8192) As Byte
                                Dim bytesRead As Integer
                                Do
                                    bytesRead = Await httpStream.ReadAsync(buffer, 0, buffer.Length)
                                    If bytesRead = 0 Then Exit Do
                                    Await fileStream.WriteAsync(buffer, 0, bytesRead)
                                Loop
                            End Using
                        End Using
                    End Using
                End Using
                downloadOk = True
            Catch ex As System.Exception
                ShowCustomMessageBox($"Error when downloading the Python Agent from '{PythonAgentUrl}'. You may have to download and install it manually.")
            End Try

            If downloadOk Then
                ProgressBarModule.GlobalProgressValue = 1
                ProgressBarModule.GlobalProgressLabel = "Extracting the Python Agent..."
                Try
                    System.IO.Compression.ZipFile.ExtractToDirectory(tempZip, tempExtractDir)

                    ProgressBarModule.GlobalProgressValue = 2
                    ProgressBarModule.GlobalProgressLabel = "Copying the Python Agent files..."

                    ' Flatten all extracted files into the target directory (the package files all belong in the same folder).
                    For Each sourceFile As String In System.IO.Directory.GetFiles(tempExtractDir, "*.*", System.IO.SearchOption.AllDirectories)
                        Dim fileName As String = System.IO.Path.GetFileName(sourceFile)
                        Dim destPath As String = System.IO.Path.Combine(targetDir, fileName)
                        System.IO.File.Copy(sourceFile, destPath, True)
                        If fileName.Equals(PythonAgentExe, StringComparison.OrdinalIgnoreCase) Then
                            extractedExe = destPath
                        End If
                    Next
                Catch ex As System.Exception
                    ShowCustomMessageBox($"Error when extracting the Python Agent to '{targetDir}': {ex.Message}")
                End Try
            End If

            Try
                If System.IO.File.Exists(tempZip) Then System.IO.File.Delete(tempZip)
            Catch
            End Try
            Try
                If System.IO.Directory.Exists(tempExtractDir) Then System.IO.Directory.Delete(tempExtractDir, True)
            Catch
            End Try

            If String.IsNullOrEmpty(extractedExe) Then
                Dim candidate As String = System.IO.Path.Combine(targetDir, PythonAgentExe)
                If System.IO.File.Exists(candidate) Then extractedExe = candidate
            End If

            ' Verify the Authenticode signature and expected signer of the extracted executable
            ' using the same trust check that the Python Agent runtime applies at execution time.
            If Not String.IsNullOrEmpty(extractedExe) AndAlso System.IO.File.Exists(extractedExe) Then
                ProgressBarModule.GlobalProgressValue = 3
                ProgressBarModule.GlobalProgressLabel = "Verifying the Python Agent signature..."
                If Not VerifyPythonAgentSigner(extractedExe) Then
                    ' Signer or Authenticode trust check failed: remove the untrusted executable.
                    Try
                        System.IO.File.Delete(extractedExe)
                    Catch
                    End Try
                    extractedExe = ""
                End If
            End If

            ProgressBarModule.GlobalProgressValue = 4
            ProgressBarModule.GlobalProgressLabel = "Finished."

            ' Briefly leave the completed progress visible before the splash closes.
            Await System.Threading.Tasks.Task.Delay(1000)

            ProgressBarModule.CancelOperation = True

            Return extractedExe
        End Function

        ''' <summary>
        ''' Verifies that the extracted Python Agent executable has a valid Authenticode signature and that its signer
        ''' organization matches <see cref="PythonAgentSigner"/>, reusing <see cref="Agents.RedInkAuthenticodeVerifier"/>
        ''' (the same trust check applied by the Python Agent runtime). Returns <c>True</c> when trusted; otherwise shows
        ''' an explanatory message and returns <c>False</c>.
        ''' </summary>
        Private Shared Function VerifyPythonAgentSigner(executableFullPath As String) As Boolean
            Try
                Dim verified As Agents.RedInkAuthenticodeVerificationResult = Agents.RedInkAuthenticodeVerifier.Verify(executableFullPath)
                Dim actualSigner As String = System.Text.RegularExpressions.Regex.Replace(If(verified.SignerOrganization, "").Trim(), " +", " ")
                Dim expectedSigner As String = System.Text.RegularExpressions.Regex.Replace(PythonAgentSigner.Trim(), " +", " ")

                If System.StringComparer.OrdinalIgnoreCase.Equals(actualSigner, expectedSigner) Then
                    Return True
                End If

                ShowCustomMessageBox($"The downloaded Python Agent was rejected because its signer '{actualSigner}' does not match the expected signer '{expectedSigner}'. The executable was not installed.")
                Return False
            Catch ex As System.Exception
                ShowCustomMessageBox($"The downloaded Python Agent could not be verified (invalid or missing Authenticode signature): {ex.Message}. The executable was not installed.")
                Return False
            End Try
        End Function

        ''' <summary>
        ''' Removes the deployed Python Agent files and the <c>PythonAgentPath</c> entry from the configuration.
        ''' </summary>
        Private Shared Sub RemovePythonAgent(context As ISharedContext)
            Dim agentDir As String = GetPythonAgentDirectory(context)
            If ShowCustomYesNoBox($"Do you really want to remove the {AN} Python Agent (used to execute Python scripts in agentic mode) from '{agentDir}'? The files '{String.Join("', '", PythonAgentRemovalFiles)}' will be deleted and the 'PythonAgentPath' entry will be removed from your configuration.", "Yes", "No") = 1 Then
                Dim failed As New List(Of String)()
                For Each fileName As String In PythonAgentRemovalFiles
                    Dim fullPath As String = System.IO.Path.Combine(agentDir, fileName)
                    Try
                        If System.IO.File.Exists(fullPath) Then System.IO.File.Delete(fullPath)
                    Catch ex As System.Exception
                    End Try
                    If System.IO.File.Exists(fullPath) Then failed.Add(fullPath)
                Next

                WritePythonAgentPathToIni(context, "")

                If failed.Count > 0 Then
                    ShowCustomMessageBox($"The Python Agent configuration was removed, but the following files could not be deleted. Try to delete them manually after closing the application: '{String.Join("', '", failed)}'.")
                Else
                    ShowCustomMessageBox("The Python Agent was successfully removed.")
                End If
            End If
        End Sub

        ''' <summary>
        ''' Downloads the Python Agent release notes (a remote text file) and opens them in the internal text editor.
        ''' </summary>
        Private Shared Async Function ShowPythonAgentReleaseNotes() As System.Threading.Tasks.Task
            Dim tempFile As String = System.IO.Path.Combine(System.IO.Path.GetTempPath(), $"{AN2}-pythonagent-releasenotes-{System.Guid.NewGuid().ToString("N")}.txt")
            Dim downloadOk As Boolean = False
            Try
                Using client As New System.Net.Http.HttpClient(New System.Net.Http.HttpClientHandler() With {.AllowAutoRedirect = False})
                    client.Timeout = TimeSpan.FromMinutes(5)
                    Dim content As String = Await client.GetStringAsync(PythonAgentReleaseNotesUrl)
                    System.IO.File.WriteAllText(tempFile, content, New System.Text.UTF8Encoding(True))
                End Using
                downloadOk = True
            Catch ex As System.Exception
                ShowCustomMessageBox($"Error when downloading the Python Agent release notes from '{PythonAgentReleaseNotesUrl}': {ex.Message}")
            End Try

            If downloadOk Then
                ShowTextFileEditor(tempFile, $"{AN} Python Agent Release Notes")
            End If
        End Function

        ''' <summary>
        ''' Converts a full file-system path back into an INI-storable form by re-inserting the <c>%APPDATA%</c>
        ''' environment variable when the path is located under the current user's Application Data folder. Any other
        ''' path is returned unchanged. This is a deterministic transformation (no heuristics).
        ''' </summary>
        Private Shared Function ConvertToIniStorablePath(fullPath As String) As String
            If String.IsNullOrWhiteSpace(fullPath) Then Return fullPath
            Dim appData As String = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData)
            If Not String.IsNullOrEmpty(appData) AndAlso fullPath.StartsWith(appData, StringComparison.OrdinalIgnoreCase) Then
                Return "%APPDATA%" & fullPath.Substring(appData.Length)
            End If
            Return fullPath
        End Function

        ''' <summary>
        ''' Refreshes the settings form UI by updating labels (including "{model}" / "{model2}" placeholders)
        ''' and reloading current values from <paramref name="context"/>.
        ''' </summary>
        ''' <param name="settingControls">Map of setting key to input control (<see cref="TextBox"/> or <see cref="CheckBox"/>).</param>
        ''' <param name="labelControls">Map of setting key to its label control.</param>
        ''' <param name="context">Shared context providing the in-memory configuration values.</param>
        ''' <param name="Settings">Map of setting key to label text template.</param>
        Public Shared Sub RefreshFormValues(settingControls As Dictionary(Of String, System.Windows.Forms.Control),
                              labelControls As Dictionary(Of String, System.Windows.Forms.Label), ByRef context As ISharedContext, Settings As Dictionary(Of String, String))
            ' Update the labels and input controls dynamically
            For Each setting In Settings
                ' Update label text
                If labelControls.ContainsKey(setting.Key) Then
                    If context.INI_SecondAPI Then
                        labelControls(setting.Key).Text = setting.Value.Replace("{model}", context.INI_Model).Replace("{model2}", context.INI_Model_2) & ":"
                    Else
                        labelControls(setting.Key).Text = setting.Value.Replace("{model}", context.INI_Model).Replace("{model2}", "of 2nd model (none)") & ":"
                    End If

                    ' Update input controls
                    If TypeOf settingControls(setting.Key) Is System.Windows.Forms.TextBox Then
                        settingControls(setting.Key).Text = GetSettingValue(setting.Key, context)
                    ElseIf TypeOf settingControls(setting.Key) Is System.Windows.Forms.CheckBox Then
                        DirectCast(settingControls(setting.Key), System.Windows.Forms.CheckBox).Checked = Boolean.Parse(GetSettingValue(setting.Key, context))
                    End If
                End If
            Next
        End Sub

        ''' <summary>
        ''' Determines whether a setting key is represented as a Boolean input in the settings UI.
        ''' </summary>
        ''' <param name="settingKey">Setting key to check.</param>
        ''' <returns><c>True</c> if the key is listed as Boolean; otherwise, <c>False</c>.</returns>
        Public Shared Function IsBooleanSetting(settingKey As String) As Boolean
            settingKey = SemanticArchiveConfiguration.CanonicalizeIniKey(settingKey)
            ' Determine if a setting is a Boolean based on its key
            Dim booleanSettings As New List(Of String) From {
        "DoubleS", "NoEmDash", "Clean", "MarkdownBubbles", "KeepFormat1", "MarkdownConvert", "ReplaceText1", "SimpleMenuOverride",
        "InkyAutoOutlookDefault", "InkyAutoWordDefault",
        "KeepFormat2", "KeepParaFormatInline", "ReplaceText2", "DoMarkupOutlook", "DoMarkupWord", "SimpleMenuDefault", "UseHostColorOutlook",
        "APIDebug", "Crashlog", "AutoPilotAutoStart", "AutoPilotSchedulerLocalChat", "ISearch_Approve", "ISearch", "Lib", "ContextMenu", "NoLocalConfig", "SecondAPI", "APIEncrypted", "APIEncrypted_2",
        "OAuth2", "OAuth2_2", "PromptLib", "Ignore", "ToolingLogWindow", "ToolingDryRun", "ToolResponseCompactOnlyAfterEmpty", "ForceDrawioLocal", "AllowLegacyDocFiles", "JsRunDisable", "BrowserToolsDisable", "PlayWrightUseLocalCache", "EnablePrivacyForSearch",
        "DictionarySegmentPrompt", "UpdateIni", "UpdateIniAllowRemote", "UpdateIniNoSignature", "UpdateIniSilentLog", "NoHelperDownload", "LicenseCounterAnon", "KnowledgeStoreUseLLMIndex", "KnowledgeStoreBackgroundIndexing", "SemanticArchiveBackgroundIndexingEnabled", "SemanticArchiveBackgroundIndexing", "SemanticArchivePermissionMaintenanceEnabled"
            }
            Return booleanSettings.Contains(settingKey)
        End Function


        ''' <summary>
        ''' Returns the current string representation of a named setting as stored on <paramref name="context"/>.
        ''' </summary>
        ''' <param name="settingName">Setting key to read.</param>
        ''' <param name="context">Shared context containing the in-memory configuration values.</param>
        ''' <returns>The setting value as a string, or an empty string if the key is not handled.</returns>
        Public Shared Function GetSettingValue(settingName As String, ByRef context As ISharedContext) As String
            settingName = SemanticArchiveConfiguration.CanonicalizeIniKey(settingName)
            ' Return the value of the setting based on its name
            Select Case settingName
                Case "APIKey"
                    Return context.INI_APIKeyBack
                Case "Temperature"
                    Return context.INI_Temperature
                Case "Timeout"
                    Return context.INI_Timeout.ToString() ' Convert Long to String
                Case "Model"
                    Return context.INI_Model
                Case "Endpoint"
                    Return context.INI_Endpoint
                Case "HeaderA"
                    Return context.INI_HeaderA
                Case "HeaderB"
                    Return context.INI_HeaderB
                Case "APICall"
                    Return context.INI_APICall
                Case "APICall_Object"
                    Return context.INI_APICall_Object
                Case "Response"
                    Return context.INI_Response
                Case "Anon"
                    Return context.INI_Anon
                Case "Anon_2"
                    Return context.INI_Anon_2
                Case "MaxOutputToken"
                    Return context.INI_MaxOutputToken.ToString()
                Case "MaxOutputToken_2"
                    Return context.INI_MaxOutputToken_2.ToString()
                Case "TokenCount"
                    Return context.INI_TokenCount
                Case "TokenCount_2"
                    Return context.INI_TokenCount_2
                Case "APIKey_2"
                    Return context.INI_APIKeyBack_2
                Case "Temperature_2"
                    Return context.INI_Temperature_2
                Case "Timeout_2"
                    Return context.INI_Timeout_2.ToString() ' Convert Long to String
                Case "Model_2"
                    Return context.INI_Model_2
                Case "Endpoint_2"
                    Return context.INI_Endpoint_2
                Case "HeaderA_2"
                    Return context.INI_HeaderA_2
                Case "HeaderB_2"
                    Return context.INI_HeaderB_2
                Case "APICall_2"
                    Return context.INI_APICall_2
                Case "APICall_Object_2"
                    Return context.INI_APICall_Object_2
                Case "Response_2"
                    Return context.INI_Response_2
                Case "OAuth2ClientMail"
                    Return context.INI_OAuth2ClientMail
                Case "OAuth2Scopes"
                    Return context.INI_OAuth2Scopes
                Case "OAuth2Endpoint"
                    Return context.INI_OAuth2Endpoint
                Case "OAuth2ATExpiry"
                    Return context.INI_OAuth2ATExpiry.ToString() ' Convert to String
                Case "OAuth2ClientMail_2"
                    Return context.INI_OAuth2ClientMail_2
                Case "OAuth2Scopes_2"
                    Return context.INI_OAuth2Scopes_2
                Case "OAuth2Endpoint_2"
                    Return context.INI_OAuth2Endpoint_2
                Case "OAuth2ATExpiry_2"
                    Return context.INI_OAuth2ATExpiry_2.ToString() ' Convert to String
                Case "APIKeyPrefix"
                    Return context.INI_APIKeyPrefix
                Case "APIKeyPrefix_2"
                    Return context.INI_APIKeyPrefix_2
                Case "Codebasis"
                    Return context.Codebasis
                Case "DoubleS"
                    Return context.INI_DoubleS.ToString()
                Case "Clean"
                    Return context.INI_Clean.ToString()
                Case "Ignore"
                    Return context.INI_Ignore.ToString()
                Case "Location"
                    Return context.INI_Location
                Case "NoEmDash"
                    Return context.INI_NoDash.ToString()
                Case "MarkdownBubbles"
                    Return context.INI_MarkdownBubbles.ToString()
                Case "DefaultPrefix"
                    Return context.INI_DefaultPrefix
                Case "KeepFormat1"
                    Return context.INI_KeepFormat1.ToString()
                Case "MarkdownConvert"
                    Return context.INI_MarkdownConvert.ToString()
                Case "ReplaceText1"
                    Return context.INI_ReplaceText1.ToString()
                Case "KeepFormat2"
                    Return context.INI_KeepFormat2.ToString()
                Case "KeepFormatCap"
                    Return context.INI_KeepFormatCap.ToString()
                Case "KeepParaFormatInline"
                    Return context.INI_KeepParaFormatInline.ToString()
                Case "ReplaceText2"
                    Return context.INI_ReplaceText2.ToString()
                Case "ReplaceText2Override"
                    Return context.INI_ReplaceText2Override
                Case "RestrictedModelAccessCode"
                    Return context.INI_RestrictedModelAccessCode
                Case "DoMarkupOutlook"
                    Return context.INI_DoMarkupOutlook.ToString()
                Case "DoMarkupWord"
                    Return context.INI_DoMarkupWord.ToString()
                Case "ChunkOCR"
                    Return context.INI_ChunkOCR.ToString()
                Case "MarkupMethodHelper"
                    Return context.INI_MarkupMethodHelper.ToString()
                Case "MarkupMethodWord"
                    Return context.INI_MarkupMethodWord.ToString()
                Case "MarkupMethodWordOverride"
                    Return context.INI_MarkupMethodWordOverride
                Case "MarkupMethodOutlookOverride"
                    Return context.INI_MarkupMethodOutlookOverride
                Case "MarkupMethodOutlook"
                    Return context.INI_MarkupMethodOutlook.ToString()
                Case "MarkupDiffCap"
                    Return context.INI_MarkupDiffCap.ToString()
                Case "MarkupRegexCap"
                    Return context.INI_MarkupRegexCap.ToString()
                Case "MarkupAuthor"
                    Return context.INI_MarkupAuthor
                Case "SimpleMenuOverride"
                    Return context.INI_SimpleMenuOverride.ToString()
                Case "SimpleMenuHide"
                    Return context.INI_SimpleMenuHide
                Case "MenuBlock"
                    Return context.INI_MenuBlock
                Case "LogRedactionTerms"
                    Return context.INI_LogRedactionTerms
                Case "WebServerBlock"
                    Return context.INI_WebServerBlock.ToString()
                Case "SimpleMenuDefault"
                    Return context.INI_SimpleMenuDefault.ToString()
                Case "ChatCap"
                    Return context.INI_ChatCap.ToString()
                Case "PreCorrection"
                    Return context.INI_PreCorrection.ToString()
                Case "PostCorrection"
                    Return context.INI_PostCorrection.ToString()
                Case "Language1"
                    Return context.INI_Language1.ToString()
                Case "Language2"
                    Return context.INI_Language2.ToString()
                Case "ShortcutsWordExcel"
                    Return context.INI_ShortcutsWordExcel
                Case "PromptLibPath", "Promptlib"
                    Return context.INI_PromptLibPath
                Case "PromptLibPathLocal", "PromptLibLocal"
                    Return context.INI_PromptLibPathLocal
                Case "MyStylePath"
                    Return context.INI_MyStylePath
                Case "AlternateModelPath"
                    Return context.INI_AlternateModelPath
                Case "SpecialServicePath"
                    Return context.INI_SpecialServicePath
                Case "FindClausePath"
                    Return context.INI_FindClausePath
                Case "FindClausePathLocal"
                    Return context.INI_FindClausePathLocal
                Case "AgentResourcesPath"
                    Return context.INI_AgentResourcesPath
                Case "AgentResourcesPathLocal"
                    Return context.INI_AgentResourcesPathLocal
                Case "WebAgentPath"
                    Return context.INI_WebAgentPath
                Case "WebAgentPathLocal"
                    Return context.INI_WebAgentPathLocal
                Case "SnapshotLibPath"
                    Return context.INI_SnapshotLibPath
                Case "SnapshotLibPathLocal"
                    Return context.INI_SnapshotLibPathLocal
                Case "DocCheckPath"
                    Return context.INI_DocCheckPath
                Case "DocCheckPathLocal"
                    Return context.INI_DocCheckPathLocal
                Case "DocStylePath"
                    Return context.INI_DocStylePath
                Case "DocStylePathLocal"
                    Return context.INI_DocStylePathLocal
                Case "PromptLibPath_Transcript", "PromptLib_Transcript"
                    Return context.INI_PromptLibPath_Transcript
                Case "SpeechModelPath"
                    Return context.INI_SpeechModelPath
                Case "LocalModelPath"
                    Return context.INI_LocalModelPath
                Case "DictionaryPath"
                    Return context.INI_DictionaryPath
                Case "DictionaryPathLocal"
                    Return context.INI_DictionaryPathLocal
                Case "DictionarySegmentPrompt"
                    Return context.INI_DictionarySegmentPrompt.ToString()
                Case "STT_Google"
                    Return context.INI_STT_Google
                Case "STT_Google_ProjectID"
                    Return context.INI_STT_Google_ProjectID
                Case "STT_OpenAI"
                    Return context.INI_STT_OpenAI
                Case "STT_Azure"
                    Return context.INI_STT_Azure
                Case "STT_Azure_SpeechKey"
                    Return context.INI_STT_Azure_SpeechKey
                Case "BrandingName"
                    Return context.INI_BrandingName
                Case "HttpStack"
                    Return context.INI_HttpStack
                Case "LogoPath"
                    Return context.INI_LogoPath
                Case "LogoPathMedium"
                    Return context.INI_LogoPathMedium
                Case "LogoPathLarge"
                    Return context.INI_LogoPathLarge
                Case "APIDebug"
                    Return context.INI_APIDebug.ToString()
                Case "Crashlog"
                    Return context.INI_Crashlog.ToString()
                Case "UseHostColorOutlook"
                    Return context.INI_UseHostColorOutlook.ToString()
                Case "AutoPilotAutoStart"
                    Return context.INI_AutoPilotAutoStart.ToString()
                Case "AutoPilotSchedulerLocalChat"
                    Return context.INI_AutoPilotSchedulerLocalChat.ToString()
                Case "M365ClientID"
                    Return context.INI_M365ClientId
                Case "M365TenantID"
                    Return context.INI_M365TenantId
                Case "M365Scopes"
                    Return context.INI_M365Scopes
                Case "ISearch"
                    Return context.INI_ISearch.ToString()
                Case "ISearch_Approve"
                    Return context.INI_ISearch_Approve.ToString()
                Case "ISearch_URL"
                    Return context.INI_ISearch_URL
                Case "ISearch_ResponseURLStart"
                    Return context.INI_ISearch_ResponseURLStart
                Case "ISearch_ResponseMask1"
                    Return context.INI_ISearch_ResponseMask1
                Case "ISearch_ResponseMask2"
                    Return context.INI_ISearch_ResponseMask2
                Case "ISearch_Name"
                    Return context.INI_ISearch_Name
                Case "ISearch_Tries"
                    Return context.INI_ISearch_Tries.ToString() ' Convert Integer to String
                Case "ISearch_Results"
                    Return context.INI_ISearch_Results.ToString() ' Convert Integer to String
                Case "ISearch_MaxDepth"
                    Return context.INI_ISearch_MaxDepth.ToString() ' Convert Integer to String
                Case "ISearch_Timeout"
                    Return context.INI_ISearch_Timeout.ToString() ' Convert Long to String
                Case "ISearch_SearchTerm_SP"
                    Return context.INI_ISearch_SearchTerm_SP
                Case "ISearch_Apply_SP"
                    Return context.INI_ISearch_Apply_SP
                Case "ISearch_Apply_SP_Markup"
                    Return context.INI_ISearch_Apply_SP_Markup
                Case "Lib"
                    Return context.INI_Lib.ToString()
                Case "Lib_File"
                    Return context.INI_Lib_File
                Case "Lib_Timeout"
                    Return context.INI_Lib_Timeout.ToString() ' Convert Long to String
                Case "Lib_Find_SP"
                    Return context.INI_Lib_Find_SP
                Case "Lib_Apply_SP"
                    Return context.INI_Lib_Apply_SP
                Case "Lib_Apply_SP_Markup"
                    Return context.INI_Lib_Apply_SP_Markup
                Case "SecondAPI"
                    Return context.INI_SecondAPI.ToString()
                Case "APIEncrypted"
                    Return context.INI_APIEncrypted.ToString()
                Case "APIEncrypted_2"
                    Return context.INI_APIEncrypted_2.ToString()
                Case "UsageRestrictions"
                    Return context.INI_UsageRestrictions
                Case "LogPath"
                    Return context.INI_LogPath
                Case "MonitorLink"
                    Return context.INI_MonitorLink
                Case "AutoPilotQueueMessage"
                    Return context.INI_AutoPilotQueueMessage
                Case "PythonAgentPath"
                    Return context.INI_PythonAgentPath
                Case "ContextMenu"
                    Return context.INI_ContextMenu.ToString()
                Case "NoLocalConfig"
                    Return context.INI_NoLocalConfig.ToString()
                Case "CentralConfigClients"
                    Return context.INI_CentralConfigClients
                Case "CentralConfigPW"
                    Return context.INI_CentralConfigPW
                Case "ForceDrawioLocal"
                    Return context.INI_ForceDrawioLocal.ToString()
                Case "AllowLegacyDocFiles"
                    Return context.INI_AllowLegacyDocFiles.ToString()
                Case "JsRunDisable"
                    Return context.INI_JsRunDisable.ToString()
                Case "BrowserToolsDisable"
                    Return context.INI_BrowserToolsDisable.ToString()
                Case "PlayWrightPath"
                    Return context.INI_PlayWrightPath
                Case "PlayWrightUseLocalCache"
                    Return context.INI_PlayWrightUseLocalCache.ToString()
                Case "EnablePrivacyForSearch"
                    Return context.INI_EnablePrivacyForSearch.ToString()
                Case "UpdateCheckInterval"
                    Return context.INI_UpdateCheckInterval.ToString()
                Case "UpdatePath"
                    Return context.INI_UpdatePath
                Case "HelpMeInkyPath"
                    Return context.INI_HelpMeInkyPath
                Case "DiscussInkyPath"
                    Return context.INI_DiscussInkyPath
                Case "DiscussInkyPathLocal"
                    Return context.INI_DiscussInkyPathLocal
                Case "RedactionInstructionsPath"
                    Return context.INI_RedactionInstructionsPath
                Case "RedactionInstructionsPathLocal"
                    Return context.INI_RedactionInstructionsPathLocal
                Case "ExtractorPath"
                    Return context.INI_ExtractorPath
                Case "ExtractorPathLocal"
                    Return context.INI_ExtractorPathLocal
                Case "TabularReviewPath"
                    Return context.INI_TabularReviewPath
                Case "TabularReviewPathLocal"
                    Return context.INI_TabularReviewPathLocal
                Case "RenameLibPath"
                    Return context.INI_RenameLibPath
                Case "RenameLibPathLocal"
                    Return context.INI_RenameLibPathLocal
                Case "MailMoverPath"
                    Return context.INI_MailMoverPath
                Case "MailMoverPathLocal"
                    Return context.INI_MailMoverPathLocal
                Case "DataCollectorPath"
                    Return context.INI_DataCollectorPath
                Case "TTSEndpoint"
                    Return context.INI_TTSEndpoint
                Case "OAuth2"
                    Return context.INI_OAuth2.ToString()
                Case "OAuth2_2"
                    Return context.INI_OAuth2_2.ToString()
                Case "NoHelperDownload"
                    Return context.INI_NoHelperDownload.ToString()
                Case "LicenseCounterPath"
                    Return context.INI_LicenseCounterPath
                Case "LicenseCounterMethod"
                    Return context.INI_LicenseCounterMethod
                Case "LicenseCounterIntervall"
                    Return context.INI_LicenseCounterIntervall.ToString(System.Globalization.CultureInfo.InvariantCulture)
                Case "LicenseCounterAnon"
                    Return context.INI_LicenseCounterAnon.ToString()
                Case "AutoPilot"
                Case "AutoPilot"
                    Return context.INI_AutoPilot
                Case "ToolingLogWindow"
                    Return context.INI_ToolingLogWindow.ToString()
                Case "ToolingDryRun"
                    Return context.INI_ToolingDryRun.ToString()
                Case "ToolingMaximumIterations"
                    Return context.INI_ToolingMaximumIterations.ToString()
                Case "AutoPilotLogDiagnosticsMaxInputChars"
                    Return context.INI_AutoPilotLogDiagnosticsMaxInputChars.ToString()
                Case "TextAnalyzeMaxSourceChars"
                    Return context.INI_TextAnalyzeMaxSourceChars.ToString()
                Case "TextAnalyzeMaxInstructionChars"
                    Return context.INI_TextAnalyzeMaxInstructionChars.ToString()
                Case "TextAnalyzeMaxAdditionalContextChars"
                    Return context.INI_TextAnalyzeMaxAdditionalContextChars.ToString()
                Case "ToolResponseRecoveryBudgetChars"
                    Return context.INI_ToolResponseRecoveryBudgetChars.ToString()
                Case "ToolResponseCompactOnlyAfterEmpty"
                    Return context.INI_ToolResponseCompactOnlyAfterEmpty.ToString()
                Case "ToolResponseKeepRecentFullCount"
                    Return context.INI_ToolResponseKeepRecentFullCount.ToString()
                Case "ToolResultReferenceThresholdChars"
                    Return context.INI_ToolResultReferenceThresholdChars.ToString()
                Case "ToolResultReferencePreviewChars"
                    Return context.INI_ToolResultReferencePreviewChars.ToString()
                Case "SubAgentLargeToolResponseThresholdChars"
                    Return context.INI_SubAgentLargeToolResponseThresholdChars.ToString()
                Case "SubAgentLargeToolResponseExcerptChars"
                    Return context.INI_SubAgentLargeToolResponseExcerptChars.ToString()
                Case "ContextExpandDefaultChars"
                    Return context.INI_ContextExpandDefaultChars.ToString()
                Case "ContextExpandMaxChars"
                    Return context.INI_ContextExpandMaxChars.ToString()
                Case "EvidenceReplayCoreMaxChars"
                    Return context.INI_EvidenceReplayCoreMaxChars.ToString()
                Case "EvidenceReplayMaxExactStringChars"
                    Return context.INI_EvidenceReplayMaxExactStringChars.ToString()
                Case "EvidenceReplayPreferredArrayItemProperties"
                    Return context.INI_EvidenceReplayPreferredArrayItemProperties.ToString()
                Case "ToolResponsePayloadBudgetChars"
                    Return context.INI_ToolResponsePayloadBudgetChars.ToString()
                Case "BudgetMediumCompactionThresholdChars"
                    Return context.INI_BudgetMediumCompactionThresholdChars.ToString()
                Case "BudgetAggressiveCompactionThresholdChars"
                    Return context.INI_BudgetAggressiveCompactionThresholdChars.ToString()
                Case "BudgetCompactionPreviewChars"
                    Return context.INI_BudgetCompactionPreviewChars.ToString()
                Case "UpdateIni"
                    Return context.INI_UpdateIni.ToString()
                Case "UpdateIniAllowRemote"
                    Return context.INI_UpdateIniAllowRemote.ToString()
                Case "UpdateIniNoSignature"
                    Return context.INI_UpdateIniNoSignature.ToString()
                Case "UpdateSource"
                    Return context.INI_UpdateSource
                Case "UpdateIniClients"
                    Return context.INI_UpdateIniClients
                Case "UpdateIniIgnoreOverride"
                    Return context.INI_UpdateIniIgnoreOverride
                Case "UpdateIniSilentMode"
                    Return context.INI_UpdateIniSilentMode.ToString()
                Case "UpdateIniSilentLog"
                    Return context.INI_UpdateIniSilentLog.ToString()
                Case "InkyAutoOutlookDefault"
                    Return context.INI_InkyAutoOutlookDefault.ToString()
                Case "InkyAutoWordDefault"
                    Return context.INI_InkyAutoWordDefault.ToString()
                Case "InkyMemoryCap"
                    Return context.INI_InkyMemoryCap.ToString()
                Case "SP_Add_InkyMemory"
                    Return context.SP_Add_InkyMemory
                Case "AssemblePath"
                    Return context.INI_AssemblePath
                Case "AssemblePathLocal"
                    Return context.INI_AssemblePathLocal
                Case "SemanticArchiveCatalogPathLocal"
                    Return context.INI_SemanticArchiveCatalogPathLocal
                Case "SemanticArchiveCatalogLibraryPath"
                    Return context.INI_SemanticArchiveCatalogLibraryPath
                Case "SemanticArchiveBackgroundIndexingEnabled", "SemanticArchiveBackgroundIndexing"
                    Return context.INI_SemanticArchiveBackgroundIndexing.ToString()
                Case "SemanticArchiveBackgroundIndexingWindow"
                    Return context.INI_SemanticArchiveBackgroundIndexingWindow
                Case "SemanticArchivePermissionMaintenanceEnabled"
                    Return context.INI_SemanticArchivePermissionMaintenanceEnabled.ToString()
                Case "SemanticArchivePermissionMaintenanceWindow"
                    Return context.INI_SemanticArchivePermissionMaintenanceWindow
                Case "KnowledgeStorePath"
                    Return context.INI_KnowledgeStorePath
                Case "KnowledgeStorePathLocal"
                    Return context.INI_KnowledgeStorePathLocal
                Case "KnowledgeStoreOwner"
                    Return context.INI_KnowledgeStoreOwner
                Case "KnowledgeStoreUseLLMIndex"
                    Return context.INI_KnowledgeStoreUseLLMIndex.ToString()
                Case "KnowledgeStoreBackgroundIndexing"
                    Return context.INI_KnowledgeStoreBackgroundIndexing.ToString()
                Case "KnowledgeStoreBackgroundIndexingWindow"
                    Return context.INI_KnowledgeStoreBackgroundIndexingWindow
                Case "FormulaInstruction"
                    Return context.INI_FormulaInstruction
                Case "AssembleExecMaxChars"
                    Return context.INI_AssembleExecMaxChars.ToString()
                Case "AssembleMaxContextSummaryChars"
                    Return context.INI_AssembleMaxContextSummaryChars.ToString()
                Case "SP_Assemble_Plan"
                    Return context.SP_Assemble_Plan
                Case "SP_Assemble_Execute"
                    Return context.SP_Assemble_Execute
                Case "SP_Assemble_Summarize"
                    Return context.SP_Assemble_Summarize
                Case Else
                    Return ""
            End Select
        End Function


        ''' <summary>
        ''' Sets a named setting value on <paramref name="context"/> by mapping a string key to a specific context field.
        ''' Some settings are parsed into numeric or Boolean types based on the key.
        ''' After assignment, derived context flags are refreshed (<c>INI_PromptLib</c> and <c>Ignore</c>).
        ''' </summary>
        ''' <param name="settingName">Setting key to write.</param>
        ''' <param name="value">String representation of the value to assign (parsed for numeric/Boolean keys).</param>
        ''' <param name="context">Shared context that receives the updated in-memory configuration values.</param>
        Public Shared Sub SetSettingValue(settingName As String, value As String, ByRef context As ISharedContext)
            settingName = SemanticArchiveConfiguration.CanonicalizeIniKey(settingName)
            ' Set the value of the setting based on its name

            Select Case Trim(settingName)
                Case "APIKey"
                    context.INI_APIKeyBack = value
                Case "APIKeyPrefix"
                    context.INI_APIKeyPrefix = value
                Case "Temperature"
                    context.INI_Temperature = value
                Case "Timeout"
                    context.INI_Timeout = Long.Parse(value) ' Parse String to Long
                Case "Model"
                    context.INI_Model = value
                Case "Endpoint"
                    context.INI_Endpoint = value
                Case "HeaderA"
                    context.INI_HeaderA = value
                Case "HeaderB"
                    context.INI_HeaderB = value
                Case "APICall"
                    context.INI_APICall = value
                Case "APICall_Object"
                    context.INI_APICall_Object = value
                Case "Response"
                    context.INI_Response = value
                Case "Anon"
                    context.INI_Anon = value
                Case "TokenCount"
                    context.INI_TokenCount = value
                Case "APIKey_2"
                    context.INI_APIKeyBack_2 = value
                Case "APIKeyPrefix_2"
                    context.INI_APIKeyPrefix_2 = value
                Case "Temperature_2"
                    context.INI_Temperature_2 = value
                Case "Timeout_2"
                    context.INI_Timeout_2 = Long.Parse(value) ' Parse String to Long
                Case "Model_2"
                    context.INI_Model_2 = value
                Case "Endpoint_2"
                    context.INI_Endpoint_2 = value
                Case "HeaderA_2"
                    context.INI_HeaderA_2 = value
                Case "HeaderB_2"
                    context.INI_HeaderB_2 = value
                Case "APICall_2"
                    context.INI_APICall_2 = value
                Case "APICall_Object_2"
                    context.INI_APICall_Object_2 = value
                Case "Response_2"
                    context.INI_Response_2 = value
                Case "TokenCount_2"
                    context.INI_TokenCount_2 = value
                Case "OAuth2ClientMail"
                    context.INI_OAuth2ClientMail = value
                Case "OAuth2Scopes"
                    context.INI_OAuth2Scopes = value
                Case "OAuth2Endpoint"
                    context.INI_OAuth2Endpoint = value
                Case "OAuth2ATExpiry"
                    context.INI_OAuth2ATExpiry = Long.Parse(value) ' Parse String to Long
                Case "OAuth2ClientMail_2"
                    context.INI_OAuth2ClientMail_2 = value
                Case "OAuth2Scopes_2"
                    context.INI_OAuth2Scopes_2 = value
                Case "OAuth2Endpoint_2"
                    context.INI_OAuth2Endpoint_2 = value
                Case "OAuth2ATExpiry_2"
                    context.INI_OAuth2ATExpiry_2 = Long.Parse(value)
                Case "Codebasis"
                    context.Codebasis = value
                Case "DoubleS"
                    context.INI_DoubleS = Boolean.Parse(value)
                Case "Clean"
                    context.INI_Clean = Boolean.Parse(value)
                Case "Ignore"
                    context.INI_Ignore = Boolean.Parse(value)
                Case "Location"
                    context.INI_Location = value
                Case "NoEmDash"
                    context.INI_NoDash = Boolean.Parse(value)
                Case "MarkdownBubbles"
                    context.INI_MarkdownBubbles = Boolean.Parse(value)
                Case "DefaultPrefix"
                    context.INI_DefaultPrefix = value
                Case "KeepFormat1"
                    context.INI_KeepFormat1 = Boolean.Parse(value)
                Case "MarkdownConvert"
                    context.INI_MarkdownConvert = Boolean.Parse(value)
                Case "ReplaceText1"
                    context.INI_ReplaceText1 = Boolean.Parse(value)
                Case "KeepFormat2"
                    context.INI_KeepFormat2 = Boolean.Parse(value)
                Case "KeepFormatCap"
                    context.INI_KeepFormatCap = Integer.Parse(value)
                Case "KeepParaFormatInline"
                    context.INI_KeepParaFormatInline = Boolean.Parse(value)
                Case "ReplaceText2"
                    context.INI_ReplaceText2 = Boolean.Parse(value)
                Case "ReplaceText2Override"
                    context.INI_ReplaceText2Override = value
                Case "RestrictedModelAccessCode"
                    context.INI_RestrictedModelAccessCode = value
                Case "DoMarkupOutlook"
                    context.INI_DoMarkupOutlook = Boolean.Parse(value)
                Case "DoMarkupWord"
                    context.INI_DoMarkupWord = Boolean.Parse(value)
                Case "MarkupMethodHelper"
                    context.INI_MarkupMethodHelper = Integer.Parse(value)
                Case "MarkupMethodWord"
                    context.INI_MarkupMethodWord = Integer.Parse(value)
                Case "MarkupMethodWordOverride"
                    context.INI_MarkupMethodWordOverride = value
                Case "MarkupMethodOutlookOverride"
                    context.INI_MarkupMethodOutlookOverride = value
                Case "MarkupMethodOutlook"
                    context.INI_MarkupMethodOutlook = Integer.Parse(value)
                Case "MarkupDiffCap"
                    context.INI_MarkupDiffCap = Integer.Parse(value)
                Case "MarkupRegexCap"
                    context.INI_MarkupRegexCap = Integer.Parse(value)
                Case "MarkupAuthor"
                    context.INI_MarkupAuthor = value
                Case "ChunkOCR"
                    context.INI_ChunkOCR = Integer.Parse(value)
                Case "SimpleMenuOverride"
                    context.INI_SimpleMenuOverride = Boolean.Parse(value)
                Case "SimpleMenuHide"
                    context.INI_SimpleMenuHide = value
                Case "MenuBlock"
                    context.INI_MenuBlock = value
                Case "LogRedactionTerms"
                    context.INI_LogRedactionTerms = value
                Case "WebServerBlock"
                    context.INI_WebServerBlock = Integer.Parse(value)
                Case "SimpleMenuDefault"
                    context.INI_SimpleMenuDefault = Boolean.Parse(value)
                Case "ChatCap"
                    context.INI_ChatCap = Integer.Parse(value)
                Case "PreCorrection"
                    context.INI_PreCorrection = value
                Case "PostCorrection"
                    context.INI_PostCorrection = value
                Case "Language1"
                    context.INI_Language1 = value
                Case "Language2"
                    context.INI_Language2 = value
                Case "ShortcutsWordExcel"
                    context.INI_ShortcutsWordExcel = value
                Case "PromptLibPath", "Promptlib"
                    context.INI_PromptLibPath = value
                Case "PromptLibPathLocal", "PromptLibLocal"
                    context.INI_PromptLibPathLocal = value
                Case "MyStylePath"
                    context.INI_MyStylePath = value
                Case "PromptLibPath_Transcript", "PromptLib_Transcript"
                    context.INI_PromptLibPath_Transcript = value
                Case "AlternateModelPath"
                    context.INI_AlternateModelPath = value
                Case "SpecialServicePath"
                    context.INI_SpecialServicePath = value
                Case "WebAgentPath"
                    context.INI_WebAgentPath = value
                Case "WebAgentPathLocal"
                    context.INI_WebAgentPathLocal = value
                Case "SnapshotLibPath"
                    context.INI_SnapshotLibPath = value
                Case "SnapshotLibPathLocal"
                    context.INI_SnapshotLibPathLocal = value
                Case "FindClausePath"
                    context.INI_FindClausePath = value
                Case "FindClausePathLocal"
                    context.INI_FindClausePathLocal = value
                Case "AgentResourcesPath"
                    context.INI_AgentResourcesPath = value
                Case "AgentResourcesPathLocal"
                    context.INI_AgentResourcesPathLocal = value
                Case "DocCheckPath"
                    context.INI_DocCheckPath = value
                Case "DocCheckPathLocal"
                    context.INI_DocCheckPathLocal = value
                Case "DocStylePath"
                    context.INI_DocStylePath = value
                Case "DocStylePathLocal"
                    context.INI_DocStylePathLocal = value
                Case "SpeechModelPath"
                    context.INI_SpeechModelPath = value
                Case "LocalModelPath"
                    context.INI_LocalModelPath = value
                Case "DictionaryPath"
                    context.INI_DictionaryPath = value
                Case "DictionaryPathLocal"
                    context.INI_DictionaryPathLocal = value
                Case "DictionarySegmentPrompt"
                    context.INI_DictionarySegmentPrompt = System.Boolean.Parse(value)
                Case "STT_Google"
                    context.INI_STT_Google = value
                Case "STT_Google_ProjectID"
                    context.INI_STT_Google_ProjectID = value
                Case "STT_OpenAI"
                    context.INI_STT_OpenAI = value
                Case "STT_Azure"
                    context.INI_STT_Azure = value
                Case "STT_Azure_SpeechKey"
                    context.INI_STT_Azure_SpeechKey = value
                Case "BrandingName"
                    context.INI_BrandingName = value
                Case "HttpStack"
                    context.INI_HttpStack = value
                Case "LogoPath"
                    context.INI_LogoPath = value
                Case "LogoPathMedium"
                    context.INI_LogoPathMedium = value
                Case "LogoPathLarge"
                    context.INI_LogoPathLarge = value
                Case "APIDebug"
                    context.INI_APIDebug = Boolean.Parse(value)
                Case "Crashlog"
                    context.INI_Crashlog = Boolean.Parse(value)
                Case "UseHostColorOutlook"
                    context.INI_UseHostColorOutlook = Boolean.Parse(value)
                Case "AutoPilotAutoStart"
                    context.INI_AutoPilotAutoStart = Boolean.Parse(value)
                Case "AutoPilotSchedulerLocalChat"
                    context.INI_AutoPilotSchedulerLocalChat = Boolean.Parse(value)
                Case "M365ClientID"
                    context.INI_M365ClientId = value
                Case "M365TenantID"
                    context.INI_M365TenantId = value
                Case "M365Scopes"
                    context.INI_M365Scopes = value
                Case "AutoPilotLogDiagnosticsMaxInputChars"
                    context.INI_AutoPilotLogDiagnosticsMaxInputChars = ParseAgentContextInteger(value, "AutoPilotLogDiagnosticsMaxInputChars", DEFAULT_AUTO_PILOT_LOG_DIAGNOSTICS_MAX_INPUT_CHARS, 10000, True)
                Case "TextAnalyzeMaxSourceChars"
                    context.INI_TextAnalyzeMaxSourceChars = ParseAgentContextInteger(value, "TextAnalyzeMaxSourceChars", DEFAULT_TEXT_ANALYZE_MAX_SOURCE_CHARS, 1)
                Case "TextAnalyzeMaxInstructionChars"
                    context.INI_TextAnalyzeMaxInstructionChars = ParseAgentContextInteger(value, "TextAnalyzeMaxInstructionChars", DEFAULT_TEXT_ANALYZE_MAX_INSTRUCTION_CHARS, 1)
                Case "TextAnalyzeMaxAdditionalContextChars"
                    context.INI_TextAnalyzeMaxAdditionalContextChars = ParseAgentContextInteger(value, "TextAnalyzeMaxAdditionalContextChars", DEFAULT_TEXT_ANALYZE_MAX_ADDITIONAL_CONTEXT_CHARS, 0)
                Case "ToolResponseRecoveryBudgetChars"
                    context.INI_ToolResponseRecoveryBudgetChars = ParseAgentContextInteger(value, "ToolResponseRecoveryBudgetChars", DEFAULT_TOOL_RESPONSE_RECOVERY_BUDGET_CHARS, 1)
                Case "ToolResponseCompactOnlyAfterEmpty"
                    context.INI_ToolResponseCompactOnlyAfterEmpty = ParseAgentContextBoolean(value, "ToolResponseCompactOnlyAfterEmpty", DEFAULT_TOOL_RESPONSE_COMPACT_ONLY_AFTER_EMPTY)
                Case "ToolResponseKeepRecentFullCount"
                    context.INI_ToolResponseKeepRecentFullCount = ParseAgentContextInteger(value, "ToolResponseKeepRecentFullCount", DEFAULT_TOOL_RESPONSE_KEEP_RECENT_FULL_COUNT, 0)
                Case "ToolResultReferenceThresholdChars"
                    context.INI_ToolResultReferenceThresholdChars = ParseAgentContextInteger(value, "ToolResultReferenceThresholdChars", DEFAULT_TOOL_RESULT_REFERENCE_THRESHOLD_CHARS, 0)
                Case "ToolResultReferencePreviewChars"
                    context.INI_ToolResultReferencePreviewChars = ParseAgentContextInteger(value, "ToolResultReferencePreviewChars", DEFAULT_TOOL_RESULT_REFERENCE_PREVIEW_CHARS, 0)
                Case "SubAgentLargeToolResponseThresholdChars"
                    context.INI_SubAgentLargeToolResponseThresholdChars = ParseAgentContextInteger(value, "SubAgentLargeToolResponseThresholdChars", DEFAULT_SUB_AGENT_LARGE_TOOL_RESPONSE_THRESHOLD_CHARS, 1)
                Case "SubAgentLargeToolResponseExcerptChars"
                    context.INI_SubAgentLargeToolResponseExcerptChars = ParseAgentContextInteger(value, "SubAgentLargeToolResponseExcerptChars", DEFAULT_SUB_AGENT_LARGE_TOOL_RESPONSE_EXCERPT_CHARS, 0)
                Case "ContextExpandDefaultChars"
                    context.INI_ContextExpandDefaultChars = ParseAgentContextInteger(value, "ContextExpandDefaultChars", DEFAULT_CONTEXT_EXPAND_DEFAULT_CHARS, 1)
                Case "ContextExpandMaxChars"
                    context.INI_ContextExpandMaxChars = ParseAgentContextInteger(value, "ContextExpandMaxChars", DEFAULT_CONTEXT_EXPAND_MAX_CHARS, 1)
                Case "EvidenceReplayCoreMaxChars"
                    context.INI_EvidenceReplayCoreMaxChars = ParseAgentContextInteger(value, "EvidenceReplayCoreMaxChars", DEFAULT_EVIDENCE_REPLAY_CORE_MAX_CHARS, 1)
                Case "EvidenceReplayMaxExactStringChars"
                    context.INI_EvidenceReplayMaxExactStringChars = ParseAgentContextInteger(value, "EvidenceReplayMaxExactStringChars", DEFAULT_EVIDENCE_REPLAY_MAX_EXACT_STRING_CHARS, 0)
                Case "EvidenceReplayPreferredArrayItemProperties"
                    context.INI_EvidenceReplayPreferredArrayItemProperties = ParseAgentContextInteger(value, "EvidenceReplayPreferredArrayItemProperties", DEFAULT_EVIDENCE_REPLAY_PREFERRED_ARRAY_ITEM_PROPERTIES, 1)
                Case "ToolResponsePayloadBudgetChars"
                    context.INI_ToolResponsePayloadBudgetChars = Integer.Parse(value)
                Case "BudgetMediumCompactionThresholdChars"
                    context.INI_BudgetMediumCompactionThresholdChars = Integer.Parse(value)
                Case "BudgetAggressiveCompactionThresholdChars"
                    context.INI_BudgetAggressiveCompactionThresholdChars = Integer.Parse(value)
                Case "BudgetCompactionPreviewChars"
                    context.INI_BudgetCompactionPreviewChars = Integer.Parse(value)
                Case "ISearch"
                    context.INI_ISearch = Boolean.Parse(value)
                Case "ISearch_Approve"
                    context.INI_ISearch_Approve = Boolean.Parse(value)
                Case "ISearch_URL"
                    context.INI_ISearch_URL = value
                Case "ISearch_ResponseURLStart"
                    context.INI_ISearch_ResponseURLStart = value
                Case "ISearch_ResponseMask1"
                    context.INI_ISearch_ResponseMask1 = value
                Case "ISearch_ResponseMask2"
                    context.INI_ISearch_ResponseMask2 = value
                Case "ISearch_Name"
                    context.INI_ISearch_Name = value
                Case "ISearch_Tries"
                    context.INI_ISearch_Tries = Integer.Parse(value) ' Parse String to Integer
                Case "ISearch_Results"
                    context.INI_ISearch_Results = Integer.Parse(value) ' Parse String to Integer
                Case "ISearch_MaxDepth"
                    context.INI_ISearch_MaxDepth = Integer.Parse(value) ' Parse String to Integer
                Case "ISearch_Timeout"
                    context.INI_ISearch_Timeout = Long.Parse(value) ' Parse String to Long
                Case "ISearch_SearchTerm_SP"
                    context.INI_ISearch_SearchTerm_SP = value
                Case "ISearch_Apply_SP"
                    context.INI_ISearch_Apply_SP = value
                Case "ISearch_Apply_SP_Markup"
                    context.INI_ISearch_Apply_SP_Markup = value
                Case "Lib"
                    context.INI_Lib = Boolean.Parse(value)
                Case "Lib_File"
                    context.INI_Lib_File = value
                Case "Lib_Timeout"
                    context.INI_Lib_Timeout = Long.Parse(value) ' Parse String to Long
                Case "Lib_Find_SP"
                    context.INI_Lib_Find_SP = value
                Case "Lib_Apply_SP"
                    context.INI_Lib_Apply_SP = value
                Case "Lib_Apply_SP_Markup"
                    context.INI_Lib_Apply_SP_Markup = value
                Case "Anon_2"
                    context.INI_Anon_2 = value
                Case "MaxOutputToken"
                    context.INI_MaxOutputToken = Integer.Parse(value)
                Case "MaxOutputToken_2"
                    context.INI_MaxOutputToken_2 = Integer.Parse(value)
                Case "ContextMenu"
                    context.INI_ContextMenu = Boolean.Parse(value)
                Case "NoLocalConfig"
                    context.INI_NoLocalConfig = Boolean.Parse(value)
                Case "CentralConfigClients"
                    context.INI_CentralConfigClients = value
                Case "CentralConfigPW"
                    context.INI_CentralConfigPW = value
                Case "ForceDrawioLocal"
                    context.INI_ForceDrawioLocal = Boolean.Parse(value)
                Case "AllowLegacyDocFiles"
                    context.INI_AllowLegacyDocFiles = Boolean.Parse(value)
                Case "JsRunDisable"
                    context.INI_JsRunDisable = Boolean.Parse(value)
                Case "BrowserToolsDisable"
                    context.INI_BrowserToolsDisable = Boolean.Parse(value)
                Case "PlayWrightPath"
                    context.INI_PlayWrightPath = value
                Case "PlayWrightUseLocalCache"
                    context.INI_PlayWrightUseLocalCache = Boolean.Parse(value)
                Case "EnablePrivacyForSearch"
                    context.INI_EnablePrivacyForSearch = Boolean.Parse(value)
                Case "UpdateCheckInterval"
                    context.INI_UpdateCheckInterval = Integer.Parse(value)
                Case "UpdatePath"
                    context.INI_UpdatePath = value
                Case "HelpMeInkyPath"
                    context.INI_HelpMeInkyPath = value
                Case "DiscussInkyPath"
                    context.INI_DiscussInkyPath = value
                Case "DiscussInkyPathLocal"
                    context.INI_DiscussInkyPathLocal = value
                Case "RedactionInstructionsPath"
                    context.INI_RedactionInstructionsPath = value
                Case "RedactionInstructionsPathLocal"
                    context.INI_RedactionInstructionsPathLocal = value
                Case "ExtractorPath"
                    context.INI_ExtractorPath = value
                Case "ExtractorPathLocal"
                    context.INI_ExtractorPathLocal = value
                Case "TabularReviewPath"
                    context.INI_TabularReviewPath = value
                Case "TabularReviewPathLocal"
                    context.INI_TabularReviewPathLocal = value
                Case "RenameLibPath"
                    context.INI_RenameLibPath = value
                Case "RenameLibPathLocal"
                    context.INI_RenameLibPathLocal = value
                Case "MailMoverPath"
                    context.INI_MailMoverPath = value
                Case "MailMoverPathLocal"
                    context.INI_MailMoverPathLocal = value
                Case "DataCollectorPath"
                    context.INI_DataCollectorPath = value
                Case "NoHelperDownload"
                    context.INI_NoHelperDownload = Boolean.Parse(value)
                Case "LicenseCounterPath"
                    context.INI_LicenseCounterPath = value
                Case "LicenseCounterMethod"
                    context.INI_LicenseCounterMethod = value
                Case "LicenseCounterIntervall"
                    context.INI_LicenseCounterIntervall = ParseLicenseCounterIntervall(value)
                Case "LicenseCounterAnon"
                    context.INI_LicenseCounterAnon = Boolean.Parse(value)
                Case "AutoPilot"
                    context.INI_AutoPilot = value
                Case "ToolingLogWindow"
                    context.INI_ToolingLogWindow = Boolean.Parse(value)
                Case "ToolingDryRun"
                    context.INI_ToolingDryRun = Boolean.Parse(value)
                Case "ToolingMaximumIterations"
                    context.INI_ToolingMaximumIterations = Integer.Parse(value)
                Case "UpdateIni"
                    context.INI_UpdateIni = Boolean.Parse(value)
                Case "UpdateIniAllowRemote"
                    context.INI_UpdateIniAllowRemote = Boolean.Parse(value)
                Case "UpdateIniNoSignature"
                    context.INI_UpdateIniNoSignature = Boolean.Parse(value)
                Case "UpdateSource"
                    context.INI_UpdateSource = value
                Case "UpdateIniClients"
                    context.INI_UpdateIniClients = value
                Case "UpdateIniIgnoreOverride"
                    context.INI_UpdateIniIgnoreOverride = value
                Case "UpdateIniSilentMode"
                    context.INI_UpdateIniSilentMode = Integer.Parse(value)
                Case "UpdateIniSilentLog"
                    context.INI_UpdateIniSilentLog = Boolean.Parse(value)
                Case "InkyAutoOutlookDefault"
                    context.INI_InkyAutoOutlookDefault = System.Boolean.Parse(value)
                Case "InkyAutoWordDefault"
                    context.INI_InkyAutoWordDefault = System.Boolean.Parse(value)
                Case "InkyMemoryCap"
                    context.INI_InkyMemoryCap = CInt(value)
                Case "SP_Add_InkyMemory"
                    context.SP_Add_InkyMemory = value
                Case "AssemblePath"
                    context.INI_AssemblePath = value
                Case "AssemblePathLocal"
                    context.INI_AssemblePathLocal = value
                Case "SemanticArchiveCatalogPathLocal"
                    context.INI_SemanticArchiveCatalogPathLocal = value
                Case "SemanticArchiveCatalogLibraryPath"
                    context.INI_SemanticArchiveCatalogLibraryPath = value
                Case "SemanticArchiveBackgroundIndexingEnabled", "SemanticArchiveBackgroundIndexing", "SemanticArchiveBackgroundIndexingWindow",
                     "SemanticArchivePermissionMaintenanceEnabled", "SemanticArchivePermissionMaintenanceWindow"
                    SemanticArchiveConfiguration.StagePersonalControl(context, settingName, value)
                Case "KnowledgeStorePath"
                    context.INI_KnowledgeStorePath = value
                Case "KnowledgeStorePathLocal"
                    context.INI_KnowledgeStorePathLocal = value
                Case "KnowledgeStoreOwner"
                    context.INI_KnowledgeStoreOwner = value
                Case "KnowledgeStoreUseLLMIndex"
                    context.INI_KnowledgeStoreUseLLMIndex = Boolean.Parse(value)
                Case "KnowledgeStoreBackgroundIndexing"
                    context.INI_KnowledgeStoreBackgroundIndexing = Boolean.Parse(value)
                Case "KnowledgeStoreBackgroundIndexingWindow"
                    context.INI_KnowledgeStoreBackgroundIndexingWindow = value
                Case "FormulaInstruction"
                    context.INI_FormulaInstruction = value
                Case "AssembleExecMaxChars"
                    context.INI_AssembleExecMaxChars = Integer.Parse(value)
                Case "AssembleMaxContextSummaryChars"
                    context.INI_AssembleMaxContextSummaryChars = Integer.Parse(value)
                Case "SP_Assemble_Plan"
                    context.SP_Assemble_Plan = value
                Case "SP_Assemble_Execute"
                    context.SP_Assemble_Execute = value
                Case "SP_Assemble_Summarize"
                    context.SP_Assemble_Summarize = value

                Case Else
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox($"Error in SetSettingValue - could not save the value for '{settingName}'.", "Error")
            End Select

            If context.INI_PromptLibPath.Trim() = "" And context.INI_PromptLibPathLocal.Trim() = "" Then context.INI_PromptLib = False Else context.INI_PromptLib = True
            If context.INI_Ignore Then context.Ignore = context.SP_Ignore Else context.Ignore = ""
            context.Location = context.INI_Location.Trim()

        End Sub


        ''' <summary>
        ''' Switches primary and secondary ("_2") configuration values on <paramref name="context"/> by swapping
        ''' each supported pair of fields.
        ''' </summary>
        ''' <param name="context">Shared context whose primary/secondary settings are swapped in-place.</param>
        Public Shared Sub SwitchModels(ByRef context As ISharedContext)
            ' Switch the content of variables with a _2 suffix with their corresponding variables without the _2 suffix
            Dim temp As String
            Dim tempb As Boolean
            Dim templ As Long
            Dim tempi As Integer
            Dim tempt As DateTime

            temp = context.INI_Model
            context.INI_Model = context.INI_Model_2
            context.INI_Model_2 = temp

            temp = context.INI_APIKeyPrefix
            context.INI_APIKeyPrefix = context.INI_APIKeyPrefix_2
            context.INI_APIKeyPrefix_2 = temp

            temp = context.INI_APIKey
            context.INI_APIKey = context.INI_APIKey_2
            context.INI_APIKey_2 = temp

            tempb = context.INI_APIEncrypted
            context.INI_APIEncrypted = context.INI_APIEncrypted_2
            context.INI_APIEncrypted_2 = tempb

            temp = context.INI_Temperature
            context.INI_Temperature = context.INI_Temperature_2
            context.INI_Temperature_2 = temp

            templ = context.INI_Timeout
            context.INI_Timeout = context.INI_Timeout_2
            context.INI_Timeout_2 = templ

            tempi = context.INI_MaxOutputToken
            context.INI_MaxOutputToken = context.INI_MaxOutputToken_2
            context.INI_MaxOutputToken_2 = tempi

            temp = context.INI_Endpoint
            context.INI_Endpoint = context.INI_Endpoint_2
            context.INI_Endpoint_2 = temp

            temp = context.INI_HeaderA
            context.INI_HeaderA = context.INI_HeaderA_2
            context.INI_HeaderA_2 = temp

            temp = context.INI_HeaderB
            context.INI_HeaderB = context.INI_HeaderB_2
            context.INI_HeaderB_2 = temp

            temp = context.INI_Response
            context.INI_Response = context.INI_Response_2
            context.INI_Response_2 = temp

            temp = context.INI_Anon
            context.INI_Anon = context.INI_Anon_2
            context.INI_Anon_2 = temp

            temp = context.INI_TokenCount
            context.INI_TokenCount = context.INI_TokenCount_2
            context.INI_TokenCount_2 = temp

            temp = context.INI_APICall
            context.INI_APICall = context.INI_APICall_2
            context.INI_APICall_2 = temp

            temp = context.INI_APICall_Object
            context.INI_APICall_Object = context.INI_APICall_Object_2
            context.INI_APICall_Object_2 = temp

            temp = context.INI_OAuth2ClientMail
            context.INI_OAuth2ClientMail = context.INI_OAuth2ClientMail_2
            context.INI_OAuth2ClientMail_2 = temp

            temp = context.INI_OAuth2Scopes
            context.INI_OAuth2Scopes = context.INI_OAuth2Scopes_2
            context.INI_OAuth2Scopes_2 = temp

            temp = context.INI_OAuth2Endpoint
            context.INI_OAuth2Endpoint = context.INI_OAuth2Endpoint_2
            context.INI_OAuth2Endpoint_2 = temp

            templ = context.INI_OAuth2ATExpiry
            context.INI_OAuth2ATExpiry = context.INI_OAuth2ATExpiry_2
            context.INI_OAuth2ATExpiry_2 = templ

            temp = context.DecodedAPI
            context.DecodedAPI = context.DecodedAPI_2
            context.DecodedAPI_2 = temp

            temp = context.INI_APIKeyBack
            context.INI_APIKeyBack = context.INI_APIKeyBack_2
            context.INI_APIKeyBack_2 = temp

            tempt = context.TokenExpiry
            context.TokenExpiry = context.TokenExpiry_2
            context.TokenExpiry_2 = tempt

            tempb = context.INI_OAuth2
            context.INI_OAuth2 = context.INI_OAuth2_2
            context.INI_OAuth2_2 = tempb



        End Sub

        ''' <summary>
        ''' Writes the current in-memory configuration from <paramref name="context"/> back to an `.ini` file and
        ''' persists selected keys into <c>My.Settings</c>.
        ''' The `.ini` content is rewritten by updating existing keys and appending missing keys.
        ''' </summary>
        ''' <param name="context">Shared context providing the in-memory configuration values to persist.</param>
        Public Shared Sub UpdateAppConfig(ByRef context As ISharedContext)
            UpdateAppConfigCore(context, Nothing)
        End Sub

        Private Shared Sub UpdateAppConfigCore(ByRef context As ISharedContext,
                                              semanticArchiveIniValues As System.Collections.Generic.IDictionary(Of System.String, System.String))
            Try

                Dim IniFilePath As String = ""
                Dim DefaultPath As String = ""
                Dim TempIniFilePath As String = ""

                ' Resolve the write target without ever mutating a remote active source.
                DefaultPath = GetDefaultINIPath(context.RDV)

                Dim activeSource As String = GetActiveConfigSource(context)
                If ConfigurationResourceLoader.ClassifyConfigurationSource(activeSource) = ConfigurationSourceKind.Https Then
                    If context.INI_NoLocalConfig Then
                        ShowCustomMessageBox("Local configuration changes are disabled by NoLocalConfig=True.")
                        Return
                    End If

                    IniFilePath = GetWritableLocalConfigPath(context)
                    If Not System.IO.File.Exists(IniFilePath) Then
                        Dim remoteReadPath As String = ConfigurationResourceLoader.ResolveForRead(activeSource, "redink.ini")
                        Dim localDirectory As String = System.IO.Path.GetDirectoryName(IniFilePath)
                        If Not String.IsNullOrWhiteSpace(localDirectory) Then System.IO.Directory.CreateDirectory(localDirectory)
                        System.IO.File.Copy(remoteReadPath, IniFilePath, overwrite:=False)
                    End If
                Else
                    IniFilePath = activeSource
                End If

                IniFilePath = RemoveCR(IniFilePath)

                If Not System.IO.File.Exists(IniFilePath) Then
                    ShowCustomMessageBox($"The configuration file '{IniFilePath}' was not found.")
                    Return
                End If

                ' Create a temporary file for the updated configuration
                Dim stageDirectory As System.String = System.IO.Path.GetDirectoryName(IniFilePath)
                If UsesPriorityRegistryConfiguration(context) Then
                    stageDirectory = System.IO.Path.GetDirectoryName(DefaultPath)
                    System.IO.Directory.CreateDirectory(stageDirectory)
                End If
                TempIniFilePath = System.IO.Path.Combine(stageDirectory, $"{AN2}_temp.ini")

                ' Define all expected keys and their default or in-memory values
                ' Export configured INI defaults, not unrelated personal overrides or unsaved live edits.
                Dim semanticArchiveConfigured As SemanticArchiveConfiguration.ControlsSnapshot = SemanticArchiveConfiguration.ReadConfiguredControls(context)
                If semanticArchiveIniValues IsNot Nothing Then
                    ' Expert edits stay local to this write plan. Only InitializeConfig after a successful write activates them.
                    semanticArchiveConfigured = SemanticArchiveConfiguration.MergeConfiguredControls(semanticArchiveConfigured, semanticArchiveIniValues)
                End If
                Dim expectedKeys As New Dictionary(Of String, String) From {
                    {"APIKey", context.INI_APIKeyBack},
                    {"Endpoint", context.INI_Endpoint},
                    {"HeaderA", context.INI_HeaderA},
                    {"HeaderB", context.INI_HeaderB},
                    {"Response", context.INI_Response},
                    {"Anon", context.INI_Anon},
                    {"TokenCount", context.INI_TokenCount},
                    {"APICall", context.INI_APICall},
                    {"APICall_Object", context.INI_APICall_Object},
                    {"Timeout", context.INI_Timeout.ToString()},
                    {"MaxOutputToken", context.INI_MaxOutputToken.ToString()},
                    {"Temperature", context.INI_Temperature},
                    {"Model", context.INI_Model},
                    {"PreCorrection", context.INI_PreCorrection},
                    {"PostCorrection", context.INI_PostCorrection},
                    {"APIKeyPrefix", context.INI_APIKeyPrefix},
                    {"UsageRestrictions", context.INI_UsageRestrictions},
                    {"LogPath", context.INI_LogPath},
                    {"MonitorLink", context.INI_MonitorLink},
                    {"AutoPilotQueueMessage", context.INI_AutoPilotQueueMessage},
                    {"PythonAgentPath", context.INI_PythonAgentPath},
                    {"Language1", context.INI_Language1},
                    {"Language2", context.INI_Language2},
                    {"DoubleS", context.INI_DoubleS.ToString()},
                    {"Clean", context.INI_Clean.ToString()},
                    {"Ignore", context.INI_Ignore.ToString()},
                    {"Location", context.INI_Location},
                    {"NoEmDash", context.INI_NoDash.ToString()},
                    {"DefaultPrefix", context.INI_DefaultPrefix},
                    {"MarkdownBubbles", context.INI_MarkdownBubbles.ToString()},
                    {"KeepFormat1", context.INI_KeepFormat1.ToString()},
                    {"MarkdownConvert", context.INI_MarkdownConvert.ToString()},
                    {"ReplaceText1", context.INI_ReplaceText1.ToString()},
                    {"KeepFormat2", context.INI_KeepFormat2.ToString()},
                    {"KeepFormatCap", context.INI_KeepFormatCap.ToString()},
                    {"KeepParaFormatInline", context.INI_KeepParaFormatInline.ToString()},
                    {"ReplaceText2", context.INI_ReplaceText2.ToString()},
                    {"ReplaceText2Override", context.INI_ReplaceText2Override},
                    {"DoMarkupOutlook", context.INI_DoMarkupOutlook.ToString()},
                    {"DoMarkupWord", context.INI_DoMarkupWord.ToString()},
                    {"MarkupMethodOutlook", context.INI_MarkupMethodOutlook.ToString()},
                    {"MarkupDiffCap", context.INI_MarkupDiffCap.ToString()},
                    {"MarkupRegexCap", context.INI_MarkupRegexCap.ToString()},
                    {"ChunkOCR", context.INI_ChunkOCR.ToString()},
                    {"ChatCap", context.INI_ChatCap.ToString()},
                    {"APIDebug", context.INI_APIDebug.ToString()},
                    {"Crashlog", context.INI_Crashlog.ToString()},
                    {"UseHostColorOutlook", context.INI_UseHostColorOutlook.ToString()},
                    {"AutoPilotAutoStart", context.INI_AutoPilotAutoStart.ToString()},
                    {"AutoPilotSchedulerLocalChat", context.INI_AutoPilotSchedulerLocalChat.ToString()},
                    {"APIKeyEncrypted", context.INI_APIEncrypted.ToString()},
                    {"SecondAPI", context.INI_SecondAPI.ToString()},
                    {"APIKey_2", context.INI_APIKeyBack_2},
                    {"Endpoint_2", context.INI_Endpoint_2},
                    {"HeaderA_2", context.INI_HeaderA_2},
                    {"HeaderB_2", context.INI_HeaderB_2},
                    {"Response_2", context.INI_Response_2},
                    {"Anon_2", context.INI_Anon_2},
                    {"TokenCount_2", context.INI_TokenCount_2},
                    {"APICall_2", context.INI_APICall_2},
                    {"APICall_Object_2", context.INI_APICall_Object_2},
                    {"Timeout_2", context.INI_Timeout_2.ToString()},
                    {"MaxOutputToken_2", context.INI_MaxOutputToken_2.ToString()},
                    {"Temperature_2", context.INI_Temperature_2},
                    {"Model_2", context.INI_Model_2},
                    {"APIKeyEncrypted_2", context.INI_APIEncrypted_2.ToString()},
                    {"APIKeyPrefix_2", context.INI_APIKeyPrefix_2},
                    {"OAuth2", context.INI_OAuth2.ToString()},
                    {"OAuth2ClientMail", context.INI_OAuth2ClientMail},
                    {"OAuth2Scopes", context.INI_OAuth2Scopes},
                    {"OAuth2Endpoint", context.INI_OAuth2Endpoint},
                    {"OAuth2ATExpiry", context.INI_OAuth2ATExpiry.ToString()},
                    {"OAuth2_2", context.INI_OAuth2_2.ToString()},
                    {"OAuth2ClientMail_2", context.INI_OAuth2ClientMail_2},
                    {"OAuth2Scopes_2", context.INI_OAuth2Scopes_2},
                    {"OAuth2Endpoint_2", context.INI_OAuth2Endpoint_2},
                    {"OAuth2ATExpiry_2", context.INI_OAuth2ATExpiry_2.ToString()},
                    {"M365ClientID", context.INI_M365ClientId},
                    {"M365TenantID", context.INI_M365TenantId},
                    {"M365Scopes", context.INI_M365Scopes},
                    {"ISearch", context.INI_ISearch.ToString()},
                    {"ISearch_Approve", context.INI_ISearch_Approve.ToString()},
                    {"ISearch_URL", context.INI_ISearch_URL},
                    {"ISearch_ResponseMask1", context.INI_ISearch_ResponseMask1},
                    {"ISearch_ResponseMask2", context.INI_ISearch_ResponseMask2},
                    {"ISearch_ResponseURLStart", context.INI_ISearch_ResponseURLStart},
                    {"ISearch_Name", context.INI_ISearch_Name},
                    {"ISearch_Tries", context.INI_ISearch_Tries.ToString()},
                    {"ISearch_Results", context.INI_ISearch_Results.ToString()},
                    {"ISearch_MaxDepth", context.INI_ISearch_MaxDepth.ToString()},
                    {"ISearch_Timeout", context.INI_ISearch_Timeout.ToString()},
                    {"ISearch_SearchTerm_SP", context.INI_ISearch_SearchTerm_SP},
                    {"ISearch_Apply_SP", context.INI_ISearch_Apply_SP},
                    {"ISearch_Apply_SP_Markup", context.INI_ISearch_Apply_SP_Markup},
                    {"Lib", context.INI_Lib.ToString()},
                    {"Lib_File", context.INI_Lib_File},
                    {"Lib_Timeout", context.INI_Lib_Timeout.ToString()},
                    {"Lib_Find_SP", context.INI_Lib_Find_SP},
                    {"Lib_Apply_SP", context.INI_Lib_Apply_SP},
                    {"Lib_Apply_SP_Markup", context.INI_Lib_Apply_SP_Markup},
                    {"MarkupMethodHelper", context.INI_MarkupMethodHelper.ToString()},
                    {"MarkupMethodWord", context.INI_MarkupMethodWord.ToString()},
                    {"MarkupMethodWordOverride", context.INI_MarkupMethodWordOverride},
                    {"MarkupMethodOutlookOverride", context.INI_MarkupMethodOutlookOverride},
                    {"MarkupAuthor", context.INI_MarkupAuthor},
                    {"SimpleMenuOverride", context.INI_SimpleMenuOverride.ToString()},
                    {"SimpleMenuHide", context.INI_SimpleMenuHide},
                    {"SimpleMenuDefault", context.INI_SimpleMenuDefault.ToString()},
                    {"MenuBlock", context.INI_MenuBlock},
                    {"LogRedactionTerms", context.INI_LogRedactionTerms},
                    {"WebServerBlock", context.INI_WebServerBlock.ToString()},
                    {"ShortcutsWordExcel", context.INI_ShortcutsWordExcel},
                    {"ContextMenu", context.INI_ContextMenu.ToString()},
                    {"NoLocalConfig", context.INI_NoLocalConfig.ToString()},
                    {"CentralConfigClients", context.INI_CentralConfigClients},
                    {"CentralConfigPW", context.INI_CentralConfigPW},
                    {"ForceDrawioLocal", context.INI_ForceDrawioLocal.ToString()},
                    {"AllowLegacyDocFiles", context.INI_AllowLegacyDocFiles.ToString()},
                    {"JsRunDisable", context.INI_JsRunDisable.ToString()},
                    {"BrowserToolsDisable", context.INI_BrowserToolsDisable.ToString()},
                    {"PlayWrightPath", context.INI_PlayWrightPath},
                    {"PlayWrightUseLocalCache", context.INI_PlayWrightUseLocalCache.ToString()},
                    {"EnablePrivacyForSearch", context.INI_EnablePrivacyForSearch.ToString()},
                    {"UpdateCheckInterval", context.INI_UpdateCheckInterval.ToString()},
                    {"UpdatePath", context.INI_UpdatePath},
                    {"HelpMeInkyPath", context.INI_HelpMeInkyPath},
                    {"DiscussInkyPath", context.INI_DiscussInkyPath},
                    {"DiscussInkyPathLocal", context.INI_DiscussInkyPathLocal},
                    {"RedactionInstructionsPath", context.INI_RedactionInstructionsPath},
                    {"RedactionInstructionsPathLocal", context.INI_RedactionInstructionsPathLocal},
                    {"ExtractorPath", context.INI_ExtractorPath},
                    {"ExtractorPathLocal", context.INI_ExtractorPathLocal},
                    {"TabularReviewPath", context.INI_TabularReviewPath},
                    {"TabularReviewPathLocal", context.INI_TabularReviewPathLocal},
                    {"RenameLibPath", context.INI_RenameLibPath},
                    {"RenameLibPathLocal", context.INI_RenameLibPathLocal},
                    {"MailMoverPath", context.INI_MailMoverPath},
                    {"MailMoverPathLocal", context.INI_MailMoverPathLocal},
                    {"DataCollectorPath", context.INI_DataCollectorPath},
                    {"SpeechModelPath", context.INI_SpeechModelPath},
                    {"LocalModelPath", context.INI_LocalModelPath},
                    {"DictionaryPath", context.INI_DictionaryPath},
                    {"DictionaryPathLocal", context.INI_DictionaryPathLocal},
                    {"DictionarySegmentPrompt", context.INI_DictionarySegmentPrompt.ToString()},
                    {"STT_Google", context.INI_STT_Google},
                    {"STT_Google_ProjectID", context.INI_STT_Google_ProjectID},
                    {"STT_OpenAI", context.INI_STT_OpenAI},
                    {"STT_Azure", context.INI_STT_Azure},
                    {"STT_Azure_SpeechKey", context.INI_STT_Azure_SpeechKey},
                    {"TTSEndpoint", context.INI_TTSEndpoint},
                    {"PromptLib", context.INI_PromptLibPath},
                    {"PromptLibLocal", context.INI_PromptLibPathLocal},
                    {"PromptLib_Transcript", context.INI_PromptLibPath_Transcript},
                    {"MyStylePath", context.INI_MyStylePath},
                    {"AlternateModelPath", context.INI_AlternateModelPath},
                    {"SpecialServicePath", context.INI_SpecialServicePath},
                    {"FindClausePath", context.INI_FindClausePath},
                    {"FindClausePathLocal", context.INI_FindClausePathLocal},
                    {"AgentResourcesPath", context.INI_AgentResourcesPath},
                    {"AgentResourcesPathLocal", context.INI_AgentResourcesPathLocal},
                    {"WebAgentPath", context.INI_WebAgentPath},
                    {"WebAgentPathLocal", context.INI_WebAgentPathLocal},
                    {"SnapshotLibPath", context.INI_SnapshotLibPath},
                    {"SnapshotLibPathLocal", context.INI_SnapshotLibPathLocal},
                    {"DocCheckPath", context.INI_DocCheckPath},
                    {"DocCheckPathLocal", context.INI_DocCheckPathLocal},
                    {"DocStylePath", context.INI_DocStylePath},
                    {"DocStylePathLocal", context.INI_DocStylePathLocal},
                    {"HttpStack", context.INI_HttpStack},
                    {"BrandingName", context.INI_BrandingName},
                    {"LogoPath", context.INI_LogoPath},
                    {"LogoPathMedium", context.INI_LogoPathMedium},
                    {"LogoPathLarge", context.INI_LogoPathLarge},
                    {"SP_Translate", context.SP_Translate},
                    {"SP_Translate_Multi", context.SP_Translate_Multi},
                    {"SP_Translate_Multi_Source", context.SP_Translate_Multi_Source},
                    {"SP_Translate_Document", context.SP_Translate_Document},
                    {"SP_Translate_Style_Close", context.SP_Translate_Style_Close},
                    {"SP_Translate_Style_Natural", context.SP_Translate_Style_Natural},
                    {"SP_Translate_Style_Adapt", context.SP_Translate_Style_Adapt},
                    {"SP_Translate_Length_Flexible", context.SP_Translate_Length_Flexible},
                    {"SP_Translate_Length_Similar", context.SP_Translate_Length_Similar},
                    {"SP_Translate_Length_Fit", context.SP_Translate_Length_Fit},
                    {"SP_Translate_Pdf_Line", context.SP_Translate_Pdf_Line},
                    {"SP_Translate_Pdf_Group", context.SP_Translate_Pdf_Group},
                    {"SP_Translate_Pdf_Retry", context.SP_Translate_Pdf_Retry},
                    {"SP_Translate_Office_Retry", context.SP_Translate_Office_Retry},
                    {"SP_Correct", context.SP_Correct},
                    {"SP_Correct_Document", context.SP_Correct_Document},
                    {"SP_Improve", context.SP_Improve},
                    {"SP_Explain", context.SP_Explain},
                    {"SP_FindClause", context.SP_FindClause},
                    {"SP_FindClause_Clean", context.SP_FindClause_Clean},
                    {"SP_ApplyDocStyle", context.SP_ApplyDocStyle},
                    {"SP_ApplyDocStyle_NumberingHint", context.SP_ApplyDocStyle_NumberingHint},
                    {"SP_DocCheck_Clause", context.SP_DocCheck_Clause},
                    {"SP_DocCheck_MultiClause", context.SP_DocCheck_MultiClause},
                    {"SP_DocCheck_MultiClauseSum", context.SP_DocCheck_MultiClauseSum},
                    {"SP_DocCheck_MultiClauseSum_Bubbles", context.SP_DocCheck_MultiClauseSum_Bubbles},
                    {"SP_SuggestTitles", context.SP_SuggestTitles},
                    {"SP_Friendly", context.SP_Friendly},
                    {"SP_Convincing", context.SP_Convincing},
                    {"SP_NoFillers", context.SP_NoFillers},
                    {"SP_Compact", context.SP_Compact},
                    {"SP_Podcast", context.SP_Podcast},
                    {"SP_MyStyle_Word", context.SP_MyStyle_Word},
                    {"SP_MyStyle_Outlook", context.SP_MyStyle_Outlook},
                    {"SP_MyStyle_Apply", context.SP_MyStyle_Apply},
                    {"SP_Shorten", context.SP_Shorten},
                    {"SP_Filibuster", context.SP_Filibuster},
                    {"SP_ArgueAgainst", context.SP_ArgueAgainst},
                    {"SP_InsertClipboard", context.SP_InsertClipboard},
                    {"SP_Summarize", context.SP_Summarize},
                    {"SP_Markup", context.SP_Markup},
                    {"SP_JustifyMarkup", context.SP_JustifyMarkup},
                    {"SP_MailReply", context.SP_MailReply},
                    {"SP_MailSumup", context.SP_MailSumup},
                    {"SP_MailSumup2", context.SP_MailSumup2},
                    {"SP_AIMailSearch1", context.SP_AIMailSearch1},
                    {"SP_AIMailSearch2", context.SP_AIMailSearch2},
                    {"SP_AIMailSearch3", context.SP_AIMailSearch3},
                    {"SP_FreestyleText", context.SP_FreestyleText},
                    {"SP_FreestyleNoText", context.SP_FreestyleNoText},
                    {"SP_Freestyle_Document", context.SP_Freestyle_Document},
                    {"SP_SwitchParty", context.SP_SwitchParty},
                    {"SP_Anonymize", context.SP_Anonymize},
                    {"SP_SwitchParty_Document", context.SP_SwitchParty_Document},
                    {"SP_Anonymize_Document", context.SP_Anonymize_Document},
                    {"SP_Rename", context.SP_Rename},
                    {"SP_Regex", context.SP_Regex},
                    {"SP_RemoveClutter", context.SP_RemoveClutter},
                    {"SP_Redact", context.SP_Redact},
                    {"SP_CheckforII", context.SP_CheckforII},
                    {"SP_CheckforPhishing", context.SP_CheckforPhishing},
                    {"SP_Extract", context.SP_Extract},
                    {"SP_ExtractBuilder", context.SP_ExtractBuilder},
                    {"SP_ExtractSchema", context.SP_ExtractSchema},
                    {"SP_MergeDateRows", context.SP_MergeDateRows},
                    {"SP_ContextSearch", context.SP_ContextSearch},
                    {"SP_ContextSearchMulti", context.SP_ContextSearchMulti},
                    {"SP_RangeOfCells", context.SP_RangeOfCells},
                    {"SP_ParseFile", context.SP_ParseFile},
                    {"SP_Ignore", context.SP_Ignore},
                    {"SP_WriteNeatly", context.SP_WriteNeatly},
                    {"SP_Add_KeepFormulasIntact", context.SP_Add_KeepFormulasIntact},
                    {"SP_Add_KeepHTMLIntact", context.SP_Add_KeepHTMLIntact},
                    {"SP_Add_KeepInlineIntact", context.SP_Add_KeepInlineIntact},
                    {"SP_Add_NoMarkdown", context.SP_Add_NoMarkdown},
                    {"SP_Add_Bubbles", context.SP_Add_Bubbles},
                    {"SP_Add_BubblesReply", context.SP_Add_BubblesReply},
                    {"SP_Add_BubblesExtract", context.SP_Add_BubblesExtract},
                    {"SP_Add_Bubbles_Format", context.SP_Add_Bubbles_Format},
                    {"SP_Add_Batch", context.SP_Add_Batch},
                    {"SP_Add_Tooling", context.SP_Add_Tooling},
                    {"SP_Add_Markers", context.SP_Add_Markers},
                    {"SP_Add_Slides", context.SP_Add_Slides},
                    {"SP_Add_Chart", context.SP_Add_Chart},
                    {"SP_Add_Chart_App", context.SP_Add_Chart_App},
                    {"SP_Add_PrivacyProtection", context.SP_Add_PrivacyProtection},
                    {"SP_BubblesExcel", context.SP_BubblesExcel},
                    {"SP_Add_Revisions", context.SP_Add_Revisions},
                    {"SP_MarkupRegex", context.SP_MarkupRegex},
                    {"SP_ChatWord", context.SP_ChatWord},
                    {"SP_HelpMe", context.SP_HelpMe},
                    {"SP_DiscussThis_SortOut", context.SP_DiscussThis_SortOut},
                    {"SP_DiscussThis_SumUp", context.SP_DiscussThis_SumUp},
                    {"SP_MailMover", context.SP_MailMover},
                    {"SP_InboxBoard", context.SP_InboxBoard},
                    {"SP_SplitPDF", context.SP_SplitPDF},
                    {"SP_ExhibitNumber", context.SP_ExhibitNumber},
                    {"SP_MarkupReview_Compliance", context.SP_MarkupReview_Compliance},
                    {"SP_MarkupReview_CrossClause", context.SP_MarkupReview_CrossClause},
                    {"SP_AutoPilot", context.SP_AutoPilot},
                    {"SP_AutoPilot_NoTools", context.SP_AutoPilot_NoTools},
                    {"SP_Chat", context.SP_Chat},
                    {"SP_Add_ChatWord_Commands", context.SP_Add_ChatWord_Commands},
                    {"SP_Add_Chat_NoCommands", context.SP_Add_Chat_NoCommands},
                    {"SP_ChatExcel", context.SP_ChatExcel},
                    {"SP_Add_ChatExcel_Commands", context.SP_Add_ChatExcel_Commands},
                    {"SP_FindPrompts", context.SP_FindPrompts},
                    {"SP_MergePrompt", context.SP_MergePrompt},
                    {"SP_MergePrompt2", context.SP_MergePrompt2},
                    {"SP_Add_MergePrompt", context.SP_Add_MergePrompt},
                    {"SP_Add_InkyMemory", context.SP_Add_InkyMemory},
                    {"InkyAutoOutlookDefault", context.INI_InkyAutoOutlookDefault.ToString()},
                    {"InkyAutoWordDefault", context.INI_InkyAutoWordDefault.ToString()},
                    {"InkyMemoryCap", context.INI_InkyMemoryCap.ToString()},
                    {"NoHelperDownload", context.INI_NoHelperDownload.ToString()},
                    {"AutoPilot", context.INI_AutoPilot},
                    {"ToolingLogWindow", context.INI_ToolingLogWindow.ToString()},
                    {"ToolingDryRun", context.INI_ToolingDryRun.ToString()},
                    {"ToolingMaximumIterations", context.INI_ToolingMaximumIterations.ToString()},
                    {"AutoPilotLogDiagnosticsMaxInputChars", context.INI_AutoPilotLogDiagnosticsMaxInputChars.ToString()},
                    {"TextAnalyzeMaxSourceChars", context.INI_TextAnalyzeMaxSourceChars.ToString()},
                    {"TextAnalyzeMaxInstructionChars", context.INI_TextAnalyzeMaxInstructionChars.ToString()},
                    {"TextAnalyzeMaxAdditionalContextChars", context.INI_TextAnalyzeMaxAdditionalContextChars.ToString()},
                    {"ToolResponseRecoveryBudgetChars", context.INI_ToolResponseRecoveryBudgetChars.ToString()},
                    {"ToolResponseCompactOnlyAfterEmpty", context.INI_ToolResponseCompactOnlyAfterEmpty.ToString()},
                    {"ToolResponseKeepRecentFullCount", context.INI_ToolResponseKeepRecentFullCount.ToString()},
                    {"ToolResultReferenceThresholdChars", context.INI_ToolResultReferenceThresholdChars.ToString()},
                    {"ToolResultReferencePreviewChars", context.INI_ToolResultReferencePreviewChars.ToString()},
                    {"SubAgentLargeToolResponseThresholdChars", context.INI_SubAgentLargeToolResponseThresholdChars.ToString()},
                    {"SubAgentLargeToolResponseExcerptChars", context.INI_SubAgentLargeToolResponseExcerptChars.ToString()},
                    {"ContextExpandDefaultChars", context.INI_ContextExpandDefaultChars.ToString()},
                    {"ContextExpandMaxChars", context.INI_ContextExpandMaxChars.ToString()},
                    {"EvidenceReplayCoreMaxChars", context.INI_EvidenceReplayCoreMaxChars.ToString()},
                    {"EvidenceReplayMaxExactStringChars", context.INI_EvidenceReplayMaxExactStringChars.ToString()},
                    {"EvidenceReplayPreferredArrayItemProperties", context.INI_EvidenceReplayPreferredArrayItemProperties.ToString()},
                    {"ToolResponsePayloadBudgetChars", context.INI_ToolResponsePayloadBudgetChars.ToString()},
                    {"BudgetMediumCompactionThresholdChars", context.INI_BudgetMediumCompactionThresholdChars.ToString()},
                    {"BudgetAggressiveCompactionThresholdChars", context.INI_BudgetAggressiveCompactionThresholdChars.ToString()},
                    {"BudgetCompactionPreviewChars", context.INI_BudgetCompactionPreviewChars.ToString()},
                    {"UpdateIni", context.INI_UpdateIni.ToString()},
                    {"UpdateIniAllowRemote", context.INI_UpdateIniAllowRemote.ToString()},
                    {"UpdateIniNoSignature", context.INI_UpdateIniNoSignature.ToString()},
                    {"UpdateSource", context.INI_UpdateSource},
                    {"UpdateIniClients", context.INI_UpdateIniClients},
                    {"UpdateIniIgnoreOverride", context.INI_UpdateIniIgnoreOverride},
                    {"UpdateIniSilentMode", context.INI_UpdateIniSilentMode.ToString()},
                    {"UpdateIniSilentLog", context.INI_UpdateIniSilentLog.ToString()},
                    {"LicenseCounterPath", context.INI_LicenseCounterPath},
                    {"LicenseCounterMethod", context.INI_LicenseCounterMethod},
                    {"LicenseCounterIntervall", context.INI_LicenseCounterIntervall.ToString(System.Globalization.CultureInfo.InvariantCulture)},
                    {"LicenseCounterAnon", context.INI_LicenseCounterAnon.ToString()},
                    {"AssemblePath", context.INI_AssemblePath},
                    {"AssemblePathLocal", context.INI_AssemblePathLocal},
                    {"SemanticArchiveCatalogPathLocal", context.INI_SemanticArchiveCatalogPathLocal},
                    {"SemanticArchiveCatalogLibraryPath", context.INI_SemanticArchiveCatalogLibraryPath},
                    {"KnowledgeStorePath", context.INI_KnowledgeStorePath},
                    {"KnowledgeStorePathLocal", context.INI_KnowledgeStorePathLocal},
                    {"KnowledgeStoreOwner", context.INI_KnowledgeStoreOwner},
                    {"KnowledgeStoreUseLLMIndex", context.INI_KnowledgeStoreUseLLMIndex.ToString()},
                    {"SemanticArchiveBackgroundIndexingEnabled", semanticArchiveConfigured.BackgroundEnabled.ToString()},
                    {"SemanticArchiveBackgroundIndexingWindow", semanticArchiveConfigured.BackgroundWindow},
                    {"SemanticArchivePermissionMaintenanceEnabled", semanticArchiveConfigured.PermissionEnabled.ToString()},
                    {"SemanticArchivePermissionMaintenanceWindow", semanticArchiveConfigured.PermissionWindow},
                    {"KnowledgeStoreBackgroundIndexing", context.INI_KnowledgeStoreBackgroundIndexing.ToString()},
                    {"KnowledgeStoreBackgroundIndexingWindow", context.INI_KnowledgeStoreBackgroundIndexingWindow},
                    {"FormulaInstruction", context.INI_FormulaInstruction},
                    {"AssembleExecMaxChars", context.INI_AssembleExecMaxChars.ToString()},
                    {"AssembleMaxContextSummaryChars", context.INI_AssembleMaxContextSummaryChars.ToString()},
                    {"SP_Assemble_Plan", context.SP_Assemble_Plan},
                    {"SP_Assemble_Execute", context.SP_Assemble_Execute},
                    {"SP_Assemble_Summarize", context.SP_Assemble_Summarize}
                }

                Dim KeysToSkipWhenDefault As Dictionary(Of String, Object) = GetKeysToSkipWhenDefault()

                Dim SaveToMySettings As New Dictionary(Of String, String) From {
                    {"DefaultPrefix", "DefaultPrefix"},
                    {"ReplaceText2Override", "ReplaceText2Override"},
                    {"RestrictedModelAccessCode", "RestrictedModelAccessCode"},
                    {"MarkupMethodWordOverride", "MarkupMethodWordOverride"},
                    {"MarkupMethodOutlookOverride", "MarkupMethodOutlookOverride"},
                    {"MarkupAuthor", "MarkupAuthor"},
                    {"KnowledgeStoreBackgroundIndexing", "EnableKBBackgroundIndexing"},
                    {"KnowledgeStoreBackgroundIndexingWindow", "KnowledgeStoreBackgroundIndexingWindow"},
                    {"FormulaInstruction", "FormulaInstruction"},
                    {"SimpleMenuOverride", "SimpleMenuOverride"}
                }

                ' Accumulate settings to persist to My.Settings at the end
                Dim pendingMySettings As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)

                ' Read the original ini file content
                Dim originalContent As String = System.IO.File.ReadAllText(IniFilePath)
                Dim updatedContent As New StringBuilder()
                Dim foundKeys As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)

                ' Split into lines and process each line
                Dim iniLines As String() = originalContent.Split({vbCrLf}, StringSplitOptions.None)
                For Each line As String In iniLines
                    Dim trimmedLine As String = line.Trim()

                    ' Preserve comments and empty lines
                    If String.IsNullOrEmpty(trimmedLine) OrElse trimmedLine.StartsWith(";") Then
                        updatedContent.AppendLine(line)
                        Continue For
                    End If

                    ' Process key-value pairs
                    Dim keyValue As String() = trimmedLine.Split(New Char() {"="c}, 2)
                    If keyValue.Length = 2 Then
                        Dim key As String = keyValue(0).Trim()
                        Dim value As String = keyValue(1).Trim()
                        key = SemanticArchiveConfiguration.CanonicalizeIniKey(key)
                        If SemanticArchiveConfiguration.IsGlobalKey(key) AndAlso foundKeys.Contains(key) Then Continue For

                        ' Update values for known keys
                        If expectedKeys.ContainsKey(key) Then
                            value = expectedKeys(key)
                        End If

                        foundKeys.Add(key)

                        ' If this key should be stored in My.Settings, queue it and do NOT write to the file
                        If SaveToMySettings.ContainsKey(key) Then
                            Dim settingsKey As String = SaveToMySettings(key)
                            pendingMySettings(settingsKey) = value
                            ' Skip writing this key to the file
                            Continue For
                        End If

                        ' Write the updated key-value pair
                        updatedContent.AppendLine($"{key} = {value}")
                    Else
                        ' Preserve lines that are not key-value pairs
                        updatedContent.AppendLine(line)
                    End If
                Next

                ' Add missing keys to the updated content
                For Each key In expectedKeys.Keys.Except(foundKeys, StringComparer.OrdinalIgnoreCase)
                    Dim value As String = expectedKeys(key)

                    ' If this key is mapped to My.Settings, store there only (respecting default-skip behavior)
                    If SaveToMySettings.ContainsKey(key) Then
                        If IsDefaultValue(key, value, KeysToSkipWhenDefault) Then
                            ' Skip adding default to settings to mirror previous "skip When Default" behavior
                        Else
                            Dim settingsKey As String = SaveToMySettings(key)
                            pendingMySettings(settingsKey) = value
                        End If
                        ' Never write mapped keys to the file
                        Continue For
                    End If


                    ' For normal keys: skip adding to file if default matches the skip rule
                    If IsDefaultValue(key, value, KeysToSkipWhenDefault) Then
                        Continue For
                    End If

                    ' Write the key-value pair to the updated content, but not for empty keys                    
                    If ShouldWriteKey(key, value, KeysToSkipWhenDefault) Then
                        updatedContent.AppendLine($"{key} = {value}")
                    End If
                Next

                ' Write the updated content to the temporary ini file
                System.IO.File.WriteAllText(TempIniFilePath, updatedContent.ToString())

                ' Replace the original file with the updated file
                ' Ensure the target directory exists
                Dim targetDir As String = System.IO.Path.GetDirectoryName(DefaultPath)
                If Not System.IO.Directory.Exists(targetDir) Then
                    System.IO.Directory.CreateDirectory(targetDir)
                End If

                ' Create a timestamped backup before overwriting (same convention as the other INI writers)
                If System.IO.File.Exists(DefaultPath) Then
                    ConfigWizardEngine.CreateWizardBackup(DefaultPath)
                End If

                ' Delete existing file only if it exists
                If System.IO.File.Exists(DefaultPath) Then
                    System.IO.File.Delete(DefaultPath)
                End If
                System.IO.File.Move(TempIniFilePath, DefaultPath)

                ' Persist any keys mapped to My.Settings at the end
                If pendingMySettings.Count > 0 Then
                    For Each kvp In pendingMySettings
                        ' Use late-bound access to avoid requiring strongly-typed settings properties
                        Dim isBool As Boolean
                        If Boolean.TryParse(kvp.Value, isBool) Then
                            My.Settings.Item(kvp.Key) = isBool
                        ElseIf kvp.Value = "True" OrElse kvp.Value = "False" Then
                            My.Settings.Item(kvp.Key) = CBool(kvp.Value)
                        Else
                            My.Settings.Item(kvp.Key) = kvp.Value
                        End If
                    Next
                    My.Settings.Save()
                    BackupSharedUserSettingsToRegistry()
                End If

                SemanticArchiveConfiguration.SavePendingUserSettings(context)
                context.INIloaded = False

                If UsesPriorityRegistryConfiguration(context) AndAlso Not System.String.Equals(activeSource, DefaultPath, System.StringComparison.OrdinalIgnoreCase) Then
                    ShowCustomMessageBox("Your local configuration copy has been saved. The registry source keeps priority when available.")
                ElseIf IniFilePath = DefaultPath Then
                    ShowCustomMessageBox("Your configuration file has been updated.")
                Else
                    ShowCustomMessageBox("Your configuration has been saved To a local configuration file (which will be used going forward until deleted).")
                End If

                InitializeConfig(context, False, True)

            Catch ex As System.Exception
                ShowCustomMessageBox($"Error updating configuration file: {ex.Message}")
            End Try
        End Sub


        ''' <summary>
        ''' Returns the canonical dictionary of INI keys that should be skipped when their value
        ''' matches the built-in default. Used by <see cref="UpdateAppConfig"/> and
        ''' <see cref="ConfigWizardEngine.WriteIniValues"/> to avoid writing default values to disk.
        ''' </summary>
        Friend Shared Function GetKeysToSkipWhenDefault() As Dictionary(Of String, Object)
            Return New Dictionary(Of String, Object) From {
                {"ISearch_SearchTerm_SP", Default_INI_ISearch_SearchTerm_SP},
                {"ISearch_Apply_SP", Default_INI_ISearch_Apply_SP},
                {"ISearch_Apply_SP_Markup", Default_INI_ISearch_Apply_SP_Markup},
                {"SP_Translate", Default_SP_Translate},
                {"SP_Translate_Multi", Default_SP_Translate_Multi},
                {"SP_Translate_Multi_Source", Default_SP_Translate_Multi_Source},
                {"SP_Translate_Document", Default_SP_Translate_Document},
                {"SP_Translate_Style_Close", Default_SP_Translate_Style_Close},
                {"SP_Translate_Style_Natural", Default_SP_Translate_Style_Natural},
                {"SP_Translate_Style_Adapt", Default_SP_Translate_Style_Adapt},
                {"SP_Translate_Length_Flexible", Default_SP_Translate_Length_Flexible},
                {"SP_Translate_Length_Similar", Default_SP_Translate_Length_Similar},
                {"SP_Translate_Length_Fit", Default_SP_Translate_Length_Fit},
                {"SP_Translate_Pdf_Line", Default_SP_Translate_Pdf_Line},
                {"SP_Translate_Pdf_Group", Default_SP_Translate_Pdf_Group},
                {"SP_Translate_Pdf_Retry", Default_SP_Translate_Pdf_Retry},
                {"SP_Translate_Office_Retry", Default_SP_Translate_Office_Retry},
                {"SP_Correct", Default_SP_Correct},
                {"SP_Correct_Document", Default_SP_Correct_Document},
                {"SP_Improve", Default_SP_Improve},
                {"SP_Explain", Default_SP_Explain},
                {"SP_FindClause", Default_SP_FindClause},
                {"SP_FindClause_Clean", Default_SP_FindClause_Clean},
                {"SP_ApplyDocStyle", Default_SP_ApplyDocStyle},
                {"SP_ApplyDocStyle_NumberingHint", Default_SP_ApplyDocStyle_NumberingHint},
                {"SP_DocCheck_Clause", Default_SP_DocCheck_Clause},
                {"SP_DocCheck_MultiClause", Default_SP_DocCheck_MultiClause},
                {"SP_DocCheck_MultiClauseSum", Default_SP_DocCheck_MulticlauseSum},
                {"SP_DocCheck_MultiClauseSum_Bubbles", Default_SP_DocCheck_MultiClauseSum_Bubbles},
                {"SP_SuggestTitles", Default_SP_SuggestTitles},
                {"SP_Friendly", Default_SP_Friendly},
                {"SP_Convincing", Default_SP_Convincing},
                {"SP_NoFillers", Default_SP_NoFillers},
                {"SP_Compact", Default_SP_Compact},
                {"SP_Podcast", Default_SP_Podcast},
                {"SP_MyStyle_Word", Default_SP_MyStyle_Word},
                {"SP_MyStyle_Outlook", Default_SP_MyStyle_Outlook},
                {"SP_MyStyle_Apply", Default_SP_MyStyle_Apply},
                {"SP_Shorten", Default_SP_Shorten},
                {"SP_Filibuster", Default_SP_Filibuster},
                {"SP_ArgueAgainst", Default_SP_ArgueAgainst},
                {"SP_InsertClipboard", Default_SP_InsertClipboard},
                {"SP_Summarize", Default_SP_Summarize},
                {"SP_Markup", Default_SP_Markup},
                {"SP_JustifyMarkup", Default_SP_JustifyMarkup},
                {"SP_MailReply", Default_SP_MailReply},
                {"SP_MailSumup", Default_SP_MailSumup},
                {"SP_MailSumup2", Default_SP_MailSumup2},
                {"SP_AIMailSearch1", Default_SP_AIMailSearch1},
                {"SP_AIMailSearch2", Default_SP_AIMailsearch2},
                {"SP_AIMailSearch3", Default_SP_AIMailsearch3},
                {"SP_FreestyleText", Default_SP_FreestyleText},
                {"SP_FreestyleNoText", Default_SP_FreestyleNoText},
                {"SP_Freestyle_Document", Default_SP_Freestyle_Document},
                {"SP_SwitchParty", Default_SP_SwitchParty},
                {"SP_Anonymize", Default_SP_Anonymize},
                {"SP_SwitchParty_Document", Default_SP_SwitchParty_Document},
                {"SP_Anonymize_Document", Default_SP_Anonymize_Document},
                {"SP_Rename", Default_SP_Rename},
                {"SP_Regex", Default_SP_Regex},
                {"SP_RemoveClutter", Default_SP_RemoveClutter},
                {"SP_Redact", Default_SP_Redact},
                {"SP_CheckforII", Default_SP_CheckforII},
                {"SP_CheckforPhishing", Default_SP_CheckforPhishing},
                {"SP_Extract", Default_SP_Extract},
                {"SP_ExtractBuilder", Default_SP_ExtractBuilder},
                {"SP_ExtractSchema", Default_SP_ExtractSchema},
                {"SP_MergeDateRows", Default_SP_MergeDateRows},
                {"SP_ContextSearch", Default_SP_ContextSearch},
                {"SP_ContextSearchMulti", Default_SP_ContextSearchMulti},
                {"SP_RangeOfCells", Default_SP_RangeOfCells},
                {"SP_ParseFile", Default_SP_ParseFile},
                {"SP_Ignore", Default_SP_Ignore},
                {"SP_WriteNeatly", Default_SP_WriteNeatly},
                {"SP_Add_KeepFormulasIntact", Default_SP_Add_KeepFormulasIntact},
                {"SP_Add_KeepHTMLIntact", Default_SP_Add_KeepHTMLIntact},
                {"SP_Add_KeepInlineIntact", Default_SP_Add_KeepInlineIntact},
                {"SP_Add_NoMarkdown", Default_SP_Add_NoMarkdown},
                {"SP_Add_Bubbles", Default_SP_Add_Bubbles},
                {"SP_Add_BubblesReply", Default_SP_Add_BubblesReply},
                {"SP_Add_BubblesExtract", Default_SP_Add_BubblesExtract},
                {"SP_Add_Bubbles_Format", Default_SP_Add_Bubbles_Format},
                {"SP_Add_Batch", Default_SP_Add_Batch},
                {"SP_Add_Tooling", Default_SP_Add_Tooling},
                {"SP_Add_Markers", Default_SP_Add_Markers},
                {"SP_Add_Slides", Default_SP_Add_Slides},
                {"SP_Add_Chart", Default_SP_Add_Chart},
                {"SP_Add_Chart_App", Default_SP_Add_Chart_App},
                {"SP_Add_PrivacyProtection", Default_SP_Add_PrivacyProtection},
                {"SP_BubblesExcel", Default_SP_BubblesExcel},
                {"SP_Add_Revisions", Default_SP_Add_Revisions},
                {"SP_MarkupRegex", Default_SP_MarkupRegex},
                {"SP_ChatWord", Default_SP_ChatWord},
                {"SP_HelpMe", Default_SP_HelpMe},
                {"SP_DiscussThis_SortOut", Default_SP_DiscussThis_SortOut},
                {"SP_DiscussThis_SumUp", Default_SP_DiscussThis_Sumup},
                {"SP_MailMover", Default_SP_MailMover},
                {"SP_InboxBoard", Default_SP_InboxBoard},
                {"SP_SplitPDF", Default_SP_SplitPDF},
                {"SP_ExhibitNumber", Default_SP_ExhibitNumber},
                {"SP_MarkupReview_Compliance", Default_SP_MarkupReview_Compliance},
                {"SP_MarkupReview_CrossClause", Default_SP_MarkupReview_CrossClause},
                {"SP_AutoPilot", Default_SP_AutoPilot},
                {"SP_AutoPilot_NoTools", Default_SP_AutoPilot_NoTools},
                {"SP_Chat", Default_SP_Chat},
                {"SP_Add_ChatWord_Commands", Default_SP_Add_ChatWord_Commands},
                {"SP_Add_Chat_NoCommands", Default_SP_Add_Chat_NoCommands},
                {"SP_ChatExcel", Default_SP_ChatExcel},
                {"SP_Add_ChatExcel_Commands", Default_SP_Add_ChatExcel_Commands},
                {"SP_FindPrompts", Default_SP_FindPrompts},
                {"SP_Add_MergePrompt", Default_SP_Add_MergePrompt},
                {"SP_MergePrompt", Default_SP_MergePrompt},
                {"SP_MergePrompt2", Default_SP_MergePrompt2},
                {"SP_Add_InkyMemory", Default_SP_Add_InkyMemory},
                {"InkyAutoOutlookDefault", DEFAULT_INKY_AUTO_OUTLOOK},
                {"InkyAutoWordDefault", DEFAULT_INKY_AUTO_WORD},
                {"InkyMemoryCap", DEFAULT_INKY_MEMORY_CAP},
                {"Temperature", DEFAULT_TEMPERATURE},
                {"Timeout", DEFAULT_TIMEOUT_LONG},
                {"MaxOutputToken", DEFAULT_MAX_OUTPUT_TOKEN},
                {"Temperature_2", DEFAULT_TEMPERATURE},
                {"Timeout_2", DEFAULT_TIMEOUT_LONG},
                {"MaxOutputToken_2", DEFAULT_MAX_OUTPUT_TOKEN_2},
                {"OAuth2ATExpiry_2", DEFAULT_OAUTH2_AT_EXPIRY_2},
                {"Language1", DEFAULT_LANGUAGE_1},
                {"Language2", DEFAULT_LANGUAGE_2},
                {"KeepFormatCap", DEFAULT_KEEPFORMAT_CAP},
                {"MarkupMethodHelper", DEFAULT_MARKUP_METHOD_HELPER},
                {"MarkupMethodWord", DEFAULT_MARKUP_METHOD_WORD},
                {"MarkupMethodOutlook", DEFAULT_MARKUP_METHOD_OUTLOOK},
                {"MarkupDiffCap", DEFAULT_MARKUP_DIFF_CAP},
                {"MarkupRegexCap", DEFAULT_MARKUP_REGEX_CAP},
                {"ChunkOCR", DEFAULT_CHUNK_OCR_PAGES},
                {"ChatCap", DEFAULT_CHAT_CAP},
                {"Lib_Timeout", DEFAULT_TIMEOUT_LIB},
                {"WebServerBlock", DEFAULT_WEB_SERVER_BLOCK},
                {"HelpMeInkyPath", Default_HelpMeInkyPath},
                {"UpdateIniSilentMode", DEFAULT_UPDATE_INI_SILENT_MODE},
                {"ReplaceText1", DEFAULT_BOOL_REPLACETEXT1},
                {"MarkdownConvert", DEFAULT_BOOL_MARKDOWNCONVERT},
                {"ReplaceText2", DEFAULT_BOOL_REPLACETEXT2},
                {"DoMarkupOutlook", DEFAULT_BOOL_DOMARKUPOUTLOOK},
                {"DoMarkupWord", DEFAULT_BOOL_DOMARKUPWORD},
                {"ContextMenu", DEFAULT_BOOL_CONTEXTMENU},
                {"ISearch", DEFAULT_BOOL_ISEARCH_ENABLED},
                {"ToolingLogWindow", DEFAULT_BOOL_TOOLINGLOGWINDOW},
                {"ToolingMaximumIterations", DEFAULT_TOOLING_MAXIMUMITERATIONS},
                {"AutoPilotLogDiagnosticsMaxInputChars", DEFAULT_AUTO_PILOT_LOG_DIAGNOSTICS_MAX_INPUT_CHARS},
                {"TextAnalyzeMaxSourceChars", DEFAULT_TEXT_ANALYZE_MAX_SOURCE_CHARS},
                {"TextAnalyzeMaxInstructionChars", DEFAULT_TEXT_ANALYZE_MAX_INSTRUCTION_CHARS},
                {"TextAnalyzeMaxAdditionalContextChars", DEFAULT_TEXT_ANALYZE_MAX_ADDITIONAL_CONTEXT_CHARS},
                {"ToolResponseRecoveryBudgetChars", DEFAULT_TOOL_RESPONSE_RECOVERY_BUDGET_CHARS},
                {"ToolResponseCompactOnlyAfterEmpty", DEFAULT_TOOL_RESPONSE_COMPACT_ONLY_AFTER_EMPTY},
                {"ToolResponseKeepRecentFullCount", DEFAULT_TOOL_RESPONSE_KEEP_RECENT_FULL_COUNT},
                {"ToolResultReferenceThresholdChars", DEFAULT_TOOL_RESULT_REFERENCE_THRESHOLD_CHARS},
                {"ToolResultReferencePreviewChars", DEFAULT_TOOL_RESULT_REFERENCE_PREVIEW_CHARS},
                {"SubAgentLargeToolResponseThresholdChars", DEFAULT_SUB_AGENT_LARGE_TOOL_RESPONSE_THRESHOLD_CHARS},
                {"SubAgentLargeToolResponseExcerptChars", DEFAULT_SUB_AGENT_LARGE_TOOL_RESPONSE_EXCERPT_CHARS},
                {"ContextExpandDefaultChars", DEFAULT_CONTEXT_EXPAND_DEFAULT_CHARS},
                {"ContextExpandMaxChars", DEFAULT_CONTEXT_EXPAND_MAX_CHARS},
                {"EvidenceReplayCoreMaxChars", DEFAULT_EVIDENCE_REPLAY_CORE_MAX_CHARS},
                {"EvidenceReplayMaxExactStringChars", DEFAULT_EVIDENCE_REPLAY_MAX_EXACT_STRING_CHARS},
                {"EvidenceReplayPreferredArrayItemProperties", DEFAULT_EVIDENCE_REPLAY_PREFERRED_ARRAY_ITEM_PROPERTIES},
                {"ToolResponsePayloadBudgetChars", DEFAULT_TOOL_RESPONSE_PAYLOAD_BUDGET_CHARS},
                {"BudgetMediumCompactionThresholdChars", DEFAULT_BUDGET_MEDIUM_COMPACTION_THRESHOLD_CHARS},
                {"BudgetAggressiveCompactionThresholdChars", DEFAULT_BUDGET_AGGRESSIVE_COMPACTION_THRESHOLD_CHARS},
                {"BudgetCompactionPreviewChars", DEFAULT_BUDGET_COMPACTION_PREVIEW_CHARS},
                {"UpdateIni", DEFAULT_BOOL_UPDATEINI},
                {"UpdateIniAllowRemote", DEFAULT_BOOL_UPDATEINI_ALLOWREMOTE},
                {"UpdateIniSilentLog", DEFAULT_BOOL_UPDATEINISILENTLOG},
                {"M365Scopes", DEFAULT_M365SCOPES},
                {"ISearch_URL", DEFAULT_ISEARCH_URL},
                {"ISearch_ResponseMask1", DEFAULT_ISEARCH_RESPONSE_MASK_1},
                {"ISearch_ResponseMask2", DEFAULT_ISEARCH_RESPONSE_MASK_2},
                {"ISearch_Name", DEFAULT_ISEARCH_NAME},
                {"ISearch_Tries", ISearch_DefTries},
                {"ISearch_Results", ISearch_DefResults},
                {"ISearch_MaxDepth", ISearch_DefMaxDepth},
                {"ISearch_Timeout", ISearch_DefSearchTimeout},
                {"UpdateCheckInterval", DefaultUpdateIntervalDays},
                {"AssembleExecMaxChars", DEFAULT_ASSEMBLE_EXEC_MAX_CHARS},
                {"AssembleMaxContextSummaryChars", DEFAULT_ASSEMBLE_MAX_CONTEXT_SUMMARY_CHARS},
                {"SimpleMenuDefault", DEFAULT_SIMPLEMENUDEFAULT},
                {"SimpleMenuHide", DEFAULT_SIMPLEMENUHIDE},
                {"SP_Assemble_Plan", Default_SP_Assemble_Plan},
                {"SP_Assemble_Execute", Default_SP_Assemble_Execute},
                {"SP_Assemble_Summarize", Default_SP_Assemble_Summarize},
                {"LicenseCounterMethod", DEFAULT_LICENSECOUNTERMETHOD},
                {"LicenseCounterIntervall", DEFAULT_LICENSECOUNTERINTERVALL},
                {"LicenseCounterAnon", DEFAULT_LICENSECOUNTERANON},
                {"SemanticArchiveCatalogPathLocal", DEFAULT_SEMANTICARCHIVE_CATALOG_PATH_LOCAL},
                {"SemanticArchiveCatalogLibraryPath", DEFAULT_SEMANTICARCHIVE_CATALOG_LIBRARY_PATH},
                {"SemanticArchiveBackgroundIndexingEnabled", DEFAULT_SEMANTICARCHIVE_BACKGROUND_INDEXING_ENABLED},
                {"SemanticArchiveBackgroundIndexingWindow", DEFAULT_SEMANTICARCHIVE_BACKGROUND_INDEXING_WINDOW},
                {"SemanticArchivePermissionMaintenanceEnabled", DEFAULT_SEMANTICARCHIVE_PERMISSION_MAINTENANCE_ENABLED},
                {"SemanticArchivePermissionMaintenanceWindow", DEFAULT_SEMANTICARCHIVE_PERMISSION_MAINTENANCE_WINDOW}
            }
        End Function

        ''' <summary>
        ''' Determines whether the specified INI key/value pair represents its defined default value
        ''' and therefore should be skipped when writing the configuration file.
        ''' </summary>
        ''' <param name="key">
        ''' The INI key name to evaluate.
        ''' </param>
        ''' <param name="currentValue">
        ''' The current string value that would be written to the INI file.
        ''' </param>
        ''' <param name="defaults">
        ''' A dictionary mapping INI keys to their strongly-typed default values.
        ''' </param>
        ''' <returns>
        ''' <c>True</c> if the current value matches the default value for the specified key;
        ''' otherwise, <c>False</c>.
        ''' </returns>
        Friend Shared Function IsDefaultValue(
    ByVal key As String,
    ByVal currentValue As String,
    ByVal defaults As Dictionary(Of String, Object)
) As Boolean

            If Not defaults.ContainsKey(key) Then
                Return False
            End If

            Dim defaultValue As Object = defaults(key)

            Dim normalizedCurrent As String = NormalizeIniValue(currentValue)
            Dim normalizedDefault As String = NormalizeIniValue(defaultValue)

            Return String.Equals(normalizedCurrent, normalizedDefault, StringComparison.OrdinalIgnoreCase)
        End Function


        ''' <summary>
        ''' Normalizes an INI value or default value into a canonical string representation
        ''' suitable for reliable, culture-invariant comparison.
        ''' </summary>
        ''' <param name="value">
        ''' The value to normalize. Supported types include <see cref="String"/>,
        ''' <see cref="Boolean"/>, and numeric primitives.
        ''' </param>
        ''' <returns>
        ''' A normalized string representation of the value.
        ''' </returns>
        Friend Shared Function NormalizeIniValue(ByVal value As Object) As String
            If value Is Nothing Then
                Return String.Empty
            End If

            If TypeOf value Is Boolean Then
                Return CBool(value).ToString().ToLowerInvariant()
            End If

            If TypeOf value Is Integer OrElse
       TypeOf value Is Long OrElse
       TypeOf value Is Double OrElse
       TypeOf value Is Decimal Then
                Return System.Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture)
            End If

            Return value.ToString().Trim()
        End Function



        ''' <summary>
        ''' Determines whether an INI key should be written to disk based on its value.
        ''' </summary>
        ''' <param name="key">
        ''' The INI key name being evaluated.
        ''' </param>
        ''' <param name="value">
        ''' The value associated with the INI key. Empty or whitespace-only strings are considered invalid.
        ''' Boolean "False" values for keys not in the defaults skiplist are also skipped.
        ''' </param>
        ''' <param name="defaults">
        ''' Dictionary of keys with explicit default values. Boolean keys in this dictionary default to True;
        ''' boolean keys NOT in this dictionary default to False and should be skipped when False.
        ''' </param>
        ''' <returns>
        ''' <c>True</c> if the value should be written; otherwise, <c>False</c>.
        ''' </returns>
        Friend Shared Function ShouldWriteKey(ByVal key As String, ByVal value As String, ByVal defaults As Dictionary(Of String, Object)) As Boolean
            ' Skip empty or whitespace-only values
            If String.IsNullOrWhiteSpace(value) Then
                Return False
            End If

            ' For boolean "False" values not in the skiplist, skip writing (they default to False implicitly)
            If String.Equals(value, "False", StringComparison.OrdinalIgnoreCase) Then
                If Not defaults.ContainsKey(key) Then
                    Return False
                End If
            End If

            Return True
        End Function


        ''' <summary>
        ''' Resets the local `.ini` configuration file (at the default INI path for the current RDV) by rewriting it to
        ''' contain only keys listed in <c>expectedKeys</c>, using current values from <paramref name="context"/>.
        ''' Comment and empty lines are preserved from the original file where encountered.
        ''' </summary>
        ''' <param name="context">Shared context providing the in-memory configuration values to keep.</param>
        Public Shared Sub ResetLocalAppConfig(ByRef context As ISharedContext)
            Try
                ' Determine the path to the existing .ini file
                Dim IniFilePath As String = System.IO.Path.Combine(GetDefaultINIPath(context.RDV))
                Dim TempIniFilePath As String = ""

                ' Validate IniFilePath
                If Not System.IO.File.Exists(IniFilePath) Then
                    ShowCustomMessageBox($"The configuration file '{IniFilePath}' was not found.")
            Return
                End If

                ' Create a temporary file for the updated configuration
                TempIniFilePath = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(IniFilePath), $"{AN2}_temp.ini")

                ' Define all expected keys and their default or in-memory values --> they will remain in case of a reset of the configuration
                Dim expectedKeys As New Dictionary(Of String, String) From {
                    {"APIKey", context.INI_APIKeyBack},
                    {"Endpoint", context.INI_Endpoint},
                    {"HeaderA", context.INI_HeaderA},
                    {"HeaderB", context.INI_HeaderB},
                    {"Response", context.INI_Response},
                    {"Anon", context.INI_Anon},
                    {"TokenCount", context.INI_TokenCount},
                    {"APICall", context.INI_APICall},
                    {"APICall_Object", context.INI_APICall_Object},
                    {"Timeout", context.INI_Timeout.ToString()},
                    {"MaxOutputToken", context.INI_MaxOutputToken.ToString()},
                    {"Temperature", context.INI_Temperature},
                    {"Model", context.INI_Model},
                    {"APIKeyPrefix", context.INI_APIKeyPrefix},
                    {"APIKeyEncrypted", context.INI_APIEncrypted.ToString()},
                    {"SecondAPI", context.INI_SecondAPI.ToString()},
                    {"APIKey_2", context.INI_APIKeyBack_2},
                    {"Endpoint_2", context.INI_Endpoint_2},
                    {"HeaderA_2", context.INI_HeaderA_2},
                    {"HeaderB_2", context.INI_HeaderB_2},
                    {"Response_2", context.INI_Response_2},
                    {"Anon_2", context.INI_Anon_2},
                    {"TokenCount_2", context.INI_TokenCount_2},
                    {"APICall_2", context.INI_APICall_2},
                    {"APICall_Object_2", context.INI_APICall_Object_2},
                    {"Timeout_2", context.INI_Timeout_2.ToString()},
                    {"MaxOutputToken_2", context.INI_MaxOutputToken_2.ToString()},
                    {"Temperature_2", context.INI_Temperature_2},
                    {"Model_2", context.INI_Model_2},
                    {"APIKeyEncrypted_2", context.INI_APIEncrypted_2.ToString()},
                    {"APIKeyPrefix_2", context.INI_APIKeyPrefix_2},
                    {"OAuth2", context.INI_OAuth2.ToString()},
                    {"OAuth2ClientMail", context.INI_OAuth2ClientMail},
                    {"OAuth2Scopes", context.INI_OAuth2Scopes},
                    {"OAuth2Endpoint", context.INI_OAuth2Endpoint},
                    {"OAuth2ATExpiry", context.INI_OAuth2ATExpiry.ToString()},
                    {"OAuth2_2", context.INI_OAuth2_2.ToString()},
                    {"OAuth2ClientMail_2", context.INI_OAuth2ClientMail_2},
                    {"OAuth2Scopes_2", context.INI_OAuth2Scopes_2},
                    {"OAuth2Endpoint_2", context.INI_OAuth2Endpoint_2},
                    {"OAuth2ATExpiry_2", context.INI_OAuth2ATExpiry_2.ToString()},
                    {"SpeechModelPath", context.INI_SpeechModelPath},
                    {"LocalModelPath", context.INI_LocalModelPath},
                    {"DictionaryPath", context.INI_DictionaryPath},
                    {"DictionaryPathLocal", context.INI_DictionaryPathLocal},
                    {"DictionarySegmentPrompt", context.INI_DictionarySegmentPrompt.ToString()},
                    {"STT_Google", context.INI_STT_Google},
                    {"STT_Google_ProjectID", context.INI_STT_Google_ProjectID},
                    {"STT_OpenAI", context.INI_STT_OpenAI},
                    {"STT_Azure", context.INI_STT_Azure},
                    {"STT_Azure_SpeechKey", context.INI_STT_Azure_SpeechKey},
                    {"TTSEndpoint", context.INI_TTSEndpoint},
                    {"PromptLib", context.INI_PromptLibPath},
                    {"PromptLibLocal", context.INI_PromptLibPathLocal},
                    {"MyStylePath", context.INI_MyStylePath},
                    {"AlternateModelPath", context.INI_AlternateModelPath},
                    {"SpecialServicePath", context.INI_SpecialServicePath},
                    {"FindClausePath", context.INI_FindClausePath},
                    {"FindClausePathLocal", context.INI_FindClausePathLocal},
                    {"AgentResourcesPath", context.INI_AgentResourcesPath},
                    {"AgentResourcesPathLocal", context.INI_AgentResourcesPathLocal},
                    {"WebAgentPath", context.INI_WebAgentPath},
                    {"WebAgentPathLocal", context.INI_WebAgentPathLocal},
                    {"SnapshotLibPath", context.INI_SnapshotLibPath},
                    {"SnapshotLibPathLocal", context.INI_SnapshotLibPathLocal},
                    {"DocCheckPath", context.INI_DocCheckPath},
                    {"DocCheckPathLocal", context.INI_DocCheckPathLocal},
                    {"DocStylePath", context.INI_DocStylePath},
                    {"DocStylePathLocal", context.INI_DocStylePathLocal},
                    {"PromptLib_Transcript", context.INI_PromptLibPath_Transcript},
                    {"RedactionInstructionsPath", context.INI_RedactionInstructionsPath},
                    {"RedactionInstructionsPathLocal", context.INI_RedactionInstructionsPathLocal},
                    {"ExtractorPath", context.INI_ExtractorPath},
                    {"ExtractorPathLocal", context.INI_ExtractorPathLocal},
                    {"TabularReviewPath", context.INI_TabularReviewPath},
                    {"TabularReviewPathLocal", context.INI_TabularReviewPathLocal},
                    {"RenameLibPath", context.INI_RenameLibPath},
                    {"RenameLibPathLocal", context.INI_RenameLibPathLocal},
                    {"MailMoverPath", context.INI_MailMoverPath},
                    {"MailMoverPathLocal", context.INI_MailMoverPathLocal},
                    {"DataCollectorPath", context.INI_DataCollectorPath},
                    {"HelpMeInkyPath", context.INI_HelpMeInkyPath},
                    {"DiscussInkyPath", context.INI_DiscussInkyPath},
                    {"DiscussInkyPathLocal", context.INI_DiscussInkyPathLocal},
                    {"AssemblePath", context.INI_AssemblePath},
                    {"AssemblePathLocal", context.INI_AssemblePathLocal},
                    {"SemanticArchiveCatalogPathLocal", context.INI_SemanticArchiveCatalogPathLocal},
                    {"SemanticArchiveCatalogLibraryPath", context.INI_SemanticArchiveCatalogLibraryPath},
                    {"KnowledgeStorePath", context.INI_KnowledgeStorePath},
                    {"KnowledgeStorePathLocal", context.INI_KnowledgeStorePathLocal},
                    {"KnowledgeStoreOwner", context.INI_KnowledgeStoreOwner},
                    {"KnowledgeStoreUseLLMIndex", context.INI_KnowledgeStoreUseLLMIndex.ToString()},
                    {"AssembleExecMaxChars", context.INI_AssembleExecMaxChars.ToString()},
                    {"AssembleMaxContextSummaryChars", context.INI_AssembleMaxContextSummaryChars.ToString()},
                    {"UpdateCheckInterval", context.INI_UpdateCheckInterval.ToString()},
                    {"UpdatePath", context.INI_UpdatePath},
                    {"HttpStack", context.INI_HttpStack},
                    {"M365ClientID", context.INI_M365ClientId},
                    {"M365TenantID", context.INI_M365TenantId},
                    {"M365Scopes", context.INI_M365Scopes},
                    {"BrandingName", context.INI_BrandingName},
                    {"LogoPath", context.INI_LogoPath},
                    {"LogoPathMedium", context.INI_LogoPathMedium},
                    {"LogoPathLarge", context.INI_LogoPathLarge},
                    {"NoHelperDownload", context.INI_NoHelperDownload.ToString()},
                    {"AutoPilot", context.INI_AutoPilot},
                    {"ToolingLogWindow", context.INI_ToolingLogWindow.ToString()},
                    {"ToolingDryRun", context.INI_ToolingDryRun.ToString()},
                    {"ToolingMaximumIterations", context.INI_ToolingMaximumIterations.ToString()},
                    {"ToolResponsePayloadBudgetChars", context.INI_ToolResponsePayloadBudgetChars.ToString()},
                    {"BudgetMediumCompactionThresholdChars", context.INI_BudgetMediumCompactionThresholdChars.ToString()},
                    {"BudgetAggressiveCompactionThresholdChars", context.INI_BudgetAggressiveCompactionThresholdChars.ToString()},
                    {"BudgetCompactionPreviewChars", context.INI_BudgetCompactionPreviewChars.ToString()},
                    {"AutoPilotLogDiagnosticsMaxInputChars", context.INI_AutoPilotLogDiagnosticsMaxInputChars.ToString()},
                    {"TextAnalyzeMaxSourceChars", context.INI_TextAnalyzeMaxSourceChars.ToString()},
                    {"TextAnalyzeMaxInstructionChars", context.INI_TextAnalyzeMaxInstructionChars.ToString()},
                    {"TextAnalyzeMaxAdditionalContextChars", context.INI_TextAnalyzeMaxAdditionalContextChars.ToString()},
                    {"ToolResponseRecoveryBudgetChars", context.INI_ToolResponseRecoveryBudgetChars.ToString()},
                    {"ToolResponseCompactOnlyAfterEmpty", context.INI_ToolResponseCompactOnlyAfterEmpty.ToString()},
                    {"ToolResponseKeepRecentFullCount", context.INI_ToolResponseKeepRecentFullCount.ToString()},
                    {"ToolResultReferenceThresholdChars", context.INI_ToolResultReferenceThresholdChars.ToString()},
                    {"ToolResultReferencePreviewChars", context.INI_ToolResultReferencePreviewChars.ToString()},
                    {"SubAgentLargeToolResponseThresholdChars", context.INI_SubAgentLargeToolResponseThresholdChars.ToString()},
                    {"SubAgentLargeToolResponseExcerptChars", context.INI_SubAgentLargeToolResponseExcerptChars.ToString()},
                    {"ContextExpandDefaultChars", context.INI_ContextExpandDefaultChars.ToString()},
                    {"ContextExpandMaxChars", context.INI_ContextExpandMaxChars.ToString()},
                    {"EvidenceReplayCoreMaxChars", context.INI_EvidenceReplayCoreMaxChars.ToString()},
                    {"EvidenceReplayMaxExactStringChars", context.INI_EvidenceReplayMaxExactStringChars.ToString()},
                    {"EvidenceReplayPreferredArrayItemProperties", context.INI_EvidenceReplayPreferredArrayItemProperties.ToString()},
                    {"UpdateIni", context.INI_UpdateIni.ToString()},
                    {"UpdateIniAllowRemote", context.INI_UpdateIniAllowRemote.ToString()},
                    {"UpdateIniNoSignature", context.INI_UpdateIniNoSignature.ToString()},
                    {"UpdateSource", context.INI_UpdateSource},
                    {"UpdateIniClients", context.INI_UpdateIniClients},
                    {"UpdateIniIgnoreOverride", context.INI_UpdateIniIgnoreOverride},
                    {"UpdateIniSilentMode", context.INI_UpdateIniSilentMode.ToString()},
                    {"UpdateIniSilentLog", context.INI_UpdateIniSilentLog.ToString()},
                    {"LicenseCounterMethod", context.INI_LicenseCounterMethod},
                    {"LicenseCounterPath", context.INI_LicenseCounterPath},
                    {"LicenseCounterIntervall", context.INI_LicenseCounterIntervall.ToString(System.Globalization.CultureInfo.InvariantCulture)},
                    {"LicenseCounterAnon", context.INI_LicenseCounterAnon.ToString()},
                    {"KnowledgeStoreBackgroundIndexing", context.INI_KnowledgeStoreBackgroundIndexing.ToString()},
                    {"KnowledgeStoreBackgroundIndexingWindow", context.INI_KnowledgeStoreBackgroundIndexingWindow}
                }

                ' This reset is scoped to the INI: preserve the catalog pointer and all existing
                ' personal My.Settings choices; remove optional SA INI controls so central defaults apply.
                ' No catalog, generation, source or derived artifact is removed.
                ' Read the original ini file content
                Dim originalContent As String = System.IO.File.ReadAllText(IniFilePath)
                Dim updatedContent As New StringBuilder()
                Dim foundKeys As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)

                ' Split into lines and process each line
                Dim iniLines As String() = originalContent.Split({vbCrLf}, StringSplitOptions.None)
                For Each line As String In iniLines
                    Dim trimmedLine As String = line.Trim()

                    ' Preserve comments and empty lines
                    If String.IsNullOrEmpty(trimmedLine) OrElse trimmedLine.StartsWith(";") Then
                        updatedContent.AppendLine(line)
                        Continue For
                    End If

                    ' Process key-value pairs
                    Dim keyValue As String() = trimmedLine.Split(New Char() {"="c}, 2)
                    If keyValue.Length = 2 Then
                        Dim key As String = keyValue(0).Trim()
                        Dim value As String = keyValue(1).Trim()
                        key = SemanticArchiveConfiguration.CanonicalizeIniKey(key)
                        If SemanticArchiveConfiguration.IsOperationalKey(key) Then Continue For
                        If SemanticArchiveConfiguration.IsGlobalKey(key) AndAlso foundKeys.Contains(key) Then Continue For

                        ' Retain keys that are in the expectedKeys dictionary
                        If expectedKeys.ContainsKey(key) Then
                            value = expectedKeys(key)
                            foundKeys.Add(key)
                            updatedContent.AppendLine($"{key} = {value}")
                        End If
                    End If
                Next

                ' Add missing keys to the updated content
                For Each key In expectedKeys.Keys.Except(foundKeys)
                    updatedContent.AppendLine($"{key} = {expectedKeys(key)}")
                Next

                ' Write the updated content to the temporary ini file
                System.IO.File.WriteAllText(TempIniFilePath, updatedContent.ToString())

                ' Create a timestamped backup before overwriting (same convention as the other INI writers)
                If System.IO.File.Exists(IniFilePath) Then
                    ConfigWizardEngine.CreateWizardBackup(IniFilePath)
                End If

                ' Replace the original file with the updated file
                System.IO.File.Delete(IniFilePath)
                System.IO.File.Move(TempIniFilePath, IniFilePath)

                context.INIloaded = False

                ShowCustomMessageBox("Configuration file has been updated.")

                InitializeConfig(context, False, True)

            Catch ex As System.Exception
                ShowCustomMessageBox($"Error resetting configuration file: {ex.Message}")

            End Try
        End Sub


        ''' <summary>
        ''' Returns the resolved path of the active configuration file (<c>{AN2}.ini</c>) based on registry and default
        ''' location precedence.
        ''' </summary>
        ''' <param name="context">Shared context providing the current application identifier (<c>RDV</c>).</param>
        ''' <returns>The active configuration file path with CR characters removed.</returns>
        Public Shared Function GetActiveConfigSource(context As ISharedContext) As String
            Dim selected As PriorityConfiguration = Nothing
            If priorityConfigurations.TryGetValue(context, selected) Then Return selected.Source
            Return SelectConfigurationSource(context, False, Nothing)
        End Function

        ' A loaded central configuration and a loaded offline fallback both retain their
        ' logical source until reload. Never expose the temporary HTTPS snapshot as a write target.
        Private NotInheritable Class PriorityConfiguration
            Public ReadOnly Source As System.String
            Public ReadOnly IsCentral As System.Boolean

            Public Sub New(source As System.String, isCentral As System.Boolean)
                Me.Source = source
                Me.IsCentral = isCentral
            End Sub
        End Class

        Private Shared ReadOnly priorityConfigurations As New System.Runtime.CompilerServices.ConditionalWeakTable(Of ISharedContext, PriorityConfiguration)()

        Private Shared Function SelectConfigurationSource(context As ISharedContext, loading As System.Boolean,
                                                          ByRef content As System.String) As System.String
            Dim regPath As System.String = GetConfigurationRegistryValue(RegPath_IniPath)
            Dim appPath As System.String = GetDefaultINIPath(context.RDV)
            Dim wordPath As System.String = GetDefaultINIPath("Word")
            Dim localPath As System.String = If(System.IO.File.Exists(appPath), appPath,
                If(System.IO.File.Exists(wordPath), wordPath, Nothing))
            If regPath.Length = 0 Then Return If(localPath, appPath)
            If Not RegistryConfigurationHasPriority() Then Return If(localPath, ResolveRegistryConfigurationSource(regPath))

            Dim selected As PriorityConfiguration
            Try
                Dim central As System.String = ResolveRegistryConfigurationSource(regPath)
                ' With no fallback, keep the established missing-file/setup and error reporting paths.
                If localPath Is Nothing Then Return central
                ReadConfigurationCandidate(central, loading, content)
                selected = New PriorityConfiguration(central, True)
            Catch ex As System.Exception When IsConfigurationReadFailure(ex) AndAlso localPath IsNot Nothing
                WritePathResolutionDiagnostic("registry_configuration_local_fallback", "host=" & context.RDV, ex)
                Try
                    ReadConfigurationCandidate(localPath, loading, content)
                Catch localError As System.Exception When IsConfigurationReadFailure(localError) AndAlso
                    Not System.String.Equals(localPath, wordPath, System.StringComparison.OrdinalIgnoreCase) AndAlso System.IO.File.Exists(wordPath)
                    WritePathResolutionDiagnostic("host_configuration_word_fallback", "host=" & context.RDV, localError)
                    ReadConfigurationCandidate(wordPath, loading, content)
                    localPath = wordPath
                End Try
                selected = New PriorityConfiguration(localPath, False)
            End Try
            If loading Then priorityConfigurations.GetValue(context, Function(unused) selected)
            Return selected.Source
        End Function

        Private Shared Sub ReadConfigurationCandidate(source As System.String, loading As System.Boolean, ByRef content As System.String)
            Dim path As System.String = ConfigurationResourceLoader.ResolveForRead(source, "redink.ini")
            If loading Then
                content = System.IO.File.ReadAllText(path)
            Else
                Using stream As System.IO.FileStream = System.IO.File.OpenRead(path)
                End Using
            End If
        End Sub

        Private Shared Function IsConfigurationReadFailure(ex As System.Exception) As System.Boolean
            Return TypeOf ex Is System.IO.IOException OrElse TypeOf ex Is System.IO.InvalidDataException OrElse
                TypeOf ex Is System.UnauthorizedAccessException OrElse TypeOf ex Is System.Security.SecurityException OrElse
                TypeOf ex Is System.ArgumentException OrElse TypeOf ex Is System.NotSupportedException
        End Function

        Friend Shared Function UsesPriorityRegistryConfiguration(context As ISharedContext) As System.Boolean
            Dim selected As PriorityConfiguration = Nothing
            If priorityConfigurations.TryGetValue(context, selected) Then Return selected.IsCentral
            Return RegistryConfigurationHasPriority() AndAlso GetConfigurationRegistryValue(RegPath_IniPath).Length > 0
        End Function

        Friend Shared Function ResolveRegistryConfigurationSource(registryValue As System.String) As System.String
            Dim raw As System.String = RemoveCR(registryValue)
            If ConfigurationResourceLoader.ClassifyConfigurationSource(raw) <> ConfigurationSourceKind.FileSystem Then Return raw
            Dim expanded As System.String = ExpandEnvironmentVariables(raw)
            If expanded.Length = 0 Then Return ""
            If expanded.EndsWith(".ini", System.StringComparison.OrdinalIgnoreCase) AndAlso Not System.IO.Directory.Exists(expanded) Then Return expanded
            Return System.IO.Path.Combine(expanded, AN2 & ".ini")
        End Function

        Public Shared Function GetActiveConfigReadPath(context As ISharedContext) As String
            Return ConfigurationResourceLoader.ResolveForRead(GetActiveConfigSource(context), "redink.ini")
        End Function

        Public Shared Function GetWritableLocalConfigPath(context As ISharedContext) As String
            If context Is Nothing Then Return ""
            Return GetDefaultINIPath(context.RDV)
        End Function

        ''' <summary>
        ''' Compatibility reader returning the local read path of the active configuration.
        ''' Writers must use GetWritableLocalConfigPath instead.
        ''' </summary>
        Public Shared Function GetActiveConfigFilePath(context As ISharedContext) As String
            Return GetActiveConfigReadPath(context)
        End Function


        ''' <summary>
        ''' Shows a modal "Expert Configuration" window containing a grid of variable names and editable values.
        ''' </summary>
        ''' <param name="variableNames">List of variable names shown as read-only in the first column.</param>
        ''' <param name="variableValues">
        ''' Dictionary of variable name to current value. Values are written back as strings when saved.
        ''' If <c>Nothing</c>, a new case-insensitive dictionary is created.
        ''' </param>
        ''' <param name="context">Shared context used when resolving and editing related `.ini` files.</param>
        ''' <param name="ownerForm">Optional dialog owner.</param>
        ''' <returns>
        ''' The edited dictionary when the dialog is saved; otherwise <c>Nothing</c>.
        ''' Returns <c>Nothing</c> as well when the user chooses the "reload from disk" flow.
        ''' </returns>
        Public Shared Function ShowVariableConfigurationWindow(
        variableNames As List(Of String),
        variableValues As Dictionary(Of String, Object),
        context As ISharedContext,
        Optional ownerForm As Form = Nothing
    ) As Dictionary(Of String, Object)

            If variableValues Is Nothing Then
                variableValues = New Dictionary(Of String, Object)(StringComparer.OrdinalIgnoreCase)
            End If

            Dim abortAndReload As Boolean = False
            Dim gridTouched As Boolean = False

            Dim standardFormFont As New System.Drawing.Font("Segoe UI", 9.0F)

            ' --- Pre-measure all button texts to compute the minimum width ---
            Dim allButtonTexts As String() = {
                "Configuration Wizard", "Edit .ini Files", "Edit Lib Files",
                "Load Settings From A Source", "Save && Close", "Cancel"
            }
            Dim totalButtonsWidth As Integer = 0
            For Each btnText In allButtonTexts
                totalButtonsWidth += TextRenderer.MeasureText(btnText, standardFormFont).Width + 20 + 10 ' +20 padding, +10 margin
            Next
            totalButtonsWidth += 30 + 30 ' FlowLayoutPanel padding (15 each side) x2

            Dim minFormWidth As Integer = Math.Max(900, totalButtonsWidth)
            Dim workAreaEC = Screen.FromPoint(Cursor.Position).WorkingArea
            minFormWidth = Math.Min(minFormWidth, CInt(workAreaEC.Width * 0.9))

            Dim form As New Form() With {
                        .Text = "Expert Configuration",
                        .StartPosition = FormStartPosition.CenterScreen,
                        .ClientSize = New Size(minFormWidth, 520),
                        .Font = standardFormFont
                    }

            ' Icon / logo
            Try
                Global.SharedLibrary.SharedLibrary.SharedMethods.ApplyStandardDialogIcon(form)
            Catch
            End Try

            Dim dgv As New DataGridView() With {
                        .Dock = DockStyle.Fill,
                        .AllowUserToAddRows = False,
                        .AllowUserToDeleteRows = False,
                        .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                        .RowHeadersVisible = False,
                        .SelectionMode = DataGridViewSelectionMode.CellSelect,
                        .MultiSelect = False
                    }

            Dim colVar As New System.Windows.Forms.DataGridViewTextBoxColumn() With {
                    .HeaderText = "Variable",
                    .ReadOnly = True,
                    .Name = "colVar",
                    .FillWeight = 30
                }

            Dim colVal As New System.Windows.Forms.DataGridViewTextBoxColumn() With {
                    .HeaderText = "Value",
                    .Name = "colVal",
                    .FillWeight = 70
                }


            dgv.Columns.AddRange(colVar, colVal)

            dgv.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
            dgv.ColumnHeadersHeight = CInt(form.Font.Height * 2.4)

            For Each vName In variableNames
                Dim val As String = ""
                If variableValues.ContainsKey(vName) AndAlso variableValues(vName) IsNot Nothing Then
                    val = variableValues(vName).ToString()
                End If
                dgv.Rows.Add(vName, val)
            Next

            AddHandler dgv.CellValueChanged, Sub() gridTouched = True
            AddHandler dgv.CurrentCellDirtyStateChanged, Sub()
                                                             If dgv.IsCurrentCellDirty Then dgv.CommitEdit(DataGridViewDataErrorContexts.Commit)
                                                         End Sub

            Dim btnSaveClose As New System.Windows.Forms.Button() With {.Text = "Save && Close", .AutoSize = True, .Margin = New Padding(10)}
            Dim btnEditIni As New System.Windows.Forms.Button() With {.Text = "Edit .ini Files", .AutoSize = True, .Margin = New Padding(10)}
            Dim btnEditLibFiles As New System.Windows.Forms.Button() With {.Text = "Edit Lib Files", .AutoSize = True, .Margin = New Padding(10)}
            Dim btnCancel As New System.Windows.Forms.Button() With {.Text = "Cancel", .AutoSize = True, .Margin = New Padding(10)}
            Dim btnImportIni As New System.Windows.Forms.Button() With {.Text = "Load Settings From A Source", .AutoSize = True, .Margin = New Padding(10)}

            Dim pnlGridHost As New System.Windows.Forms.Panel() With {
            .Dock = System.Windows.Forms.DockStyle.Fill,
            .Padding = New System.Windows.Forms.Padding(15, 15, 15, 15)
                          }


            Dim pnlButtons As New FlowLayoutPanel() With {
                    .Dock = DockStyle.Bottom,
                    .FlowDirection = FlowDirection.RightToLeft,
                    .AutoSize = True,
                    .Padding = New Padding(15, 15, 15, 15),
                    .WrapContents = False
                }


            ' --- Configuration Wizard Button ---
            Dim btnWizard As New System.Windows.Forms.Button() With {
                .Text = "Configuration Wizard",
                .AutoSize = True,
                .Margin = New Padding(10),
                .Enabled = True
            }
            Dim wizardToolTip As New System.Windows.Forms.ToolTip()
            wizardToolTip.SetToolTip(btnWizard, "Opens a guided wizard to configure groups of settings (licensing, models, paths, etc.) with descriptions and validation.")

            AddHandler btnWizard.Click,
                Sub()
                    Dim wasTopMost As Boolean = form.TopMost
                    form.TopMost = False

                    Try
                        ' Load wizard definition
                        Dim wizDef = ConfigWizardEngine.LoadWizardDefinition()

                        ' Ask user which INI to edit when multiple exist (central vs local)
                        Dim iniPath As String = ConfigWizardEngine.ResolveWizardTargetPath(context, form)
                        If String.IsNullOrWhiteSpace(iniPath) Then
                            ' User cancelled the selection
                            Return
                        End If

                        ' Read current values from the selected file
                        Dim iniValues = ConfigWizardEngine.ReadIniValues(iniPath)

                        ' Show with the existing, same-thread owner. ShowDialog disables and
                        ' re-enables it automatically; do not manually disable it first.
                        Using wizForm As New ConfigWizardForm(context, wizDef, iniPath, iniValues)
                            Dim result = wizForm.ShowDialog(form)

                            If result = DialogResult.OK Then
                                ' Wizard saved changes to disk — close Expert Config and force reload
                                ' to avoid stale values in the grid conflicting with the file on disk
                                abortAndReload = True
                                form.DialogResult = DialogResult.OK
                                form.Close()
                            End If
                        End Using

                    Catch ex As Exception
                        ShowCustomMessageBox($"Configuration Wizard error: {ex.Message}")
                    Finally
                        If Not abortAndReload Then
                            form.Enabled = True
                            form.TopMost = wasTopMost
                            form.Activate()
                        End If
                    End Try
                End Sub

            pnlGridHost.Controls.Add(dgv)
            form.Controls.Add(pnlGridHost)

            ' Add buttons to the panel (RightToLeft flow, so add in reverse visual order)
            pnlButtons.Controls.Add(btnCancel)
            pnlButtons.Controls.Add(btnSaveClose)
            pnlButtons.Controls.Add(btnImportIni)
            pnlButtons.Controls.Add(btnEditLibFiles)
            pnlButtons.Controls.Add(btnEditIni)
            pnlButtons.Controls.Add(btnWizard)

            form.Controls.Add(pnlButtons)

            ' Enable / disable Import Settings button using same eligibility rules
            Try
                Dim activeIniPath As String = Nothing
                Try
                    activeIniPath = GetActiveConfigFilePath(context)
                Catch
                End Try

                Dim disableReason As String = Nothing
                Dim canImport As Boolean = True

                ' Registry-controlled INI => disable
                Try
                    If UsesPriorityRegistryConfiguration(context) Then
                        canImport = False
                    End If
                Catch
                End Try

                ' Excel / Outlook using Word INI => disable
                If canImport Then
                    Dim rdv As String = Nothing
                    Try
                        rdv = context.RDV
                    Catch
                    End Try

                    If String.Equals(rdv, "Excel", StringComparison.OrdinalIgnoreCase) OrElse
           String.Equals(rdv, "Outlook", StringComparison.OrdinalIgnoreCase) Then

                        Dim wordPath As String = Nothing
                        Try
                            wordPath = GetDefaultINIPath("Word")
                        Catch
                        End Try

                        If Not String.IsNullOrWhiteSpace(wordPath) AndAlso
               String.Equals(activeIniPath, wordPath, StringComparison.OrdinalIgnoreCase) Then
                            canImport = False
                        End If
                    End If
                End If

                btnImportIni.Enabled = canImport
            Catch
                btnImportIni.Enabled = False
            End Try


            ''' <summary>
            ''' Copies the current grid values into <c>variableValues</c> as strings by variable name.
            ''' </summary>
            Dim syncGridToDictionary As Action =
                            Sub()
                                For Each row As DataGridViewRow In dgv.Rows
                                    If row.IsNewRow Then Continue For
                                    Dim name = CStr(row.Cells("colVar").Value)
                                    Dim valueStr = CStr(If(row.Cells("colVal").Value, ""))
                                    If Not String.IsNullOrWhiteSpace(name) Then
                                        variableValues(name) = valueStr
                                    End If
                                Next
                            End Sub

            AddHandler btnEditIni.Click,
        Sub()
            ' Build selectable INI file list
            Dim fileMap As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
            Dim mainPath As String = Nothing
            Try
                mainPath = GetActiveConfigFilePath(context)
            Catch
            End Try

            If Not String.IsNullOrWhiteSpace(mainPath) AndAlso System.IO.File.Exists(mainPath) Then
                fileMap.Add($"Main ({AN2}.ini) - " & mainPath, mainPath)
            End If

            ' Default per-application INIs
            For Each kvp In DefaultINIPaths
                Dim p = ExpandEnvironmentVariables(kvp.Value)
                If System.IO.File.Exists(p) AndAlso Not fileMap.ContainsValue(p) Then
                    fileMap.Add($"{kvp.Key} - {p}", p)
                End If
            Next

            ' Alternate model path
            If Not String.IsNullOrWhiteSpace(context.INI_AlternateModelPath) Then
                Dim alt = ExpandEnvironmentVariables(context.INI_AlternateModelPath)
                If System.IO.File.Exists(alt) AndAlso Not fileMap.ContainsValue(alt) Then
                    fileMap.Add("Alternate Model - " & alt, alt)
                End If
            End If

            ' Special service path
            If Not String.IsNullOrWhiteSpace(context.INI_SpecialServicePath) Then
                Dim sp = ExpandEnvironmentVariables(context.INI_SpecialServicePath)
                If System.IO.File.Exists(sp) AndAlso Not fileMap.ContainsValue(sp) Then
                    fileMap.Add("Special Service - " & sp, sp)
                End If
            End If

            If fileMap.Count = 0 Then
                ShowCustomMessageBox("No .ini files found.")
                Exit Sub
            End If

            ' Z-order fix: temporarily disable form so selection UI is not blocked
            Dim wasTopMost = form.TopMost
            form.TopMost = False
            form.Enabled = False
            System.Windows.Forms.Application.DoEvents()

            Dim choice As String = Nothing
            Try
                choice = ShowSelectionForm("Select a .ini file to open (ESC to cancel):", "INI Files", fileMap.Keys)
            Finally
                form.Enabled = True
                form.TopMost = wasTopMost
                form.Activate()
            End Try

            If String.IsNullOrWhiteSpace(choice) OrElse Not fileMap.ContainsKey(choice) Then Exit Sub
            Dim selectedPath = fileMap(choice)

            ' Only warn about in-memory vs disk version IF the main config file was chosen
            If Not String.IsNullOrWhiteSpace(mainPath) AndAlso
               String.Equals(selectedPath, mainPath, StringComparison.OrdinalIgnoreCase) Then

                Dim proceed = ShowCustomYesNoBox(
                    "You selected the main '" & AN2 & ".ini' configuration file. " &
                    "The editor will open the on-disk version. Unsaved grid changes are NOT included unless you click 'Save && Close' first. " &
                    "Proceed opening the file?",
                    "Yes, proceed", "No, cancel")
                If proceed = 2 Then Exit Sub
            End If

            Try
                ShowTextFileEditor(selectedPath, "Editing " & selectedPath)
            Catch ex As Exception
                ShowCustomMessageBox("Could not open editor: " & ex.Message)
                Exit Sub
            End Try

            ' Post-edit logic ONLY for main config file
            If Not String.IsNullOrWhiteSpace(mainPath) AndAlso
               String.Equals(selectedPath, mainPath, StringComparison.OrdinalIgnoreCase) Then

                Dim answer = ShowCustomYesNoBox(
                    "Do you want to reload the updated '" & AN2 & ".ini' from the disk NOW (and discard any changes on the grid or in the memory)?",
                    "Yes, close and reload", "No, stay here")
                If answer = 1 Then
                    abortAndReload = True
                    form.DialogResult = DialogResult.OK
                    form.Close()
                End If
            End If
        End Sub

            AddHandler btnImportIni.Click,
                Sub()
                    ' Same Z-order handling as Edit .ini Files
                    Dim wasTopMost As Boolean = form.TopMost
                    form.TopMost = False
                    form.Enabled = False
                    System.Windows.Forms.Application.DoEvents()

                    Dim ChangesToMainConfig = False

                    Try
                        ChangesToMainConfig = IniImportManager.RunImportFromVariableConfigurationWindow(context, form)
                    Catch ex As System.Exception
                        ShowCustomMessageBox("Import failed: " & ex.Message)
                    Finally
                        form.Enabled = True
                        form.TopMost = wasTopMost
                        form.Activate()
                    End Try

                    If ChangesToMainConfig Then
                        Dim NextStep = ShowCustomYesNoBox("Your import of settings changed the main configuration file. They are not yet reflected in this table. You should close this window and reload the configuration to avoid conflicts (if you cancel, this Expert Configuration window closes without reloading). Proceed?", "Yes, close and reload", "No, stay here")
                        Select Case NextStep
                            Case 1
                                abortAndReload = True
                                form.DialogResult = DialogResult.OK
                                form.Close()
                            Case 0
                                abortAndReload = False
                                form.DialogResult = DialogResult.Cancel
                                form.Close()
                        End Select
                    End If

                End Sub

            AddHandler btnEditLibFiles.Click,
                            Sub()
                                ' Build selectable library file list from configured path variables in context.
                                ' Each entry: (FriendlyName, PathPropertyValue, IsFullPath, FilePrefix, FileExtension).
                                '   IsFullPath = True  → the variable holds the direct path to a single .txt/.json file
                                '   IsFullPath = False → the variable holds a directory; scan for files matching prefix/extension
                                '   FilePrefix         → e.g. "redink-lib-", "redink-dc-", "redink-ag-", "redink-ds-"
                                '   FileExtension      → e.g. ".txt", ".json"

                                Dim entries As New List(Of Tuple(Of String, String, Boolean, String, String)) From {
                                    Tuple.Create("Prompt Library", context.INI_PromptLibPath, True, "", ""),
                                    Tuple.Create("Prompt Library (Local)", context.INI_PromptLibPathLocal, True, "", ""),
                                    Tuple.Create("Prompt Library (Transcript)", context.INI_PromptLibPath_Transcript, True, "", ""),
                                    Tuple.Create("My Style", context.INI_MyStylePath, True, "", ""),
                                   Tuple.Create("Discuss Personas", context.INI_DiscussInkyPath, True, "", ""),
                                    Tuple.Create("Discuss Personas (Local)", context.INI_DiscussInkyPathLocal, True, "", ""),
                                    Tuple.Create("Global Dictionary", context.INI_DictionaryPath, True, "", ""),
                                    Tuple.Create("User Dictionary", context.INI_DictionaryPathLocal, True, "", ""),
                                    Tuple.Create("Extractor Library", context.INI_ExtractorPath, True, "", ""),
                                    Tuple.Create("Extractor Library (Local)", context.INI_ExtractorPathLocal, True, "", ""),
                                    System.Tuple.Create("Tabular Review Templates", context.INI_TabularReviewPath, True, "", ""),
                                    System.Tuple.Create("Tabular Review Templates", context.INI_TabularReviewPath, False, "", ".json"),
                                    System.Tuple.Create("Tabular Review Templates (Local)", context.INI_TabularReviewPathLocal, True, "", ""),
                                    System.Tuple.Create("Tabular Review Templates (Local)", context.INI_TabularReviewPathLocal, False, "", ".json"),
                                    Tuple.Create("Rename Library", context.INI_RenameLibPath, True, "", ""),
                                    Tuple.Create("Rename Library (Local)", context.INI_RenameLibPathLocal, True, "", ""),
                                    Tuple.Create("Snapshot Library", context.INI_SnapshotLibPath, True, "", ""),
                                    Tuple.Create("Snapshot Library (Local)", context.INI_SnapshotLibPathLocal, True, "", ""),
                                    Tuple.Create("Redaction Instructions", context.INI_RedactionInstructionsPath, True, "", ""),
                                    Tuple.Create("Redaction Instructions (Local)", context.INI_RedactionInstructionsPathLocal, True, "", ""),
                                    Tuple.Create("Mail Mover", context.INI_MailMoverPath, True, "", ""),
                                    Tuple.Create("Mail Mover (Local)", context.INI_MailMoverPathLocal, True, "", ""),
                                    Tuple.Create("Help Me", context.INI_HelpMeInkyPath, True, "", ""),
                                    Tuple.Create("AutoPilot", context.INI_AutoPilot, True, "", ""),
                                    Tuple.Create("Find Clause", context.INI_FindClausePath, False, AN2 & "-lib-", ".txt"),
                                    Tuple.Create("Find Clause (Local)", context.INI_FindClausePathLocal, False, AN2 & "-lib-", ".txt"),
                                    Tuple.Create("Agent Resources", context.INI_AgentResourcesPath, False, "*", ".md"),
                                    Tuple.Create("Agent Resources (Local)", context.INI_AgentResourcesPathLocal, False, "*", ".md"),
                                    Tuple.Create("DocCheck", context.INI_DocCheckPath, False, AN2 & "-dc-", ".txt"),
                                    Tuple.Create("DocCheck (Local)", context.INI_DocCheckPathLocal, False, AN2 & "-dc-", ".txt"),
                                    Tuple.Create("DocStyle", context.INI_DocStylePath, False, AN2 & "-ds-", ".json"),
                                    Tuple.Create("DocStyle (Local)", context.INI_DocStylePathLocal, False, AN2 & "-ds-", ".json"),
                                    Tuple.Create("WebAgent", context.INI_WebAgentPath, False, AN2 & "-ag-", ".json"),
                                    Tuple.Create("WebAgent (Local)", context.INI_WebAgentPathLocal, False, AN2 & "-ag-", ".json"),
                                    Tuple.Create("Data Collector (Autopilot)", context.INI_DataCollectorPath, True, "", "")
                                }

                                Dim fileMap As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)

                                For Each entry In entries
                                    Dim friendlyName As String = entry.Item1
                                    Dim rawPath As String = entry.Item2
                                    Dim isFullPath As Boolean = entry.Item3
                                    Dim filePrefix As String = entry.Item4
                                    Dim fileExt As String = entry.Item5

                                    If String.IsNullOrWhiteSpace(rawPath) Then Continue For

                                    Dim expandedPath As String = ExpandEnvironmentVariables(rawPath.Trim())

                                    If isFullPath Then
                                        ' Path points to a single file
                                        If System.IO.File.Exists(expandedPath) Then
                                            Dim label As String = $"{friendlyName} - {System.IO.Path.GetFileName(expandedPath)}"
                                            If Not fileMap.ContainsKey(label) AndAlso Not fileMap.ContainsValue(expandedPath) Then
                                                fileMap.Add(label, expandedPath)
                                            End If
                                        End If
                                    Else
                                        ' Path points to a directory — scan for files matching the specific prefix and extension
                                        If System.IO.Directory.Exists(expandedPath) Then
                                            Try
                                                Dim searchPattern As String = filePrefix & "*" & fileExt
                                                Dim files = System.IO.Directory.GetFiles(expandedPath, searchPattern, System.IO.SearchOption.TopDirectoryOnly) _
                                                    .OrderBy(Function(f) System.IO.Path.GetFileName(f), StringComparer.OrdinalIgnoreCase)

                                                For Each filePath In files
                                                    Dim fileName As String = System.IO.Path.GetFileName(filePath)
                                                    Dim label As String = $"{friendlyName}/{fileName}"
                                                    If Not fileMap.ContainsKey(label) AndAlso Not fileMap.ContainsValue(filePath) Then
                                                        fileMap.Add(label, filePath)
                                                    End If
                                                Next
                                            Catch ex As Exception
                                                Debug.WriteLine($"Error scanning directory '{expandedPath}': {ex.Message}")
                                            End Try
                                        End If
                                    End If
                                Next

                                If fileMap.Count = 0 Then
                                    ShowCustomMessageBox("No library files found. Make sure the relevant paths are configured in your settings and the files exist.", AN)
                                    Exit Sub
                                End If

                                ' Z-order fix: temporarily disable form so selection UI is not blocked
                                Dim wasTopMost = form.TopMost
                                form.TopMost = False
                                form.Enabled = False
                                System.Windows.Forms.Application.DoEvents()

                                Dim choice As String = Nothing
                                Try
                                    choice = ShowSelectionForm("Select a library file to edit (ESC to cancel):", "Library Files", fileMap.Keys)
                                Finally
                                    form.Enabled = True
                                    form.TopMost = wasTopMost
                                    form.Activate()
                                End Try

                                If String.IsNullOrWhiteSpace(choice) OrElse Not fileMap.ContainsKey(choice) Then Exit Sub
                                Dim selectedPath = fileMap(choice)

                                Try
                                    Dim forceJson As Boolean = selectedPath.EndsWith(".json", StringComparison.OrdinalIgnoreCase)

                                    ' If not already a .json file, peek at the content to detect embedded JSON
                                    If Not forceJson Then
                                        Try
                                            Dim peek As String = System.IO.File.ReadAllText(selectedPath, System.Text.Encoding.UTF8)
                                            If peek IsNot Nothing Then
                                                Dim openCount As Integer = 0
                                                Dim closeCount As Integer = 0
                                                For Each ch As Char In peek
                                                    If ch = "{"c Then openCount += 1
                                                    If ch = "}"c Then closeCount += 1
                                                Next
                                                ' Multiple matched braces strongly suggest embedded JSON
                                                If openCount >= 2 AndAlso closeCount >= 2 Then
                                                    forceJson = True
                                                End If
                                            End If
                                        Catch
                                            ' Non-fatal: if read fails, just open without JSON mode
                                        End Try
                                    End If

                                    ShowTextFileEditor(selectedPath, "Editing " & System.IO.Path.GetFileName(selectedPath), forceJson, context)
                                Catch ex As Exception
                                    ShowCustomMessageBox("Could not open editor: " & ex.Message, AN)
                                End Try
                            End Sub


            AddHandler btnSaveClose.Click,
        Sub()
            syncGridToDictionary()
            form.DialogResult = DialogResult.OK
            form.Close()
        End Sub

            AddHandler btnCancel.Click,
        Sub()
            variableValues = Nothing
            form.DialogResult = DialogResult.Cancel
            form.Close()
        End Sub

            ' Inspect and same-thread filter the caller-supplied owner before using it as a
            ' modal owner. A foreign (cross-thread/cross-process) owner would be disabled by
            ' ShowDialog and never re-enabled, deadlocking that host. InspectDialogOwner logs
            ' the attempt; IfOwnerOnCurrentThread rejects a cross-thread owner so we fall back
            ' to an ownerless dialog instead of deadlocking.
            Dim effectiveOwner As System.Windows.Forms.IWin32Window = ownerForm
            If effectiveOwner IsNot Nothing Then
                OfficeWindowWatchdog.InspectDialogOwner(effectiveOwner, "ShowVariableConfigurationWindow", "ShowVariableConfigurationWindow")
                effectiveOwner = IfOwnerOnCurrentThread(effectiveOwner)
            End If

            If effectiveOwner IsNot Nothing Then
                form.ShowDialog(effectiveOwner)
            Else
                form.ShowDialog()
            End If

            If abortAndReload Then

                context.INIloaded = False
                InitializeConfig(context, False, True)

                Return Nothing

            End If

            If form.DialogResult = DialogResult.OK Then
                Return variableValues
            End If

            Return Nothing
        End Function



        ''' <summary>
        ''' Shows the expert configuration UI for the current <paramref name="context"/> by building a variable name/value
        ''' dictionary from many context fields, displaying it in <see cref="ShowVariableConfigurationWindow"/>, and then
        ''' copying returned values back into <paramref name="context"/>.
        ''' </summary>
        ''' <param name="context">Shared context whose configuration values are displayed and (optionally) updated.</param>
        ''' <param name="ownerform">Owner form for the modal dialog.</param>
        Public Shared Sub ShowExpertConfiguration(ByRef context As ISharedContext, ownerform As Form, Optional temporaryNoLocalConfigOverride As Boolean = False, Optional originalNoLocalConfigValue As Boolean = False)
            ' Dictionary to store variable names and their current values
            Dim variableValues As New Dictionary(Of String, Object)
            Dim semanticArchiveConfigured As SemanticArchiveConfiguration.ControlsSnapshot = SemanticArchiveConfiguration.ReadConfiguredControls(context)

            ' Populate the dictionary with all the required variables
            variableValues.Add("APIKey", context.INI_APIKeyBack) ' Use Context.INI_APIKeyBack, display as Context.INI_APIKey
            variableValues.Add("Temperature", context.INI_Temperature)
            variableValues.Add("Timeout", context.INI_Timeout)
            variableValues.Add("MaxOutputToken", context.INI_MaxOutputToken)
            variableValues.Add("Model", context.INI_Model)
            variableValues.Add("Endpoint", context.INI_Endpoint)
            variableValues.Add("HeaderA", context.INI_HeaderA)
            variableValues.Add("HeaderB", context.INI_HeaderB)
            variableValues.Add("APICall", context.INI_APICall)
            variableValues.Add("APICall_Object", context.INI_APICall_Object)
            variableValues.Add("Response", context.INI_Response)
            variableValues.Add("Anon", context.INI_Anon)
            variableValues.Add("TokenCount", context.INI_TokenCount)
            variableValues.Add("DoubleS", context.INI_DoubleS)
            variableValues.Add("Clean", context.INI_Clean)
            variableValues.Add("Ignore", context.INI_Ignore)
            variableValues.Add("Location", context.INI_Location)
            variableValues.Add("NoEmDash", context.INI_NoDash)
            variableValues.Add("DefaultPrefix", context.INI_DefaultPrefix)
            variableValues.Add("MarkdownBubbles", context.INI_MarkdownBubbles)
            variableValues.Add("PreCorrection", context.INI_PreCorrection)
            variableValues.Add("PostCorrection", context.INI_PostCorrection)
            variableValues.Add("APIEncrypted", context.INI_APIEncrypted)
            variableValues.Add("APIKeyPrefix", context.INI_APIKeyPrefix)
            variableValues.Add("MarkupMethodOutlook", context.INI_MarkupMethodOutlook)
            variableValues.Add("MarkupDiffCap", context.INI_MarkupDiffCap)
            variableValues.Add("MarkupRegexCap", context.INI_MarkupRegexCap)
            variableValues.Add("ChatCap", context.INI_ChatCap)
            variableValues.Add("OAuth2", context.INI_OAuth2)
            variableValues.Add("OAuth2ClientMail", context.INI_OAuth2ClientMail)
            variableValues.Add("OAuth2Scopes", context.INI_OAuth2Scopes)
            variableValues.Add("OAuth2Endpoint", context.INI_OAuth2Endpoint)
            variableValues.Add("OAuth2ATExpiry", context.INI_OAuth2ATExpiry)
            variableValues.Add("SecondAPI", context.INI_SecondAPI)
            variableValues.Add("APIKey_2", context.INI_APIKeyBack_2) ' Use Context.INI_APIKeyBack_2, display as Context.INI_APIKey_2
            variableValues.Add("Temperature_2", context.INI_Temperature_2)
            variableValues.Add("Timeout_2", context.INI_Timeout_2)
            variableValues.Add("MaxOutputToken_2", context.INI_MaxOutputToken_2)
            variableValues.Add("Model_2", context.INI_Model_2)
            variableValues.Add("Endpoint_2", context.INI_Endpoint_2)
            variableValues.Add("HeaderA_2", context.INI_HeaderA_2)
            variableValues.Add("HeaderB_2", context.INI_HeaderB_2)
            variableValues.Add("APICall_2", context.INI_APICall_2)
            variableValues.Add("APICall_Object_2", context.INI_APICall_Object_2)
            variableValues.Add("Response_2", context.INI_Response_2)
            variableValues.Add("Anon_2", context.INI_Anon_2)
            variableValues.Add("TokenCount_2", context.INI_TokenCount_2)
            variableValues.Add("APIEncrypted_2", context.INI_APIEncrypted_2)
            variableValues.Add("APIKeyPrefix_2", context.INI_APIKeyPrefix_2)
            variableValues.Add("OAuth2_2", context.INI_OAuth2_2)
            variableValues.Add("OAuth2ClientMail_2", context.INI_OAuth2ClientMail_2)
            variableValues.Add("OAuth2Scopes_2", context.INI_OAuth2Scopes_2)
            variableValues.Add("OAuth2Endpoint_2", context.INI_OAuth2Endpoint_2)
            variableValues.Add("OAuth2ATExpiry_2", context.INI_OAuth2ATExpiry_2)
            variableValues.Add("APIDebug", context.INI_APIDebug)
            variableValues.Add("Crashlog", context.INI_Crashlog)
            variableValues.Add("UseHostColorOutlook", context.INI_UseHostColorOutlook)
            variableValues.Add("AutoPilotAutoStart", context.INI_AutoPilotAutoStart)
            variableValues.Add("AutoPilotSchedulerLocalChat", context.INI_AutoPilotSchedulerLocalChat)
            variableValues.Add("UsageRestrictions", context.INI_UsageRestrictions)
            variableValues.Add("LogPath", context.INI_LogPath)
            variableValues.Add("MonitorLink", context.INI_MonitorLink)
            variableValues.Add("AutoPilotQueueMessage", context.INI_AutoPilotQueueMessage)
            variableValues.Add("PythonAgentPath", context.INI_PythonAgentPath)
            variableValues.Add("Language1", context.INI_Language1)
            variableValues.Add("Language2", context.INI_Language2)
            variableValues.Add("KeepFormat1", context.INI_KeepFormat1)
            variableValues.Add("MarkdownConvert", context.INI_MarkdownConvert)
            variableValues.Add("KeepFormat2", context.INI_KeepFormat2)
            variableValues.Add("KeepFormatCap", context.INI_KeepFormatCap)
            variableValues.Add("KeepParaFormatInline", context.INI_KeepParaFormatInline)
            variableValues.Add("ReplaceText1", context.INI_ReplaceText1)
            variableValues.Add("ReplaceText2", context.INI_ReplaceText2)
            variableValues.Add("ReplaceText2Override", context.INI_ReplaceText2Override)
            variableValues.Add("RestrictedModelAccessCode", context.INI_RestrictedModelAccessCode)
            variableValues.Add("DoMarkupOutlook", context.INI_DoMarkupOutlook)
            variableValues.Add("DoMarkupWord", context.INI_DoMarkupWord)
            variableValues.Add("ChunkOCR", context.INI_ChunkOCR)
            variableValues.Add("M365ClientID", context.INI_M365ClientId)
            variableValues.Add("M365TenantID", context.INI_M365TenantId)
            variableValues.Add("M365Scopes", context.INI_M365Scopes)
            variableValues.Add("SimpleMenuOverride", context.INI_SimpleMenuOverride)
            variableValues.Add("SimpleMenuHide", context.INI_SimpleMenuHide)
            variableValues.Add("SimpleMenuDefault", context.INI_SimpleMenuDefault)
            variableValues.Add("MenuBlock", context.INI_MenuBlock)
            variableValues.Add("LogRedactionTerms", context.INI_LogRedactionTerms)
            variableValues.Add("WebServerBlock", context.INI_WebServerBlock)
            variableValues.Add("ISearch", context.INI_ISearch)
            variableValues.Add("ISearch_Approve", context.INI_ISearch_Approve)
            variableValues.Add("ISearch_URL", context.INI_ISearch_URL)
            variableValues.Add("ISearch_ResponseMask1", context.INI_ISearch_ResponseMask1)
            variableValues.Add("ISearch_ResponseMask2", context.INI_ISearch_ResponseMask2)
            variableValues.Add("ISearch_ResponseURLStart", context.INI_ISearch_ResponseURLStart)
            variableValues.Add("ISearch_Name", context.INI_ISearch_Name)
            variableValues.Add("ISearch_Tries", context.INI_ISearch_Tries)
            variableValues.Add("ISearch_Results", context.INI_ISearch_Results)
            variableValues.Add("ISearch_MaxDepth", context.INI_ISearch_MaxDepth)
            variableValues.Add("ISearch_Timeout", context.INI_ISearch_Timeout)
            variableValues.Add("ISearch_SearchTerm_SP", context.INI_ISearch_SearchTerm_SP)
            variableValues.Add("ISearch_Apply_SP", context.INI_ISearch_Apply_SP)
            variableValues.Add("ISearch_Apply_SP_Markup", context.INI_ISearch_Apply_SP_Markup)
            variableValues.Add("Lib", context.INI_Lib)
            variableValues.Add("Lib_File", context.INI_Lib_File)
            variableValues.Add("Lib_Timeout", context.INI_Lib_Timeout)
            variableValues.Add("Lib_Find_SP", context.INI_Lib_Find_SP)
            variableValues.Add("Lib_Apply_SP", context.INI_Lib_Apply_SP)
            variableValues.Add("Lib_Apply_SP_Markup", context.INI_Lib_Apply_SP_Markup)
            variableValues.Add("MarkupMethodHelper", context.INI_MarkupMethodHelper)
            variableValues.Add("MarkupMethodWord", context.INI_MarkupMethodWord)
            variableValues.Add("MarkupMethodWordOverride", context.INI_MarkupMethodWordOverride)
            variableValues.Add("MarkupMethodOutlookOverride", context.INI_MarkupMethodOutlookOverride)
            variableValues.Add("MarkupAuthor", context.INI_MarkupAuthor)
            variableValues.Add("ContextMenu", context.INI_ContextMenu)
            variableValues.Add("NoLocalConfig", context.INI_NoLocalConfig)
            variableValues.Add("CentralConfigClients", context.INI_CentralConfigClients)
            variableValues.Add("CentralConfigPW", context.INI_CentralConfigPW)
            variableValues.Add("ForceDrawioLocal", context.INI_ForceDrawioLocal)
            variableValues.Add("AllowLegacyDocFiles", context.INI_AllowLegacyDocFiles)
            variableValues.Add("JsRunDisable", context.INI_JsRunDisable)
            variableValues.Add("BrowserToolsDisable", context.INI_BrowserToolsDisable)
            variableValues.Add("PlayWrightPath", context.INI_PlayWrightPath)
            variableValues.Add("PlayWrightUseLocalCache", context.INI_PlayWrightUseLocalCache)
            variableValues.Add("EnablePrivacyForSearch", context.INI_EnablePrivacyForSearch)
            variableValues.Add("UpdateCheckInterval", context.INI_UpdateCheckInterval)
            variableValues.Add("UpdatePath", context.INI_UpdatePath)
            variableValues.Add("HelpMeInkyPath", context.INI_HelpMeInkyPath)
            variableValues.Add("DiscussInkyPath", context.INI_DiscussInkyPath)
            variableValues.Add("DiscussInkyPathLocal", context.INI_DiscussInkyPathLocal)
            variableValues.Add("RedactionInstructionsPath", context.INI_RedactionInstructionsPath)
            variableValues.Add("RedactionInstructionsPathLocal", context.INI_RedactionInstructionsPathLocal)
            variableValues.Add("ExtractorPath", context.INI_ExtractorPath)
            variableValues.Add("ExtractorPathLocal", context.INI_ExtractorPathLocal)
            variableValues.Add("TabularReviewPath", context.INI_TabularReviewPath)
            variableValues.Add("TabularReviewPathLocal", context.INI_TabularReviewPathLocal)
            variableValues.Add("RenameLibPath", context.INI_RenameLibPath)
            variableValues.Add("RenameLibPathLocal", context.INI_RenameLibPathLocal)
            variableValues.Add("MailMoverPath", context.INI_MailMoverPath)
            variableValues.Add("MailMoverPathLocal", context.INI_MailMoverPathLocal)
            variableValues.Add("DataCollectorPath", context.INI_DataCollectorPath)
            variableValues.Add("SpeechModelPath", context.INI_SpeechModelPath)
            variableValues.Add("LocalModelPath", context.INI_LocalModelPath)
            variableValues.Add("DictionaryPath", context.INI_DictionaryPath)
            variableValues.Add("DictionaryPathLocal", context.INI_DictionaryPathLocal)
            variableValues.Add("DictionarySegmentPrompt", context.INI_DictionarySegmentPrompt)
            variableValues.Add("STT_Google", context.INI_STT_Google)
            variableValues.Add("STT_Google_ProjectID", context.INI_STT_Google_ProjectID)
            variableValues.Add("STT_OpenAI", context.INI_STT_OpenAI)
            variableValues.Add("STT_Azure", context.INI_STT_Azure)
            variableValues.Add("STT_Azure_SpeechKey", context.INI_STT_Azure_SpeechKey)
            variableValues.Add("TTSEndpoint", context.INI_TTSEndpoint)
            variableValues.Add("HttpStack", context.INI_HttpStack)
            variableValues.Add("BrandingName", context.INI_BrandingName)
            variableValues.Add("LogoPath", context.INI_LogoPath)
            variableValues.Add("LogoPathMedium", context.INI_LogoPathMedium)
            variableValues.Add("LogoPathLarge", context.INI_LogoPathLarge)
            variableValues.Add("ShortcutsWordExcel", context.INI_ShortcutsWordExcel)
            variableValues.Add("PromptLib", context.INI_PromptLibPath)
            variableValues.Add("PromptLibLocal", context.INI_PromptLibPathLocal)
            variableValues.Add("MyStylePath", context.INI_MyStylePath)
            variableValues.Add("AlternateModelPath", context.INI_AlternateModelPath)
            variableValues.Add("SpecialServicePath", context.INI_SpecialServicePath)
            variableValues.Add("FindClausePath", context.INI_FindClausePath)
            variableValues.Add("FindClausePathLocal", context.INI_FindClausePathLocal)
            variableValues.Add("AgentResourcesPath", context.INI_AgentResourcesPath)
            variableValues.Add("AgentResourcesPathLocal", context.INI_AgentResourcesPathLocal)
            variableValues.Add("WebAgentPath", context.INI_WebAgentPath)
            variableValues.Add("WebAgentPathLocal", context.INI_WebAgentPathLocal)
            variableValues.Add("SnapshotLibPath", context.INI_SnapshotLibPath)
            variableValues.Add("SnapshotLibPathLocal", context.INI_SnapshotLibPathLocal)
            variableValues.Add("DocCheckPath", context.INI_DocCheckPath)
            variableValues.Add("DocCheckPathLocal", context.INI_DocCheckPathLocal)
            variableValues.Add("DocStylePath", context.INI_DocStylePath)
            variableValues.Add("DocStylePathLocal", context.INI_DocStylePathLocal)
            variableValues.Add("AssemblePath", context.INI_AssemblePath)
            variableValues.Add("AssemblePathLocal", context.INI_AssemblePathLocal)
            variableValues.Add("SemanticArchiveCatalogPathLocal", context.INI_SemanticArchiveCatalogPathLocal)
            variableValues.Add("SemanticArchiveCatalogLibraryPath", context.INI_SemanticArchiveCatalogLibraryPath)
            variableValues.Add("SemanticArchiveBackgroundIndexingEnabled", semanticArchiveConfigured.BackgroundEnabled)
            variableValues.Add("SemanticArchiveBackgroundIndexingWindow", semanticArchiveConfigured.BackgroundWindow)
            variableValues.Add("SemanticArchivePermissionMaintenanceEnabled", semanticArchiveConfigured.PermissionEnabled)
            variableValues.Add("SemanticArchivePermissionMaintenanceWindow", semanticArchiveConfigured.PermissionWindow)
            variableValues.Add("KnowledgeStorePath", context.INI_KnowledgeStorePath)
            variableValues.Add("KnowledgeStorePathLocal", context.INI_KnowledgeStorePathLocal)
            variableValues.Add("KnowledgeStoreOwner", context.INI_KnowledgeStoreOwner)
            variableValues.Add("KnowledgeStoreUseLLMIndex", context.INI_KnowledgeStoreUseLLMIndex)
            variableValues.Add("AssembleExecMaxChars", context.INI_AssembleExecMaxChars)
            variableValues.Add("AssembleMaxContextSummaryChars", context.INI_AssembleMaxContextSummaryChars)
            variableValues.Add("PromptLib_Transcript", context.INI_PromptLibPath_Transcript)
            variableValues.Add("SP_Translate", context.SP_Translate)
            variableValues.Add("SP_Translate_Multi", context.SP_Translate_Multi)
            variableValues.Add("SP_Translate_Multi_Source", context.SP_Translate_Multi_Source)
            variableValues.Add("SP_Translate_Document", context.SP_Translate_Document)
            variableValues.Add("SP_Translate_Style_Close", context.SP_Translate_Style_Close)
            variableValues.Add("SP_Translate_Style_Natural", context.SP_Translate_Style_Natural)
            variableValues.Add("SP_Translate_Style_Adapt", context.SP_Translate_Style_Adapt)
            variableValues.Add("SP_Translate_Length_Flexible", context.SP_Translate_Length_Flexible)
            variableValues.Add("SP_Translate_Length_Similar", context.SP_Translate_Length_Similar)
            variableValues.Add("SP_Translate_Length_Fit", context.SP_Translate_Length_Fit)
            variableValues.Add("SP_Translate_Pdf_Line", context.SP_Translate_Pdf_Line)
            variableValues.Add("SP_Translate_Pdf_Group", context.SP_Translate_Pdf_Group)
            variableValues.Add("SP_Translate_Pdf_Retry", context.SP_Translate_Pdf_Retry)
            variableValues.Add("SP_Translate_Office_Retry", context.SP_Translate_Office_Retry)
            variableValues.Add("SP_Correct", context.SP_Correct)
            variableValues.Add("SP_Correct_Document", context.SP_Correct_Document)
            variableValues.Add("SP_Improve", context.SP_Improve)
            variableValues.Add("SP_Explain", context.SP_Explain)
            variableValues.Add("SP_FindClause", context.SP_FindClause)
            variableValues.Add("SP_FindClause_Clean", context.SP_FindClause_Clean)
            variableValues.Add("SP_ApplyDocStyle", context.SP_ApplyDocStyle)
            variableValues.Add("SP_ApplyDocStyle_NumberingHint", context.SP_ApplyDocStyle_NumberingHint)
            variableValues.Add("SP_DocCheck_Clause", context.SP_DocCheck_Clause)
            variableValues.Add("SP_DocCheck_MultiClause", context.SP_DocCheck_MultiClause)
            variableValues.Add("SP_DocCheck_MultiClauseSum", context.SP_DocCheck_MultiClauseSum)
            variableValues.Add("SP_DocCheck_MultiClauseSum_Bubbles", context.SP_DocCheck_MultiClauseSum_Bubbles)
            variableValues.Add("SP_SuggestTitles", context.SP_SuggestTitles)
            variableValues.Add("SP_Friendly", context.SP_Friendly)
            variableValues.Add("SP_Convincing", context.SP_Convincing)
            variableValues.Add("SP_NoFillers", context.SP_NoFillers)
            variableValues.Add("SP_Compact", context.SP_Compact)
            variableValues.Add("SP_Podcast", context.SP_Podcast)
            variableValues.Add("SP_MyStyle_Word", context.SP_MyStyle_Word)
            variableValues.Add("SP_MyStyle_Outlook", context.SP_MyStyle_Outlook)
            variableValues.Add("SP_MyStyle_Apply", context.SP_MyStyle_Apply)
            variableValues.Add("SP_Shorten", context.SP_Shorten)
            variableValues.Add("SP_Filibuster", context.SP_Filibuster)
            variableValues.Add("SP_ArgueAgainst", context.SP_ArgueAgainst)
            variableValues.Add("SP_InsertClipboard", context.SP_InsertClipboard)
            variableValues.Add("SP_Summarize", context.SP_Summarize)
            variableValues.Add("SP_Markup", context.SP_Markup)
            variableValues.Add("SP_JustifyMarkup", context.SP_JustifyMarkup)
            variableValues.Add("SP_MailReply", context.SP_MailReply)
            variableValues.Add("SP_MailSumup", context.SP_MailSumup)
            variableValues.Add("SP_MailSumup2", context.SP_MailSumup2)
            variableValues.Add("SP_AIMailSearch1", context.SP_AIMailSearch1)
            variableValues.Add("SP_AIMailSearch2", context.SP_AIMailSearch2)
            variableValues.Add("SP_AIMailSearch3", context.SP_AIMailSearch3)
            variableValues.Add("SP_FreestyleText", context.SP_FreestyleText)
            variableValues.Add("SP_FreestyleNoText", context.SP_FreestyleNoText)
            variableValues.Add("SP_Freestyle_Document", context.SP_Freestyle_Document)
            variableValues.Add("SP_SwitchParty", context.SP_SwitchParty)
            variableValues.Add("SP_Anonymize", context.SP_Anonymize)
            variableValues.Add("SP_SwitchParty_Document", context.SP_SwitchParty_Document)
            variableValues.Add("SP_Anonymize_Document", context.SP_Anonymize_Document)
            variableValues.Add("SP_Rename", context.SP_Rename)
            variableValues.Add("SP_Regex", context.SP_Regex)
            variableValues.Add("SP_RemoveClutter", context.SP_RemoveClutter)
            variableValues.Add("SP_Redact", context.SP_Redact)
            variableValues.Add("SP_CheckforII", context.SP_CheckforII)
            variableValues.Add("SP_CheckforPhishing", context.SP_CheckforPhishing)
            variableValues.Add("SP_Extract", context.SP_Extract)
            variableValues.Add("SP_ExtractBuilder", context.SP_ExtractBuilder)
            variableValues.Add("SP_ExtractSchema", context.SP_ExtractSchema)
            variableValues.Add("SP_MergeDateRows", context.SP_MergeDateRows)
            variableValues.Add("SP_ContextSearch", context.SP_ContextSearch)
            variableValues.Add("SP_ContextSearchMulti", context.SP_ContextSearchMulti)
            variableValues.Add("SP_RangeOfCells", context.SP_RangeOfCells)
            variableValues.Add("SP_ParseFile", context.SP_ParseFile)
            variableValues.Add("SP_Ignore", context.SP_Ignore)
            variableValues.Add("SP_WriteNeatly", context.SP_WriteNeatly)
            variableValues.Add("SP_Add_KeepFormulasIntact", context.SP_Add_KeepFormulasIntact)
            variableValues.Add("SP_Add_KeepHTMLIntact", context.SP_Add_KeepHTMLIntact)
            variableValues.Add("SP_Add_KeepInlineIntact", context.SP_Add_KeepInlineIntact)
            variableValues.Add("SP_Add_NoMarkdown", context.SP_Add_NoMarkdown)
            variableValues.Add("SP_Add_Bubbles", context.SP_Add_Bubbles)
            variableValues.Add("SP_Add_BubblesReply", context.SP_Add_BubblesReply)
            variableValues.Add("SP_Add_BubblesExtract", context.SP_Add_BubblesExtract)
            variableValues.Add("SP_Add_Bubbles_Format", context.SP_Add_Bubbles_Format)
            variableValues.Add("SP_Add_Batch", context.SP_Add_Batch)
            variableValues.Add("SP_Add_Tooling", context.SP_Add_Tooling)
            variableValues.Add("SP_Add_Markers", context.SP_Add_Markers)
            variableValues.Add("SP_Add_Slides", context.SP_Add_Slides)
            variableValues.Add("SP_Add_Chart", context.SP_Add_Chart)
            variableValues.Add("SP_Add_Chart_App", context.SP_Add_Chart_App)
            variableValues.Add("SP_Add_PrivacyProtection", context.SP_Add_PrivacyProtection)
            variableValues.Add("SP_Add_InkyMemory", context.SP_Add_InkyMemory)
            variableValues.Add("SP_BubblesExcel", context.SP_BubblesExcel)
            variableValues.Add("SP_Add_Revisions", context.SP_Add_Revisions)
            variableValues.Add("SP_MarkupRegex", context.SP_MarkupRegex)
            variableValues.Add("SP_ChatWord", context.SP_ChatWord)
            variableValues.Add("SP_HelpMe", context.SP_HelpMe)
            variableValues.Add("SP_DiscussThis_SortOut", context.SP_DiscussThis_SortOut)
            variableValues.Add("SP_DiscussThis_SumUp", context.SP_DiscussThis_SumUp)
            variableValues.Add("SP_MailMover", context.SP_MailMover)
            variableValues.Add("SP_InboxBoard", context.SP_InboxBoard)
            variableValues.Add("SP_SplitPDF", context.SP_SplitPDF)
            variableValues.Add("SP_ExhibitNumber", context.SP_ExhibitNumber)
            variableValues.Add("SP_MarkupReview_Compliance", context.SP_MarkupReview_Compliance)
            variableValues.Add("SP_MarkupReview_CrossClause", context.SP_MarkupReview_CrossClause)
            variableValues.Add("SP_AutoPilot", context.SP_AutoPilot)
            variableValues.Add("SP_AutoPilot_NoTools", context.SP_AutoPilot_NoTools)
            variableValues.Add("SP_Chat", context.SP_Chat)
            variableValues.Add("SP_Add_ChatWord_Commands", context.SP_Add_ChatWord_Commands)
            variableValues.Add("SP_Add_Chat_NoCommands", context.SP_Add_Chat_NoCommands)
            variableValues.Add("SP_ChatExcel", context.SP_ChatExcel)
            variableValues.Add("SP_Add_ChatExcel_Commands", context.SP_Add_ChatExcel_Commands)
            variableValues.Add("SP_Add_MergePrompt", context.SP_Add_MergePrompt)
            variableValues.Add("SP_FindPrompts", context.SP_FindPrompts)
            variableValues.Add("SP_MergePrompt", context.SP_MergePrompt)
            variableValues.Add("SP_MergePrompt2", context.SP_MergePrompt2)
            variableValues.Add("SP_Assemble_Plan", context.SP_Assemble_Plan)
            variableValues.Add("SP_Assemble_Execute", context.SP_Assemble_Execute)
            variableValues.Add("SP_Assemble_Summarize", context.SP_Assemble_Summarize)
            variableValues.Add("InkyAutoOutlookDefault", context.INI_InkyAutoOutlookDefault)
            variableValues.Add("InkyAutoWordDefault", context.INI_InkyAutoWordDefault)
            variableValues.Add("InkyMemoryCap", context.INI_InkyMemoryCap)
            variableValues.Add("NoHelperDownload", context.INI_NoHelperDownload)
            variableValues.Add("LicenseCounterPath", context.INI_LicenseCounterPath)
            variableValues.Add("LicenseCounterMethod", context.INI_LicenseCounterMethod)
            variableValues.Add("LicenseCounterIntervall", context.INI_LicenseCounterIntervall)
            variableValues.Add("LicenseCounterAnon", context.INI_LicenseCounterAnon)
            variableValues.Add("AutoPilot", context.INI_AutoPilot)
            variableValues.Add("ToolingLogWindow", context.INI_ToolingLogWindow)
            variableValues.Add("ToolingDryRun", context.INI_ToolingDryRun)
            variableValues.Add("ToolingMaximumIterations", context.INI_ToolingMaximumIterations)
            variableValues.Add("AutoPilotLogDiagnosticsMaxInputChars", context.INI_AutoPilotLogDiagnosticsMaxInputChars)
            variableValues.Add("TextAnalyzeMaxSourceChars", context.INI_TextAnalyzeMaxSourceChars)
            variableValues.Add("TextAnalyzeMaxInstructionChars", context.INI_TextAnalyzeMaxInstructionChars)
            variableValues.Add("TextAnalyzeMaxAdditionalContextChars", context.INI_TextAnalyzeMaxAdditionalContextChars)
            variableValues.Add("ToolResponseRecoveryBudgetChars", context.INI_ToolResponseRecoveryBudgetChars)
            variableValues.Add("ToolResponseCompactOnlyAfterEmpty", context.INI_ToolResponseCompactOnlyAfterEmpty)
            variableValues.Add("ToolResponseKeepRecentFullCount", context.INI_ToolResponseKeepRecentFullCount)
            variableValues.Add("ToolResultReferenceThresholdChars", context.INI_ToolResultReferenceThresholdChars)
            variableValues.Add("ToolResultReferencePreviewChars", context.INI_ToolResultReferencePreviewChars)
            variableValues.Add("SubAgentLargeToolResponseThresholdChars", context.INI_SubAgentLargeToolResponseThresholdChars)
            variableValues.Add("SubAgentLargeToolResponseExcerptChars", context.INI_SubAgentLargeToolResponseExcerptChars)
            variableValues.Add("ContextExpandDefaultChars", context.INI_ContextExpandDefaultChars)
            variableValues.Add("ContextExpandMaxChars", context.INI_ContextExpandMaxChars)
            variableValues.Add("EvidenceReplayCoreMaxChars", context.INI_EvidenceReplayCoreMaxChars)
            variableValues.Add("EvidenceReplayMaxExactStringChars", context.INI_EvidenceReplayMaxExactStringChars)
            variableValues.Add("EvidenceReplayPreferredArrayItemProperties", context.INI_EvidenceReplayPreferredArrayItemProperties)
            variableValues.Add("ToolResponsePayloadBudgetChars", context.INI_ToolResponsePayloadBudgetChars)
            variableValues.Add("BudgetMediumCompactionThresholdChars", context.INI_BudgetMediumCompactionThresholdChars)
            variableValues.Add("BudgetAggressiveCompactionThresholdChars", context.INI_BudgetAggressiveCompactionThresholdChars)
            variableValues.Add("BudgetCompactionPreviewChars", context.INI_BudgetCompactionPreviewChars)
            variableValues.Add("UpdateIni", context.INI_UpdateIni)
            variableValues.Add("UpdateIniAllowRemote", context.INI_UpdateIniAllowRemote)
            variableValues.Add("UpdateIniNoSignature", context.INI_UpdateIniNoSignature)
            variableValues.Add("UpdateSource", context.INI_UpdateSource)
            variableValues.Add("UpdateIniClients", context.INI_UpdateIniClients)
            variableValues.Add("UpdateIniIgnoreOverride", context.INI_UpdateIniIgnoreOverride)
            variableValues.Add("UpdateIniSilentMode", context.INI_UpdateIniSilentMode)
            variableValues.Add("UpdateIniSilentLog", context.INI_UpdateIniSilentLog)


            ' Extract variable names from the dictionary
            Dim variableNames As New List(Of String)(variableValues.Keys)

            ' Call the ShowVariableConfigurationWindow function and get the updated values            
            Dim updatedValues = ShowVariableConfigurationWindow(variableNames, variableValues, context, ownerform)

            If Not IsNothing(updatedValues) Then

                ' Update the original variables with the returned values
                If updatedValues.ContainsKey("APIKey") Then context.INI_APIKeyBack = CStr(updatedValues("APIKey"))
                If updatedValues.ContainsKey("Temperature") Then context.INI_Temperature = CStr(updatedValues("Temperature"))
                If updatedValues.ContainsKey("Timeout") Then context.INI_Timeout = CLng(updatedValues("Timeout"))
                If updatedValues.ContainsKey("MaxOutputToken") Then context.INI_MaxOutputToken = CInt(updatedValues("MaxOutputToken"))
                If updatedValues.ContainsKey("Model") Then context.INI_Model = CStr(updatedValues("Model"))
                If updatedValues.ContainsKey("Endpoint") Then context.INI_Endpoint = CStr(updatedValues("Endpoint"))
                If updatedValues.ContainsKey("HeaderA") Then context.INI_HeaderA = CStr(updatedValues("HeaderA"))
                If updatedValues.ContainsKey("HeaderB") Then context.INI_HeaderB = CStr(updatedValues("HeaderB"))
                If updatedValues.ContainsKey("APICall") Then context.INI_APICall = CStr(updatedValues("APICall"))
                If updatedValues.ContainsKey("APICall_Object") Then context.INI_APICall_Object = CStr(updatedValues("APICall_Object"))
                If updatedValues.ContainsKey("Response") Then context.INI_Response = CStr(updatedValues("Response"))
                If updatedValues.ContainsKey("Anon") Then context.INI_Anon = CStr(updatedValues("Anon"))
                If updatedValues.ContainsKey("TokenCount") Then context.INI_TokenCount = CStr(updatedValues("TokenCount"))
                If updatedValues.ContainsKey("DoubleS") Then context.INI_DoubleS = CBool(updatedValues("DoubleS"))
                If updatedValues.ContainsKey("Clean") Then context.INI_Clean = CBool(updatedValues("Clean"))
                If updatedValues.ContainsKey("Ignore") Then context.INI_Ignore = CBool(updatedValues("Ignore"))
                If updatedValues.ContainsKey("Location") Then context.INI_Location = CStr(updatedValues("Location"))
                If updatedValues.ContainsKey("NoEmDash") Then context.INI_NoDash = CBool(updatedValues("NoEmDash"))
                If updatedValues.ContainsKey("DefaultPrefix") Then context.INI_DefaultPrefix = CStr(updatedValues("DefaultPrefix"))
                If updatedValues.ContainsKey("MarkdownBubbles") Then context.INI_MarkdownBubbles = CBool(updatedValues("MarkdownBubbles"))
                If updatedValues.ContainsKey("PreCorrection") Then context.INI_PreCorrection = CStr(updatedValues("PreCorrection"))
                If updatedValues.ContainsKey("PostCorrection") Then context.INI_PostCorrection = CStr(updatedValues("PostCorrection"))
                If updatedValues.ContainsKey("APIEncrypted") Then context.INI_APIEncrypted = CBool(updatedValues("APIEncrypted"))
                If updatedValues.ContainsKey("APIKeyPrefix") Then context.INI_APIKeyPrefix = CStr(updatedValues("APIKeyPrefix"))
                If updatedValues.ContainsKey("MarkupMethodOutlook") Then context.INI_MarkupMethodOutlook = CInt(updatedValues("MarkupMethodOutlook"))
                If updatedValues.ContainsKey("MarkupDiffCap") Then context.INI_MarkupDiffCap = CInt(updatedValues("MarkupDiffCap"))
                If updatedValues.ContainsKey("MarkupRegexCap") Then context.INI_MarkupRegexCap = CInt(updatedValues("MarkupRegexCap"))
                If updatedValues.ContainsKey("ChatCap") Then context.INI_ChatCap = CInt(updatedValues("ChatCap"))
                If updatedValues.ContainsKey("OAuth2") Then context.INI_OAuth2 = CBool(updatedValues("OAuth2"))
                If updatedValues.ContainsKey("OAuth2ClientMail") Then context.INI_OAuth2ClientMail = CStr(updatedValues("OAuth2ClientMail"))
                If updatedValues.ContainsKey("OAuth2Scopes") Then context.INI_OAuth2Scopes = CStr(updatedValues("OAuth2Scopes"))
                If updatedValues.ContainsKey("OAuth2Endpoint") Then context.INI_OAuth2Endpoint = CStr(updatedValues("OAuth2Endpoint"))
                If updatedValues.ContainsKey("OAuth2ATExpiry") Then context.INI_OAuth2ATExpiry = CLng(updatedValues("OAuth2ATExpiry"))
                If updatedValues.ContainsKey("SecondAPI") Then context.INI_SecondAPI = CBool(updatedValues("SecondAPI"))
                If updatedValues.ContainsKey("APIKey_2") Then context.INI_APIKeyBack_2 = CStr(updatedValues("APIKey_2"))
                If updatedValues.ContainsKey("Temperature_2") Then context.INI_Temperature_2 = CStr(updatedValues("Temperature_2"))
                If updatedValues.ContainsKey("Timeout_2") Then context.INI_Timeout_2 = CLng(updatedValues("Timeout_2"))
                If updatedValues.ContainsKey("MaxOutputToken_2") Then context.INI_MaxOutputToken_2 = CInt(updatedValues("MaxOutputToken_2"))
                If updatedValues.ContainsKey("Model_2") Then context.INI_Model_2 = CStr(updatedValues("Model_2"))
                If updatedValues.ContainsKey("Endpoint_2") Then context.INI_Endpoint_2 = CStr(updatedValues("Endpoint_2"))
                If updatedValues.ContainsKey("HeaderA_2") Then context.INI_HeaderA_2 = CStr(updatedValues("HeaderA_2"))
                If updatedValues.ContainsKey("HeaderB_2") Then context.INI_HeaderB_2 = CStr(updatedValues("HeaderB_2"))
                If updatedValues.ContainsKey("APICall_2") Then context.INI_APICall_2 = CStr(updatedValues("APICall_2"))
                If updatedValues.ContainsKey("APICall_Object_2") Then context.INI_APICall_Object_2 = CStr(updatedValues("APICall_Object_2"))
                If updatedValues.ContainsKey("Response_2") Then context.INI_Response_2 = CStr(updatedValues("Response_2"))
                If updatedValues.ContainsKey("Anon_2") Then context.INI_Anon_2 = CStr(updatedValues("Anon_2"))
                If updatedValues.ContainsKey("TokenCount_2") Then context.INI_TokenCount_2 = CStr(updatedValues("TokenCount_2"))
                If updatedValues.ContainsKey("APIEncrypted_2") Then context.INI_APIEncrypted_2 = CBool(updatedValues("APIEncrypted_2"))
                If updatedValues.ContainsKey("APIKeyPrefix_2") Then context.INI_APIKeyPrefix_2 = CStr(updatedValues("APIKeyPrefix_2"))
                If updatedValues.ContainsKey("OAuth2_2") Then context.INI_OAuth2_2 = CBool(updatedValues("OAuth2_2"))
                If updatedValues.ContainsKey("OAuth2ClientMail_2") Then context.INI_OAuth2ClientMail_2 = CStr(updatedValues("OAuth2ClientMail_2"))
                If updatedValues.ContainsKey("OAuth2Scopes_2") Then context.INI_OAuth2Scopes_2 = CStr(updatedValues("OAuth2Scopes_2"))
                If updatedValues.ContainsKey("OAuth2Endpoint_2") Then context.INI_OAuth2Endpoint_2 = CStr(updatedValues("OAuth2Endpoint_2"))
                If updatedValues.ContainsKey("OAuth2ATExpiry_2") Then context.INI_OAuth2ATExpiry_2 = CLng(updatedValues("OAuth2ATExpiry_2"))
                If updatedValues.ContainsKey("APIDebug") Then context.INI_APIDebug = CBool(updatedValues("APIDebug"))
                If updatedValues.ContainsKey("Crashlog") Then context.INI_Crashlog = CBool(updatedValues("Crashlog"))
                If updatedValues.ContainsKey("UseHostColorOutlook") Then context.INI_UseHostColorOutlook = CBool(updatedValues("UseHostColorOutlook"))
                If updatedValues.ContainsKey("AutoPilotAutoStart") Then context.INI_AutoPilotAutoStart = CBool(updatedValues("AutoPilotAutoStart"))
                If updatedValues.ContainsKey("AutoPilotSchedulerLocalChat") Then context.INI_AutoPilotSchedulerLocalChat = CBool(updatedValues("AutoPilotSchedulerLocalChat"))
                If updatedValues.ContainsKey("UsageRestrictions") Then context.INI_UsageRestrictions = CStr(updatedValues("UsageRestrictions"))
                If updatedValues.ContainsKey("LogPath") Then context.INI_LogPath = CStr(updatedValues("LogPath"))
                If updatedValues.ContainsKey("MonitorLink") Then context.INI_MonitorLink = CStr(updatedValues("MonitorLink"))
                If updatedValues.ContainsKey("AutoPilotQueueMessage") Then context.INI_AutoPilotQueueMessage = CStr(updatedValues("AutoPilotQueueMessage"))
                If updatedValues.ContainsKey("PythonAgentPath") Then context.INI_PythonAgentPath = CStr(updatedValues("PythonAgentPath"))
                If updatedValues.ContainsKey("Language1") Then context.INI_Language1 = CStr(updatedValues("Language1"))
                If updatedValues.ContainsKey("Language2") Then context.INI_Language2 = CStr(updatedValues("Language2"))
                If updatedValues.ContainsKey("KeepFormat1") Then context.INI_KeepFormat1 = CBool(updatedValues("KeepFormat1"))
                If updatedValues.ContainsKey("MarkdownConvert") Then context.INI_MarkdownConvert = CBool(updatedValues("MarkdownConvert"))
                If updatedValues.ContainsKey("KeepFormat2") Then context.INI_KeepFormat2 = CBool(updatedValues("KeepFormat2"))
                If updatedValues.ContainsKey("KeepFormatCap") Then context.INI_KeepFormatCap = CInt(updatedValues("KeepFormatCap"))
                If updatedValues.ContainsKey("KeepParaFormatInline") Then context.INI_KeepParaFormatInline = CBool(updatedValues("KeepParaFormatInline"))
                If updatedValues.ContainsKey("ReplaceText1") Then context.INI_ReplaceText1 = CBool(updatedValues("ReplaceText1"))
                If updatedValues.ContainsKey("ReplaceText2") Then context.INI_ReplaceText2 = CBool(updatedValues("ReplaceText2"))
                If updatedValues.ContainsKey("ReplaceText2Override") Then context.INI_ReplaceText2Override = CStr(updatedValues("ReplaceText2Override"))
                If updatedValues.ContainsKey("RestrictedModelAccessCode") Then context.INI_RestrictedModelAccessCode = CStr(updatedValues("RestrictedModelAccessCode"))
                If updatedValues.ContainsKey("DoMarkupOutlook") Then context.INI_DoMarkupOutlook = CBool(updatedValues("DoMarkupOutlook"))
                If updatedValues.ContainsKey("DoMarkupWord") Then context.INI_DoMarkupWord = CBool(updatedValues("DoMarkupWord"))
                If updatedValues.ContainsKey("ChunkOCR") Then context.INI_ChunkOCR = CInt(updatedValues("ChunkOCR"))
                If updatedValues.ContainsKey("SP_Translate") Then context.SP_Translate = CStr(updatedValues("SP_Translate"))
                If updatedValues.ContainsKey("SP_Translate_Multi") Then context.SP_Translate_Multi = CStr(updatedValues("SP_Translate_Multi"))
                If updatedValues.ContainsKey("SP_Translate_Multi_Source") Then context.SP_Translate_Multi_Source = CStr(updatedValues("SP_Translate_Multi_Source"))
                If updatedValues.ContainsKey("SP_Translate_Document") Then context.SP_Translate_Document = CStr(updatedValues("SP_Translate_Document"))
                If updatedValues.ContainsKey("SP_Translate_Style_Close") Then context.SP_Translate_Style_Close = System.Text.RegularExpressions.Regex.Replace(CStr(updatedValues("SP_Translate_Style_Close")), "[\r\n]+", " ")
                If updatedValues.ContainsKey("SP_Translate_Style_Natural") Then context.SP_Translate_Style_Natural = System.Text.RegularExpressions.Regex.Replace(CStr(updatedValues("SP_Translate_Style_Natural")), "[\r\n]+", " ")
                If updatedValues.ContainsKey("SP_Translate_Style_Adapt") Then context.SP_Translate_Style_Adapt = System.Text.RegularExpressions.Regex.Replace(CStr(updatedValues("SP_Translate_Style_Adapt")), "[\r\n]+", " ")
                If updatedValues.ContainsKey("SP_Translate_Length_Flexible") Then context.SP_Translate_Length_Flexible = System.Text.RegularExpressions.Regex.Replace(CStr(updatedValues("SP_Translate_Length_Flexible")), "[\r\n]+", " ")
                If updatedValues.ContainsKey("SP_Translate_Length_Similar") Then context.SP_Translate_Length_Similar = System.Text.RegularExpressions.Regex.Replace(CStr(updatedValues("SP_Translate_Length_Similar")), "[\r\n]+", " ")
                If updatedValues.ContainsKey("SP_Translate_Length_Fit") Then context.SP_Translate_Length_Fit = System.Text.RegularExpressions.Regex.Replace(CStr(updatedValues("SP_Translate_Length_Fit")), "[\r\n]+", " ")
                If updatedValues.ContainsKey("SP_Translate_Pdf_Line") Then context.SP_Translate_Pdf_Line = System.Text.RegularExpressions.Regex.Replace(CStr(updatedValues("SP_Translate_Pdf_Line")), "[\r\n]+", " ")
                If updatedValues.ContainsKey("SP_Translate_Pdf_Group") Then context.SP_Translate_Pdf_Group = System.Text.RegularExpressions.Regex.Replace(CStr(updatedValues("SP_Translate_Pdf_Group")), "[\r\n]+", " ")
                If updatedValues.ContainsKey("SP_Translate_Pdf_Retry") Then context.SP_Translate_Pdf_Retry = System.Text.RegularExpressions.Regex.Replace(CStr(updatedValues("SP_Translate_Pdf_Retry")), "[\r\n]+", " ")
                If updatedValues.ContainsKey("SP_Translate_Office_Retry") Then context.SP_Translate_Office_Retry = System.Text.RegularExpressions.Regex.Replace(CStr(updatedValues("SP_Translate_Office_Retry")), "[\r\n]+", " ")
                If updatedValues.ContainsKey("SP_Correct") Then context.SP_Correct = CStr(updatedValues("SP_Correct"))
                If updatedValues.ContainsKey("SP_Correct_Document") Then context.SP_Correct_Document = CStr(updatedValues("SP_Correct_Document"))
                If updatedValues.ContainsKey("SP_Improve") Then context.SP_Improve = CStr(updatedValues("SP_Improve"))
                If updatedValues.ContainsKey("SP_Explain") Then context.SP_Explain = CStr(updatedValues("SP_Explain"))
                If updatedValues.ContainsKey("SP_FindClause") Then context.SP_FindClause = CStr(updatedValues("SP_FindClause"))
                If updatedValues.ContainsKey("SP_FindClause_Clean") Then context.SP_FindClause_Clean = CStr(updatedValues("SP_FindClause_Clean"))
                If updatedValues.ContainsKey("SP_ApplyDocStyle") Then context.SP_ApplyDocStyle = CStr(updatedValues("SP_ApplyDocStyle"))
                If updatedValues.ContainsKey("SP_ApplyDocStyle_NumberingHint") Then context.SP_ApplyDocStyle_NumberingHint = CStr(updatedValues("SP_ApplyDocStyle_NumberingHint"))
                If updatedValues.ContainsKey("SP_DocCheck_Clause") Then context.SP_DocCheck_Clause = CStr(updatedValues("SP_DocCheck_Clause"))
                If updatedValues.ContainsKey("SP_DocCheck_MultiClause") Then context.SP_DocCheck_MultiClause = CStr(updatedValues("SP_DocCheck_MultiClause"))
                If updatedValues.ContainsKey("SP_DocCheck_MultiClauseSum") Then context.SP_DocCheck_MultiClauseSum = CStr(updatedValues("SP_DocCheck_MultiClauseSum"))
                If updatedValues.ContainsKey("SP_DocCheck_MultiClauseSum_Bubbles") Then context.SP_DocCheck_MultiClauseSum_Bubbles = CStr(updatedValues("SP_DocCheck_MultiClauseSum_Bubbles"))
                If updatedValues.ContainsKey("SP_SuggestTitles") Then context.SP_SuggestTitles = CStr(updatedValues("SP_SuggestTitles"))
                If updatedValues.ContainsKey("SP_Friendly") Then context.SP_Friendly = CStr(updatedValues("SP_Friendly"))
                If updatedValues.ContainsKey("SP_Convincing") Then context.SP_Convincing = CStr(updatedValues("SP_Convincing"))
                If updatedValues.ContainsKey("SP_NoFillers") Then context.SP_NoFillers = CStr(updatedValues("SP_NoFillers"))
                If updatedValues.ContainsKey("SP_Compact") Then context.SP_Compact = CStr(updatedValues("SP_Compact"))
                If updatedValues.ContainsKey("SP_Podcast") Then context.SP_Podcast = CStr(updatedValues("SP_Podcast"))
                If updatedValues.ContainsKey("SP_MyStyle_Word") Then context.SP_MyStyle_Word = CStr(updatedValues("SP_MyStyle_Word"))
                If updatedValues.ContainsKey("SP_MyStyle_Outlook") Then context.SP_MyStyle_Outlook = CStr(updatedValues("SP_MyStyle_Outlook"))
                If updatedValues.ContainsKey("SP_MyStyle_Apply") Then context.SP_MyStyle_Apply = CStr(updatedValues("SP_MyStyle_Apply"))
                If updatedValues.ContainsKey("SP_Shorten") Then context.SP_Shorten = CStr(updatedValues("SP_Shorten"))
                If updatedValues.ContainsKey("SP_Filibuster") Then context.SP_Filibuster = CStr(updatedValues("SP_Filibuster"))
                If updatedValues.ContainsKey("SP_ArgueAgainst") Then context.SP_ArgueAgainst = CStr(updatedValues("SP_ArgueAgainst"))
                If updatedValues.ContainsKey("SP_InsertClipboard") Then context.SP_InsertClipboard = CStr(updatedValues("SP_InsertClipboard"))
                If updatedValues.ContainsKey("SP_Summarize") Then context.SP_Summarize = CStr(updatedValues("SP_Summarize"))
                If updatedValues.ContainsKey("SP_Markup") Then context.SP_Markup = CStr(updatedValues("SP_Markup"))
                If updatedValues.ContainsKey("SP_JustifyMarkup") Then context.SP_JustifyMarkup = CStr(updatedValues("SP_JustifyMarkup"))
                If updatedValues.ContainsKey("SP_MailReply") Then context.SP_MailReply = CStr(updatedValues("SP_MailReply"))
                If updatedValues.ContainsKey("SP_MailSumup") Then context.SP_MailSumup = CStr(updatedValues("SP_MailSumup"))
                If updatedValues.ContainsKey("SP_MailSumup2") Then context.SP_MailSumup2 = CStr(updatedValues("SP_MailSumup2"))
                If updatedValues.ContainsKey("SP_AIMailSearch1") Then context.SP_AIMailSearch1 = CStr(updatedValues("SP_AIMailSearch1"))
                If updatedValues.ContainsKey("SP_AIMailSearch2") Then context.SP_AIMailSearch2 = CStr(updatedValues("SP_AIMailSearch2"))
                If updatedValues.ContainsKey("SP_AIMailSearch3") Then context.SP_AIMailSearch3 = CStr(updatedValues("SP_AIMailSearch3"))
                If updatedValues.ContainsKey("SP_FreestyleText") Then context.SP_FreestyleText = CStr(updatedValues("SP_FreestyleText"))
                If updatedValues.ContainsKey("SP_FreestyleNoText") Then context.SP_FreestyleNoText = CStr(updatedValues("SP_FreestyleNoText"))
                If updatedValues.ContainsKey("SP_Freestyle_Document") Then context.SP_Freestyle_Document = CStr(updatedValues("SP_Freestyle_Document"))
                If updatedValues.ContainsKey("SP_SwitchParty") Then context.SP_SwitchParty = CStr(updatedValues("SP_SwitchParty"))
                If updatedValues.ContainsKey("SP_Anonymize") Then context.SP_Anonymize = CStr(updatedValues("SP_Anonymize"))
                If updatedValues.ContainsKey("SP_SwitchParty_Document") Then context.SP_SwitchParty_Document = CStr(updatedValues("SP_SwitchParty_Document"))
                If updatedValues.ContainsKey("SP_Anonymize_Document") Then context.SP_Anonymize_Document = CStr(updatedValues("SP_Anonymize_Document"))
                If updatedValues.ContainsKey("SP_Rename") Then context.SP_Rename = CStr(updatedValues("SP_Rename"))
                If updatedValues.ContainsKey("SP_Regex") Then context.SP_Regex = CStr(updatedValues("SP_Regex"))
                If updatedValues.ContainsKey("SP_RemoveClutter") Then context.SP_RemoveClutter = CStr(updatedValues("SP_RemoveClutter"))
                If updatedValues.ContainsKey("SP_Redact") Then context.SP_Redact = CStr(updatedValues("SP_Redact"))
                If updatedValues.ContainsKey("SP_CheckforII") Then context.SP_CheckforII = CStr(updatedValues("SP_CheckforII"))
                If updatedValues.ContainsKey("SP_CheckforPhishing") Then context.SP_CheckforPhishing = CStr(updatedValues("SP_CheckforPhishing"))
                If updatedValues.ContainsKey("SP_Extract") Then context.SP_Extract = CStr(updatedValues("SP_Extract"))
                If updatedValues.ContainsKey("SP_ExtractBuilder") Then context.SP_ExtractBuilder = CStr(updatedValues("SP_ExtractBuilder"))
                If updatedValues.ContainsKey("SP_ExtractSchema") Then context.SP_ExtractSchema = CStr(updatedValues("SP_ExtractSchema"))
                If updatedValues.ContainsKey("SP_MergeDateRows") Then context.SP_MergeDateRows = CStr(updatedValues("SP_MergeDateRows"))
                If updatedValues.ContainsKey("SP_ContextSearch") Then context.SP_ContextSearch = CStr(updatedValues("SP_ContextSearch"))
                If updatedValues.ContainsKey("SP_ContextSearchMulti") Then context.SP_ContextSearchMulti = CStr(updatedValues("SP_ContextSearchMulti"))
                If updatedValues.ContainsKey("SP_RangeOfCells") Then context.SP_RangeOfCells = CStr(updatedValues("SP_RangeOfCells"))
                If updatedValues.ContainsKey("SP_ParseFile") Then context.SP_ParseFile = CStr(updatedValues("SP_ParseFile"))
                If updatedValues.ContainsKey("SP_Ignore") Then context.SP_Ignore = CStr(updatedValues("SP_Ignore"))
                If updatedValues.ContainsKey("SP_WriteNeatly") Then context.SP_WriteNeatly = CStr(updatedValues("SP_WriteNeatly"))
                If updatedValues.ContainsKey("SP_Add_KeepFormulasIntact") Then context.SP_Add_KeepFormulasIntact = CStr(updatedValues("SP_Add_KeepFormulasIntact"))
                If updatedValues.ContainsKey("SP_Add_KeepHTMLIntact") Then context.SP_Add_KeepHTMLIntact = CStr(updatedValues("SP_Add_KeepHTMLIntact"))
                If updatedValues.ContainsKey("SP_Add_KeepInlineIntact") Then context.SP_Add_KeepInlineIntact = CStr(updatedValues("SP_Add_KeepInlineIntact"))
                If updatedValues.ContainsKey("SP_Add_NoMarkdown") Then context.SP_Add_NoMarkdown = CStr(updatedValues("SP_Add_NoMarkdown"))
                If updatedValues.ContainsKey("SP_Add_Bubbles") Then context.SP_Add_Bubbles = CStr(updatedValues("SP_Add_Bubbles"))
                If updatedValues.ContainsKey("SP_Add_BubblesReply") Then context.SP_Add_BubblesReply = CStr(updatedValues("SP_Add_BubblesReply"))
                If updatedValues.ContainsKey("SP_Add_BubblesExtract") Then context.SP_Add_BubblesExtract = CStr(updatedValues("SP_Add_BubblesExtract"))
                If updatedValues.ContainsKey("SP_Add_Bubbles_Format") Then context.SP_Add_Bubbles_Format = CStr(updatedValues("SP_Add_Bubbles_Format"))
                If updatedValues.ContainsKey("SP_Add_Batch") Then context.SP_Add_Batch = CStr(updatedValues("SP_Add_Batch"))
                If updatedValues.ContainsKey("SP_Add_Tooling") Then context.SP_Add_Tooling = CStr(updatedValues("SP_Add_Tooling"))
                If updatedValues.ContainsKey("SP_Add_Markers") Then context.SP_Add_Markers = CStr(updatedValues("SP_Add_Markers"))
                If updatedValues.ContainsKey("SP_Add_Slides") Then context.SP_Add_Slides = CStr(updatedValues("SP_Add_Slides"))
                If updatedValues.ContainsKey("SP_Add_Chart") Then context.SP_Add_Chart = CStr(updatedValues("SP_Add_Chart"))
                If updatedValues.ContainsKey("SP_Add_Chart_App") Then context.SP_Add_Chart_App = CStr(updatedValues("SP_Add_Chart_App"))
                If updatedValues.ContainsKey("SP_Add_PrivacyProtection") Then context.SP_Add_PrivacyProtection = CStr(updatedValues("SP_Add_PrivacyProtection"))
                If updatedValues.ContainsKey("SP_BubblesExcel") Then context.SP_BubblesExcel = CStr(updatedValues("SP_BubblesExcel"))
                If updatedValues.ContainsKey("SP_Add_Revisions") Then context.SP_Add_Revisions = CStr(updatedValues("SP_Add_Revisions"))
                If updatedValues.ContainsKey("SP_MarkupRegex") Then context.SP_MarkupRegex = CStr(updatedValues("SP_MarkupRegex"))
                If updatedValues.ContainsKey("SP_ChatWord") Then context.SP_ChatWord = CStr(updatedValues("SP_ChatWord"))
                If updatedValues.ContainsKey("SP_HelpMe") Then context.SP_HelpMe = CStr(updatedValues("SP_HelpMe"))
                If updatedValues.ContainsKey("SP_DiscussThis_SortOut") Then context.SP_DiscussThis_SortOut = CStr(updatedValues("SP_DiscussThis_SortOut"))
                If updatedValues.ContainsKey("SP_DiscussThis_SumUp") Then context.SP_DiscussThis_SumUp = CStr(updatedValues("SP_DiscussThis_SumUp"))
                If updatedValues.ContainsKey("SP_MailMover") Then context.SP_MailMover = CStr(updatedValues("SP_MailMover"))
                If updatedValues.ContainsKey("SP_InboxBoard") Then context.SP_InboxBoard = CStr(updatedValues("SP_InboxBoard"))
                If updatedValues.ContainsKey("SP_SplitPDF") Then context.SP_SplitPDF = CStr(updatedValues("SP_SplitPDF"))
                If updatedValues.ContainsKey("SP_ExhibitNumber") Then context.SP_ExhibitNumber = CStr(updatedValues("SP_ExhibitNumber"))
                If updatedValues.ContainsKey("SP_MarkupReview_Compliance") Then context.SP_MarkupReview_Compliance = CStr(updatedValues("SP_MarkupReview_Compliance"))
                If updatedValues.ContainsKey("SP_MarkupReview_CrossClause") Then context.SP_MarkupReview_CrossClause = CStr(updatedValues("SP_MarkupReview_CrossClause"))
                If updatedValues.ContainsKey("SP_AutoPilot") Then context.SP_AutoPilot = CStr(updatedValues("SP_AutoPilot"))
                If updatedValues.ContainsKey("SP_AutoPilot_NoTools") Then context.SP_AutoPilot_NoTools = CStr(updatedValues("SP_AutoPilot_NoTools"))
                If updatedValues.ContainsKey("SP_Chat") Then context.SP_Chat = CStr(updatedValues("SP_Chat"))
                If updatedValues.ContainsKey("SP_Add_ChatWord_Commands") Then context.SP_Add_ChatWord_Commands = CStr(updatedValues("SP_Add_ChatWord_Commands"))
                If updatedValues.ContainsKey("SP_Add_Chat_NoCommands") Then context.SP_Add_Chat_NoCommands = CStr(updatedValues("SP_Add_Chat_NoCommands"))
                If updatedValues.ContainsKey("SP_ChatExcel") Then context.SP_ChatExcel = CStr(updatedValues("SP_ChatExcel"))
                If updatedValues.ContainsKey("SP_Add_ChatExcel_Commands") Then context.SP_Add_ChatExcel_Commands = CStr(updatedValues("SP_Add_ChatExcel_Commands"))
                If updatedValues.ContainsKey("SP_Add_MergePrompt") Then context.SP_Add_MergePrompt = CStr(updatedValues("SP_Add_MergePrompt"))
                If updatedValues.ContainsKey("SP_Add_InkyMemory") Then context.SP_Add_InkyMemory = CStr(updatedValues("SP_Add_InkyMemory"))
                If updatedValues.ContainsKey("SP_FindPrompts") Then context.SP_FindPrompts = CStr(updatedValues("SP_FindPrompts"))
                If updatedValues.ContainsKey("SP_MergePrompt") Then context.SP_MergePrompt = CStr(updatedValues("SP_MergePrompt"))
                If updatedValues.ContainsKey("SP_MergePrompt2") Then context.SP_MergePrompt2 = CStr(updatedValues("SP_MergePrompt2"))
                If updatedValues.ContainsKey("M365ClientID") Then context.INI_M365ClientId = CStr(updatedValues("M365ClientID"))
                If updatedValues.ContainsKey("M365TenantID") Then context.INI_M365TenantId = CStr(updatedValues("M365TenantID"))
                If updatedValues.ContainsKey("M365Scopes") Then context.INI_M365Scopes = CStr(updatedValues("M365Scopes"))
                If updatedValues.ContainsKey("ISearch") Then context.INI_ISearch = CBool(updatedValues("ISearch"))
                If updatedValues.ContainsKey("ISearch_Approve") Then context.INI_ISearch_Approve = CBool(updatedValues("ISearch_Approve"))
                If updatedValues.ContainsKey("ISearch_URL") Then context.INI_ISearch_URL = CStr(updatedValues("ISearch_URL"))
                If updatedValues.ContainsKey("ISearch_ResponseMask1") Then context.INI_ISearch_ResponseMask1 = CStr(updatedValues("ISearch_ResponseMask1"))
                If updatedValues.ContainsKey("ISearch_ResponseMask2") Then context.INI_ISearch_ResponseMask2 = CStr(updatedValues("ISearch_ResponseMask2"))
                If updatedValues.ContainsKey("ISearch_Name") Then context.INI_ISearch_Name = CStr(updatedValues("ISearch_Name"))
                If updatedValues.ContainsKey("ISearch_Tries") Then context.INI_ISearch_Tries = CInt(updatedValues("ISearch_Tries"))
                If updatedValues.ContainsKey("ISearch_Results") Then context.INI_ISearch_Results = CInt(updatedValues("ISearch_Results"))
                If updatedValues.ContainsKey("ISearch_MaxDepth") Then context.INI_ISearch_MaxDepth = CInt(updatedValues("ISearch_MaxDepth"))
                If updatedValues.ContainsKey("ISearch_Timeout") Then context.INI_ISearch_Timeout = CLng(updatedValues("ISearch_Timeout"))
                If updatedValues.ContainsKey("ISearch_SearchTerm_SP") Then context.INI_ISearch_SearchTerm_SP = CStr(updatedValues("ISearch_SearchTerm_SP"))
                If updatedValues.ContainsKey("ISearch_Apply_SP") Then context.INI_ISearch_Apply_SP = CStr(updatedValues("ISearch_Apply_SP"))
                If updatedValues.ContainsKey("ISearch_Apply_SP_Markup") Then context.INI_ISearch_Apply_SP_Markup = CStr(updatedValues("ISearch_Apply_SP_Markup"))
                If updatedValues.ContainsKey("Lib") Then context.INI_Lib = CBool(updatedValues("Lib"))
                If updatedValues.ContainsKey("Lib_File") Then context.INI_Lib_File = CStr(updatedValues("Lib_File"))
                If updatedValues.ContainsKey("Lib_Timeout") Then context.INI_Lib_Timeout = CLng(updatedValues("Lib_Timeout"))
                If updatedValues.ContainsKey("Lib_Find_SP") Then context.INI_Lib_Find_SP = CStr(updatedValues("Lib_Find_SP"))
                If updatedValues.ContainsKey("Lib_Apply_SP") Then context.INI_Lib_Apply_SP = CStr(updatedValues("Lib_Apply_SP"))
                If updatedValues.ContainsKey("Lib_Apply_SP_Markup") Then context.INI_Lib_Apply_SP_Markup = CStr(updatedValues("Lib_Apply_SP_Markup"))
                If updatedValues.ContainsKey("MarkupMethodHelper") Then context.INI_MarkupMethodHelper = CInt(updatedValues("MarkupMethodHelper"))
                If updatedValues.ContainsKey("MarkupMethodWord") Then context.INI_MarkupMethodWord = CInt(updatedValues("MarkupMethodWord"))
                If updatedValues.ContainsKey("MarkupMethodWordOverride") Then context.INI_MarkupMethodWordOverride = CStr(updatedValues("MarkupMethodWordOverride"))
                If updatedValues.ContainsKey("MarkupMethodOutlookOverride") Then context.INI_MarkupMethodOutlookOverride = CStr(updatedValues("MarkupMethodOutlookOverride"))
                If updatedValues.ContainsKey("MarkupAuthor") Then context.INI_MarkupAuthor = CStr(updatedValues("MarkupAuthor"))
                If updatedValues.ContainsKey("SimpleMenuOverride") Then context.INI_SimpleMenuOverride = CBool(updatedValues("SimpleMenuOverride"))
                If updatedValues.ContainsKey("SimpleMenuHide") Then context.INI_SimpleMenuHide = CStr(updatedValues("SimpleMenuHide"))
                If updatedValues.ContainsKey("InkyAutoOutlookDefault") Then context.INI_InkyAutoOutlookDefault = CBool(updatedValues("InkyAutoOutlookDefault"))
                If updatedValues.ContainsKey("InkyAutoWordDefault") Then context.INI_InkyAutoWordDefault = CBool(updatedValues("InkyAutoWordDefault"))
                If updatedValues.ContainsKey("SimpleMenuDefault") Then context.INI_SimpleMenuDefault = CBool(updatedValues("SimpleMenuDefault"))
                If updatedValues.ContainsKey("MenuBlock") Then context.INI_MenuBlock = CStr(updatedValues("MenuBlock"))
                If updatedValues.ContainsKey("LogRedactionTerms") Then context.INI_LogRedactionTerms = CStr(updatedValues("LogRedactionTerms"))
                If updatedValues.ContainsKey("WebServerBlock") Then context.INI_WebServerBlock = CInt(updatedValues("WebServerBlock"))
                If updatedValues.ContainsKey("ShortcutsWordExcel") Then context.INI_ShortcutsWordExcel = CStr(updatedValues("ShortcutsWordExcel"))
                If updatedValues.ContainsKey("ContextMenu") Then context.INI_ContextMenu = CBool(updatedValues("ContextMenu"))
                If updatedValues.ContainsKey("NoLocalConfig") Then context.INI_NoLocalConfig = CBool(updatedValues("NoLocalConfig"))
                If updatedValues.ContainsKey("CentralConfigClients") Then context.INI_CentralConfigClients = CStr(updatedValues("CentralConfigClients"))
                If updatedValues.ContainsKey("CentralConfigPW") Then context.INI_CentralConfigPW = CStr(updatedValues("CentralConfigPW"))
                If updatedValues.ContainsKey("ForceDrawioLocal") Then context.INI_ForceDrawioLocal = CBool(updatedValues("ForceDrawioLocal"))
                If updatedValues.ContainsKey("AllowLegacyDocFiles") Then context.INI_AllowLegacyDocFiles = CBool(updatedValues("AllowLegacyDocFiles"))
                If updatedValues.ContainsKey("JsRunDisable") Then context.INI_JsRunDisable = CBool(updatedValues("JsRunDisable"))
                If updatedValues.ContainsKey("BrowserToolsDisable") Then context.INI_BrowserToolsDisable = CBool(updatedValues("BrowserToolsDisable"))
                If updatedValues.ContainsKey("PlayWrightPath") Then context.INI_PlayWrightPath = CStr(updatedValues("PlayWrightPath"))
                If updatedValues.ContainsKey("PlayWrightUseLocalCache") Then context.INI_PlayWrightUseLocalCache = CBool(updatedValues("PlayWrightUseLocalCache"))
                If updatedValues.ContainsKey("EnablePrivacyForSearch") Then context.INI_EnablePrivacyForSearch = CBool(updatedValues("EnablePrivacyForSearch"))
                If updatedValues.ContainsKey("UpdateCheckInterval") Then context.INI_UpdateCheckInterval = CInt(updatedValues("UpdateCheckInterval"))
                    If updatedValues.ContainsKey("UpdatePath") Then context.INI_UpdatePath = CStr(updatedValues("UpdatePath"))
                    If updatedValues.ContainsKey("HelpMeInkyPath") Then context.INI_HelpMeInkyPath = CStr(updatedValues("HelpMeInkyPath"))
                    If updatedValues.ContainsKey("DiscussInkyPath") Then context.INI_DiscussInkyPath = CStr(updatedValues("DiscussInkyPath"))
                    If updatedValues.ContainsKey("DiscussInkyPathLocal") Then context.INI_DiscussInkyPathLocal = CStr(updatedValues("DiscussInkyPathLocal"))
                    If updatedValues.ContainsKey("RedactionInstructionsPath") Then context.INI_RedactionInstructionsPath = CStr(updatedValues("RedactionInstructionsPath"))
                    If updatedValues.ContainsKey("RedactionInstructionsPathLocal") Then context.INI_RedactionInstructionsPathLocal = CStr(updatedValues("RedactionInstructionsPathLocal"))
                    If updatedValues.ContainsKey("ExtractorPath") Then context.INI_ExtractorPath = CStr(updatedValues("ExtractorPath"))
                    If updatedValues.ContainsKey("ExtractorPathLocal") Then context.INI_ExtractorPathLocal = CStr(updatedValues("ExtractorPathLocal"))
                    If updatedValues.ContainsKey("TabularReviewPath") Then context.INI_TabularReviewPath = CStr(updatedValues("TabularReviewPath"))
                    If updatedValues.ContainsKey("TabularReviewPathLocal") Then context.INI_TabularReviewPathLocal = CStr(updatedValues("TabularReviewPathLocal"))
                    If updatedValues.ContainsKey("RenameLibPath") Then context.INI_RenameLibPath = CStr(updatedValues("RenameLibPath"))
                    If updatedValues.ContainsKey("RenameLibPathLocal") Then context.INI_RenameLibPathLocal = CStr(updatedValues("RenameLibPathLocal"))
                    If updatedValues.ContainsKey("MailMoverPath") Then context.INI_MailMoverPath = CStr(updatedValues("MailMoverPath"))
                    If updatedValues.ContainsKey("MailMoverPathLocal") Then context.INI_MailMoverPathLocal = CStr(updatedValues("MailMoverPathLocal"))
                    If updatedValues.ContainsKey("DataCollectorPath") Then context.INI_DataCollectorPath = CStr(updatedValues("DataCollectorPath"))
                    If updatedValues.ContainsKey("SpeechModelPath") Then context.INI_SpeechModelPath = CStr(updatedValues("SpeechModelPath"))
                    If updatedValues.ContainsKey("LocalModelPath") Then context.INI_LocalModelPath = CStr(updatedValues("LocalModelPath"))
                    If updatedValues.ContainsKey("DictionaryPath") Then context.INI_DictionaryPath = CStr(updatedValues("DictionaryPath"))
                    If updatedValues.ContainsKey("DictionaryPathLocal") Then context.INI_DictionaryPathLocal = CStr(updatedValues("DictionaryPathLocal"))
                    If updatedValues.ContainsKey("DictionarySegmentPrompt") Then context.INI_DictionarySegmentPrompt = CBool(updatedValues("DictionarySegmentPrompt"))
                    If updatedValues.ContainsKey("STT_Google") Then context.INI_STT_Google = CStr(updatedValues("STT_Google"))
                    If updatedValues.ContainsKey("STT_Google_ProjectID") Then context.INI_STT_Google_ProjectID = CStr(updatedValues("STT_Google_ProjectID"))
                    If updatedValues.ContainsKey("STT_OpenAI") Then context.INI_STT_OpenAI = CStr(updatedValues("STT_OpenAI"))
                    If updatedValues.ContainsKey("STT_Azure") Then context.INI_STT_Azure = CStr(updatedValues("STT_Azure"))
                    If updatedValues.ContainsKey("STT_Azure_SpeechKey") Then context.INI_STT_Azure_SpeechKey = CStr(updatedValues("STT_Azure_SpeechKey"))
                    If updatedValues.ContainsKey("TTSEndpoint") Then context.INI_TTSEndpoint = CStr(updatedValues("TTSEndpoint"))
                    If updatedValues.ContainsKey("PromptLib") Then context.INI_PromptLibPath = CStr(updatedValues("PromptLib"))
                    If updatedValues.ContainsKey("PromptLibLocal") Then context.INI_PromptLibPathLocal = CStr(updatedValues("PromptLibLocal"))
                    If updatedValues.ContainsKey("MyStylePath") Then context.INI_MyStylePath = CStr(updatedValues("MyStylePath"))
                    If updatedValues.ContainsKey("AlternateModelPath") Then context.INI_AlternateModelPath = CStr(updatedValues("AlternateModelPath"))
                    If updatedValues.ContainsKey("SpecialServicePath") Then context.INI_SpecialServicePath = CStr(updatedValues("SpecialServicePath"))
                    If updatedValues.ContainsKey("FindClausePath") Then context.INI_FindClausePath = CStr(updatedValues("FindClausePath"))
                    If updatedValues.ContainsKey("FindClausePathLocal") Then context.INI_FindClausePathLocal = CStr(updatedValues("FindClausePathLocal"))
                    If updatedValues.ContainsKey("AgentResourcesPath") Then context.INI_AgentResourcesPath = CStr(updatedValues("AgentResourcesPath"))
                    If updatedValues.ContainsKey("AgentResourcesPathLocal") Then context.INI_AgentResourcesPathLocal = CStr(updatedValues("AgentResourcesPathLocal"))
                    If updatedValues.ContainsKey("WebAgentPath") Then context.INI_WebAgentPath = CStr(updatedValues("WebAgentPath"))
                    If updatedValues.ContainsKey("WebAgentPathLocal") Then context.INI_WebAgentPathLocal = CStr(updatedValues("WebAgentPathLocal"))
                    If updatedValues.ContainsKey("SnapshotLibPath") Then context.INI_SnapshotLibPath = CStr(updatedValues("SnapshotLibPath"))
                    If updatedValues.ContainsKey("SnapshotLibPathLocal") Then context.INI_SnapshotLibPathLocal = CStr(updatedValues("SnapshotLibPathLocal"))
                    If updatedValues.ContainsKey("DocCheckPath") Then context.INI_DocCheckPath = CStr(updatedValues("DocCheckPath"))
                    If updatedValues.ContainsKey("DocCheckPathLocal") Then context.INI_DocCheckPathLocal = CStr(updatedValues("DocCheckPathLocal"))
                    If updatedValues.ContainsKey("DocStylePath") Then context.INI_DocStylePath = CStr(updatedValues("DocStylePath"))
                    If updatedValues.ContainsKey("DocStylePathLocal") Then context.INI_DocStylePathLocal = CStr(updatedValues("DocStylePathLocal"))
                    If updatedValues.ContainsKey("PromptLib_Transcript") Then context.INI_PromptLibPath_Transcript = CStr(updatedValues("PromptLib_Transcript"))
                    If updatedValues.ContainsKey("HttpStack") Then context.INI_HttpStack = CStr(updatedValues("HttpStack"))
                    If updatedValues.ContainsKey("BrandingName") Then context.INI_BrandingName = CStr(updatedValues("BrandingName"))
                    If updatedValues.ContainsKey("LogoPath") Then context.INI_LogoPath = CStr(updatedValues("LogoPath"))
                    If updatedValues.ContainsKey("LogoPathMedium") Then context.INI_LogoPathMedium = CStr(updatedValues("LogoPathMedium"))
                    If updatedValues.ContainsKey("LogoPathLarge") Then context.INI_LogoPathLarge = CStr(updatedValues("LogoPathLarge"))
                    If updatedValues.ContainsKey("NoHelperDownload") Then context.INI_NoHelperDownload = CBool(updatedValues("NoHelperDownload"))
                    If updatedValues.ContainsKey("LicenseCounterPath") Then context.INI_LicenseCounterPath = CStr(updatedValues("LicenseCounterPath"))
                    If updatedValues.ContainsKey("LicenseCounterMethod") Then context.INI_LicenseCounterMethod = CStr(updatedValues("LicenseCounterMethod"))
                    If updatedValues.ContainsKey("LicenseCounterIntervall") Then context.INI_LicenseCounterIntervall = ParseLicenseCounterIntervall(System.Convert.ToString(updatedValues("LicenseCounterIntervall"), System.Globalization.CultureInfo.InvariantCulture))
                    If updatedValues.ContainsKey("LicenseCounterAnon") Then context.INI_LicenseCounterAnon = CBool(updatedValues("LicenseCounterAnon"))
                    If updatedValues.ContainsKey("InkyMemoryCap") Then context.INI_InkyMemoryCap = CInt(updatedValues("InkyMemoryCap"))
                    If updatedValues.ContainsKey("AutoPilot") Then context.INI_AutoPilot = CStr(updatedValues("AutoPilot"))
                    If updatedValues.ContainsKey("ToolingLogWindow") Then context.INI_ToolingLogWindow = CBool(updatedValues("ToolingLogWindow"))
                    If updatedValues.ContainsKey("ToolingDryRun") Then context.INI_ToolingDryRun = CBool(updatedValues("ToolingDryRun"))
                    If updatedValues.ContainsKey("ToolingMaximumIterations") Then context.INI_ToolingMaximumIterations = CInt(updatedValues("ToolingMaximumIterations"))
                    If updatedValues.ContainsKey("AutoPilotLogDiagnosticsMaxInputChars") Then context.INI_AutoPilotLogDiagnosticsMaxInputChars = ParseAgentContextInteger(System.Convert.ToString(updatedValues("AutoPilotLogDiagnosticsMaxInputChars"), System.Globalization.CultureInfo.InvariantCulture), "AutoPilotLogDiagnosticsMaxInputChars", DEFAULT_AUTO_PILOT_LOG_DIAGNOSTICS_MAX_INPUT_CHARS, 10000, True)
                    If updatedValues.ContainsKey("TextAnalyzeMaxSourceChars") Then context.INI_TextAnalyzeMaxSourceChars = ParseAgentContextInteger(System.Convert.ToString(updatedValues("TextAnalyzeMaxSourceChars"), System.Globalization.CultureInfo.InvariantCulture), "TextAnalyzeMaxSourceChars", DEFAULT_TEXT_ANALYZE_MAX_SOURCE_CHARS, 1)
                    If updatedValues.ContainsKey("TextAnalyzeMaxInstructionChars") Then context.INI_TextAnalyzeMaxInstructionChars = ParseAgentContextInteger(System.Convert.ToString(updatedValues("TextAnalyzeMaxInstructionChars"), System.Globalization.CultureInfo.InvariantCulture), "TextAnalyzeMaxInstructionChars", DEFAULT_TEXT_ANALYZE_MAX_INSTRUCTION_CHARS, 1)
                    If updatedValues.ContainsKey("TextAnalyzeMaxAdditionalContextChars") Then context.INI_TextAnalyzeMaxAdditionalContextChars = ParseAgentContextInteger(System.Convert.ToString(updatedValues("TextAnalyzeMaxAdditionalContextChars"), System.Globalization.CultureInfo.InvariantCulture), "TextAnalyzeMaxAdditionalContextChars", DEFAULT_TEXT_ANALYZE_MAX_ADDITIONAL_CONTEXT_CHARS, 0)
                    If updatedValues.ContainsKey("ToolResponseRecoveryBudgetChars") Then context.INI_ToolResponseRecoveryBudgetChars = ParseAgentContextInteger(System.Convert.ToString(updatedValues("ToolResponseRecoveryBudgetChars"), System.Globalization.CultureInfo.InvariantCulture), "ToolResponseRecoveryBudgetChars", DEFAULT_TOOL_RESPONSE_RECOVERY_BUDGET_CHARS, 1)
                    If updatedValues.ContainsKey("ToolResponseCompactOnlyAfterEmpty") Then context.INI_ToolResponseCompactOnlyAfterEmpty = ParseAgentContextBoolean(System.Convert.ToString(updatedValues("ToolResponseCompactOnlyAfterEmpty"), System.Globalization.CultureInfo.InvariantCulture), "ToolResponseCompactOnlyAfterEmpty", DEFAULT_TOOL_RESPONSE_COMPACT_ONLY_AFTER_EMPTY)
                    If updatedValues.ContainsKey("ToolResponseKeepRecentFullCount") Then context.INI_ToolResponseKeepRecentFullCount = ParseAgentContextInteger(System.Convert.ToString(updatedValues("ToolResponseKeepRecentFullCount"), System.Globalization.CultureInfo.InvariantCulture), "ToolResponseKeepRecentFullCount", DEFAULT_TOOL_RESPONSE_KEEP_RECENT_FULL_COUNT, 0)
                    If updatedValues.ContainsKey("ToolResultReferenceThresholdChars") Then context.INI_ToolResultReferenceThresholdChars = ParseAgentContextInteger(System.Convert.ToString(updatedValues("ToolResultReferenceThresholdChars"), System.Globalization.CultureInfo.InvariantCulture), "ToolResultReferenceThresholdChars", DEFAULT_TOOL_RESULT_REFERENCE_THRESHOLD_CHARS, 0)
                    If updatedValues.ContainsKey("ToolResultReferencePreviewChars") Then context.INI_ToolResultReferencePreviewChars = ParseAgentContextInteger(System.Convert.ToString(updatedValues("ToolResultReferencePreviewChars"), System.Globalization.CultureInfo.InvariantCulture), "ToolResultReferencePreviewChars", DEFAULT_TOOL_RESULT_REFERENCE_PREVIEW_CHARS, 0)
                    If updatedValues.ContainsKey("SubAgentLargeToolResponseThresholdChars") Then context.INI_SubAgentLargeToolResponseThresholdChars = ParseAgentContextInteger(System.Convert.ToString(updatedValues("SubAgentLargeToolResponseThresholdChars"), System.Globalization.CultureInfo.InvariantCulture), "SubAgentLargeToolResponseThresholdChars", DEFAULT_SUB_AGENT_LARGE_TOOL_RESPONSE_THRESHOLD_CHARS, 1)
                    If updatedValues.ContainsKey("SubAgentLargeToolResponseExcerptChars") Then context.INI_SubAgentLargeToolResponseExcerptChars = ParseAgentContextInteger(System.Convert.ToString(updatedValues("SubAgentLargeToolResponseExcerptChars"), System.Globalization.CultureInfo.InvariantCulture), "SubAgentLargeToolResponseExcerptChars", DEFAULT_SUB_AGENT_LARGE_TOOL_RESPONSE_EXCERPT_CHARS, 0)
                    If updatedValues.ContainsKey("ContextExpandDefaultChars") Then context.INI_ContextExpandDefaultChars = ParseAgentContextInteger(System.Convert.ToString(updatedValues("ContextExpandDefaultChars"), System.Globalization.CultureInfo.InvariantCulture), "ContextExpandDefaultChars", DEFAULT_CONTEXT_EXPAND_DEFAULT_CHARS, 1)
                    If updatedValues.ContainsKey("ContextExpandMaxChars") Then context.INI_ContextExpandMaxChars = ParseAgentContextInteger(System.Convert.ToString(updatedValues("ContextExpandMaxChars"), System.Globalization.CultureInfo.InvariantCulture), "ContextExpandMaxChars", DEFAULT_CONTEXT_EXPAND_MAX_CHARS, 1)
                    If updatedValues.ContainsKey("EvidenceReplayCoreMaxChars") Then context.INI_EvidenceReplayCoreMaxChars = ParseAgentContextInteger(System.Convert.ToString(updatedValues("EvidenceReplayCoreMaxChars"), System.Globalization.CultureInfo.InvariantCulture), "EvidenceReplayCoreMaxChars", DEFAULT_EVIDENCE_REPLAY_CORE_MAX_CHARS, 1)
                    If updatedValues.ContainsKey("EvidenceReplayMaxExactStringChars") Then context.INI_EvidenceReplayMaxExactStringChars = ParseAgentContextInteger(System.Convert.ToString(updatedValues("EvidenceReplayMaxExactStringChars"), System.Globalization.CultureInfo.InvariantCulture), "EvidenceReplayMaxExactStringChars", DEFAULT_EVIDENCE_REPLAY_MAX_EXACT_STRING_CHARS, 0)
                    If updatedValues.ContainsKey("EvidenceReplayPreferredArrayItemProperties") Then context.INI_EvidenceReplayPreferredArrayItemProperties = ParseAgentContextInteger(System.Convert.ToString(updatedValues("EvidenceReplayPreferredArrayItemProperties"), System.Globalization.CultureInfo.InvariantCulture), "EvidenceReplayPreferredArrayItemProperties", DEFAULT_EVIDENCE_REPLAY_PREFERRED_ARRAY_ITEM_PROPERTIES, 1)
                    If updatedValues.ContainsKey("ToolResponsePayloadBudgetChars") Then context.INI_ToolResponsePayloadBudgetChars = CInt(updatedValues("ToolResponsePayloadBudgetChars"))
                    If updatedValues.ContainsKey("BudgetMediumCompactionThresholdChars") Then context.INI_BudgetMediumCompactionThresholdChars = CInt(updatedValues("BudgetMediumCompactionThresholdChars"))
                    If updatedValues.ContainsKey("BudgetAggressiveCompactionThresholdChars") Then context.INI_BudgetAggressiveCompactionThresholdChars = CInt(updatedValues("BudgetAggressiveCompactionThresholdChars"))
                    If updatedValues.ContainsKey("BudgetCompactionPreviewChars") Then context.INI_BudgetCompactionPreviewChars = CInt(updatedValues("BudgetCompactionPreviewChars"))
                    If updatedValues.ContainsKey("UpdateIni") Then context.INI_UpdateIni = CBool(updatedValues("UpdateIni"))
                    If updatedValues.ContainsKey("UpdateIniAllowRemote") Then context.INI_UpdateIniAllowRemote = CBool(updatedValues("UpdateIniAllowRemote"))
                    If updatedValues.ContainsKey("UpdateIniNoSignature") Then context.INI_UpdateIniNoSignature = CBool(updatedValues("UpdateIniNoSignature"))
                    If updatedValues.ContainsKey("UpdateSource") Then context.INI_UpdateSource = CStr(updatedValues("UpdateSource"))
                    If updatedValues.ContainsKey("UpdateIniClients") Then context.INI_UpdateIniClients = CStr(updatedValues("UpdateIniClients"))
                    If updatedValues.ContainsKey("UpdateIniIgnoreOverride") Then context.INI_UpdateIniIgnoreOverride = CStr(updatedValues("UpdateIniIgnoreOverride"))
                    If updatedValues.ContainsKey("UpdateIniSilentMode") Then context.INI_UpdateIniSilentMode = CInt(updatedValues("UpdateIniSilentMode"))
                    If updatedValues.ContainsKey("UpdateIniSilentLog") Then context.INI_UpdateIniSilentLog = CBool(updatedValues("UpdateIniSilentLog"))
                    If updatedValues.ContainsKey("ISearch_ResponseURLStart") Then context.INI_ISearch_ResponseURLStart = CStr(updatedValues("ISearch_ResponseURLStart"))
                    If updatedValues.ContainsKey("AssemblePath") Then context.INI_AssemblePath = CStr(updatedValues("AssemblePath"))
                    If updatedValues.ContainsKey("AssemblePathLocal") Then context.INI_AssemblePathLocal = CStr(updatedValues("AssemblePathLocal"))
                    If updatedValues.ContainsKey("SemanticArchiveCatalogPathLocal") Then context.INI_SemanticArchiveCatalogPathLocal = CStr(updatedValues("SemanticArchiveCatalogPathLocal"))
                    If updatedValues.ContainsKey("SemanticArchiveCatalogLibraryPath") Then context.INI_SemanticArchiveCatalogLibraryPath = CStr(updatedValues("SemanticArchiveCatalogLibraryPath"))
                    Dim semanticArchiveUpdates As New System.Collections.Generic.Dictionary(Of System.String, System.String)(System.StringComparer.OrdinalIgnoreCase)
                    For Each semanticArchiveKey As System.String In SemanticArchiveConfiguration.GlobalKeys()
                        If SemanticArchiveConfiguration.IsOperationalKey(semanticArchiveKey) AndAlso updatedValues.ContainsKey(semanticArchiveKey) Then
                            semanticArchiveUpdates(semanticArchiveKey) = System.Convert.ToString(updatedValues(semanticArchiveKey), System.Globalization.CultureInfo.InvariantCulture)
                        End If
                    Next
                    If updatedValues.ContainsKey("KnowledgeStorePath") Then context.INI_KnowledgeStorePath = CStr(updatedValues("KnowledgeStorePath"))
                    If updatedValues.ContainsKey("KnowledgeStorePathLocal") Then context.INI_KnowledgeStorePathLocal = CStr(updatedValues("KnowledgeStorePathLocal"))
                    If updatedValues.ContainsKey("KnowledgeStoreOwner") Then context.INI_KnowledgeStoreOwner = CStr(updatedValues("KnowledgeStoreOwner"))
                    If updatedValues.ContainsKey("KnowledgeStoreUseLLMIndex") Then context.INI_KnowledgeStoreUseLLMIndex = CBool(updatedValues("KnowledgeStoreUseLLMIndex"))
                    If updatedValues.ContainsKey("AssembleExecMaxChars") Then context.INI_AssembleExecMaxChars = CInt(updatedValues("AssembleExecMaxChars"))
                    If updatedValues.ContainsKey("AssembleMaxContextSummaryChars") Then context.INI_AssembleMaxContextSummaryChars = CInt(updatedValues("AssembleMaxContextSummaryChars"))
                    If updatedValues.ContainsKey("SP_Assemble_Plan") Then context.SP_Assemble_Plan = CStr(updatedValues("SP_Assemble_Plan"))
                    If updatedValues.ContainsKey("SP_Assemble_Execute") Then context.SP_Assemble_Execute = CStr(updatedValues("SP_Assemble_Execute"))
                    If updatedValues.ContainsKey("SP_Assemble_Summarize") Then context.SP_Assemble_Summarize = CStr(updatedValues("SP_Assemble_Summarize"))

                    If temporaryNoLocalConfigOverride Then
                        context.INI_NoLocalConfig = originalNoLocalConfigValue
                    End If

                    ' Call UpdateAppConfig after all updates
                    UpdateAppConfigCore(context, semanticArchiveUpdates)
                End If
        End Sub

        ''' <summary>
        ''' Shows a modal "About" dialog for the current application instance.
        ''' The dialog displays application identifiers, license status information, and additional static text,
        ''' and provides buttons to view third-party license text and to reset stored license information.
        ''' </summary>
        ''' <param name="owner">Owner window used for theming (background color) and modal display.</param>
        ''' <param name="context">Shared context providing the current application identifier (<c>RDV</c>).</param>

        Public Shared Sub ShowAboutWindow(owner As System.Windows.Forms.Form, context As ISharedContext)
            ' Example of using the same font and appearance as ShowWindowsSettings
            Dim standardFont As New System.Drawing.Font("Segoe UI", 9.0F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

            Dim baseWidth As Integer = 450
            Dim formWidth As Integer = CInt(baseWidth * 1.3)

            Dim BrandedVersion As String = If(String.IsNullOrWhiteSpace(INI_LogoPath_Cached & INI_LogoPathMedium_Cached & INI_LogoPathLarge_Cached), "", If(String.IsNullOrWhiteSpace(context.INI_BrandingName), "Branded version", $"Branded version For {context.INI_BrandingName}"))

            ' Calculate height based on text content
            Dim ExpireText As String = vbCrLf & vbCrLf & GetLicenseStatusShort()
            Dim monitorLink As String = If(context.INI_MonitorLink, "").Trim()
            Dim monitorUri As System.Uri = Nothing
            Dim hasClickableMonitorLink As Boolean =
                System.Uri.TryCreate(monitorLink, System.UriKind.Absolute, monitorUri) AndAlso
                (String.Equals(monitorUri.Scheme, System.Uri.UriSchemeHttp, StringComparison.OrdinalIgnoreCase) OrElse
                 String.Equals(monitorUri.Scheme, System.Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase))
            Dim statusLinePlain As String = If(hasClickableMonitorLink, $"{vbCrLf}{vbCrLf}Status: {monitorLink}", "")

            Dim testRichTextBox As New System.Windows.Forms.RichTextBox() With {
                            .Font = standardFont,
                            .Text = $"{AN}{vbCrLf}{context.RDV}{ExpireText}{vbCrLf}{If(BrandedVersion = "", "", $"{vbCrLf}{BrandedVersion}{vbCrLf}")}{vbCrLf}By David Rosenthal & Team{vbCrLf}{vbCrLf}{CopyrightNotice}{vbCrLf}{vbCrLf}All rights reserved.{vbCrLf}{vbCrLf}{AN4}{vbCrLf}{vbCrLf}Local Chat: {AN7}{statusLinePlain}"
                        }
            Dim graphics As System.Drawing.Graphics = testRichTextBox.CreateGraphics()
            Dim textSize As System.Drawing.SizeF = graphics.MeasureString(testRichTextBox.Text, standardFont, formWidth - 40)
            graphics.Dispose()
            testRichTextBox.Dispose()

            ' Calculate required height: logo + text + buttons + margins
            Dim logoSize As Integer = 120
            Dim buttonHeight As Integer = 30
            Dim buttonSpacing As Integer = 10
            Dim margins As Integer = 80 ' top/bottom margins and spacing

            Dim requiredHeight As Integer = logoSize + CInt(textSize.Height) + (buttonHeight * 3) + (buttonSpacing * 4) + margins

            ' Clamp to screen working area if needed
            Dim workArea = Screen.FromPoint(Cursor.Position).WorkingArea
            Dim maxHeight As Integer = CInt(workArea.Height * 0.85)
            Dim formHeight As Integer = Math.Min(requiredHeight, maxHeight)

            ' Create the form
            Dim aboutForm As New System.Windows.Forms.Form() With {
                        .FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog,
                        .StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen,
                        .ClientSize = New System.Drawing.Size(formWidth, formHeight),
                        .BackColor = owner.BackColor,
                        .Font = standardFont,
                        .MaximizeBox = False,
                        .MinimizeBox = False,
                        .ControlBox = False,
                        .ShowInTaskbar = False
                    }

            ' Add a logo
            Dim logo As New System.Windows.Forms.PictureBox() With {
                        .Image = SharedMethods.GetLogoBitmap(SharedMethods.LogoType.Large, True),
                        .SizeMode = System.Windows.Forms.PictureBoxSizeMode.Zoom,
                        .Size = New System.Drawing.Size(logoSize, logoSize),
                        .Location = New System.Drawing.Point((formWidth - logoSize) \ 2, 20)
                    }
            aboutForm.Controls.Add(logo)

            ' Add a RichTextBox for text
            Dim aboutTextBox As New System.Windows.Forms.RichTextBox() With {
                        .ReadOnly = True,
                        .BorderStyle = System.Windows.Forms.BorderStyle.None,
                        .BackColor = owner.BackColor,
                        .Font = standardFont,
                        .DetectUrls = True,
                        .ScrollBars = RichTextBoxScrollBars.None
                    }

            Dim topOffset As Integer = logo.Bottom + 10
            Dim bottomPadding As Integer = (buttonHeight * 3) + (buttonSpacing * 4) + 20
            Dim availableHeight As Integer = formHeight - topOffset - bottomPadding
            aboutTextBox.Size = New System.Drawing.Size(formWidth - 40, availableHeight)
            aboutTextBox.Location = New System.Drawing.Point(20, topOffset)
            aboutForm.Controls.Add(aboutTextBox)

            Dim statusLineMarkup As String = If(hasClickableMonitorLink, $"<P><P>Status: {monitorLink}", "")

            Dim aboutContent As String =
        $"{AN}<P>{context.RDV}{ExpireText}<P>{If(BrandedVersion = "", "", $"<P>{BrandedVersion}<P>")}<P>By David Rosenthal & Team<P><P>{CopyrightNotice}<P><P>All rights reserved.<P><P>{AN4}<P><P>Local Chat: {AN7}{statusLineMarkup}"

            ' Replace <P> with vbCrLf
            Dim plainText As New System.Text.StringBuilder()

            While aboutContent.Contains("<P>")
                Dim index = aboutContent.IndexOf("<P>")
                plainText.Append(aboutContent.Substring(0, index))
                plainText.Append(vbCrLf)
                aboutContent = aboutContent.Substring(index + 3)
            End While
            plainText.Append(aboutContent)

            ' Set the text and apply formatting
            aboutTextBox.Text = plainText.ToString()

            ' Center the text
            aboutTextBox.SelectAll()
            aboutTextBox.SelectionAlignment = HorizontalAlignment.Center
            aboutTextBox.DeselectAll()

            ' Hide the blinking cursor
            aboutTextBox.SelectionStart = aboutTextBox.Text.Length
            aboutTextBox.SelectionLength = 0
            aboutTextBox.ScrollToCaret() ' Ensures the caret is out of visible range

            ' Add a handler for link clicks
            AddHandler aboutTextBox.LinkClicked,
        Sub(sender, e)
            Try
                Process.Start(New ProcessStartInfo(e.LinkText) With {.UseShellExecute = True})
            Catch ex As System.Exception
                ShowCustomMessageBox("Error in ShowAboutWindow - unable to open the link.")
            End Try
        End Sub

            ' Measure button text widths to size buttons appropriately
            Dim licenseButtonText As String = "3rd Party Software Used"
            Dim resetButtonText As String = "Manage License"
            Dim licenseTextSize As Size = TextRenderer.MeasureText(licenseButtonText, standardFont)
            Dim resetTextSize As Size = TextRenderer.MeasureText(resetButtonText, standardFont)
            Dim buttonPadding As Integer = 20

            Dim licenseButtonWidth As Integer = licenseTextSize.Width + buttonPadding
            Dim resetButtonWidth As Integer = resetTextSize.Width + buttonPadding
            Dim stackedButtonWidth As Integer = Math.Max(licenseButtonWidth, resetButtonWidth)
            Dim buttonsLeft As Integer = (formWidth - stackedButtonWidth) \ 2

            ' Add a "License" button
            Dim licenseButton As New System.Windows.Forms.Button() With {
                        .Text = licenseButtonText,
                        .Size = New System.Drawing.Size(stackedButtonWidth, buttonHeight),
                        .Location = New System.Drawing.Point(buttonsLeft, aboutTextBox.Bottom + 10)
                    }
            AddHandler licenseButton.Click, Sub(sender, e) ShowRTFCustomMessageBox(ConvertMarkupToRTF(LicenseText), AN)
            aboutForm.Controls.Add(licenseButton)

            ' Add a "Reset License" button
            Dim resetLicenseButton As New System.Windows.Forms.Button() With {
                        .Text = resetButtonText,
                        .Size = New System.Drawing.Size(stackedButtonWidth, buttonHeight),
                        .Location = New System.Drawing.Point(buttonsLeft, licenseButton.Bottom + buttonSpacing),
                        .Enabled = Not LicenseFromConfig
                    }
            AddHandler resetLicenseButton.Click, Sub(sender, e)
                                                     Try

                                                         ' Close the current About window
                                                         aboutForm.Close()

                                                         ShowLicenseStatusDialog()

                                                         ' Re-show the About window with updated info
                                                         ShowAboutWindow(owner, context)
                                                     Catch ex As Exception
                                                         ShowCustomMessageBox($"Error resetting license: {ex.Message}", AN)
                                                     End Try
                                                 End Sub
            aboutForm.Controls.Add(resetLicenseButton)

            ' Add an OK button
            Dim okButton As New System.Windows.Forms.Button() With {
                        .Text = "OK",
                        .Size = New System.Drawing.Size(80, buttonHeight),
                        .Location = New System.Drawing.Point((formWidth - 80) \ 2, resetLicenseButton.Bottom + buttonSpacing)
                    }
            AddHandler okButton.Click, Sub(sender, e) aboutForm.Close()
            aboutForm.Controls.Add(okButton)

            ' Adjust form height to fit OK button if needed
            Dim finalHeight As Integer = okButton.Bottom + 20
            If finalHeight > formHeight Then
                aboutForm.ClientSize = New System.Drawing.Size(formWidth, Math.Min(finalHeight, maxHeight))
            End If

            ' Show the form.
            ' Inspect and same-thread filter the caller-supplied owner before using it as a
            ' modal owner. A foreign (cross-thread/cross-process) owner would be disabled by
            ' ShowDialog and never re-enabled, deadlocking that host. InspectDialogOwner logs
            ' the attempt; IfOwnerOnCurrentThread rejects a cross-thread owner so we fall back
            ' to an ownerless dialog instead of deadlocking.
            Dim effectiveOwner As System.Windows.Forms.IWin32Window = owner
            If effectiveOwner IsNot Nothing Then
                OfficeWindowWatchdog.InspectDialogOwner(effectiveOwner, "ShowAboutWindow", "ShowAboutWindow")
                effectiveOwner = IfOwnerOnCurrentThread(effectiveOwner)
            End If

            If effectiveOwner IsNot Nothing Then
                aboutForm.ShowDialog(effectiveOwner)
            Else
                aboutForm.ShowDialog()
            End If
        End Sub


    End Class

End Namespace
