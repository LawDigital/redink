' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: AssistantForm.vb
' Purpose: Ask Inky desktop functionality in the modular Windows client.
' Architecture: Windows native host with embedded Office Web-based interface.
' Notes: Red Ink License and Ask Inky third-party attributions are embedded in LICENSE.txt.
' =============================================================================
' Part of Red Ink (AskInky). Native title bar; the entire client area is local HTML/CSS.
Friend NotInheritable Class AssistantForm
    Inherits WebDialog
    Private ReadOnly context As AssistantContext
    Private selection As String = ""
    Private question As String = ""
    Private response As String = ""
    Private statusKey As String = "desktop.ready"
    Private sending As Boolean
    Private includeHistory As Boolean = True
    Private ReadOnly turns As New System.Collections.Generic.List(Of ConversationTurn)()
    Private displayedTurnIndex As Integer = -1
    Private NotInheritable Class ConversationTurn
        Public Property Question As String = ""
        Public Property Answer As String = ""
    End Class
    Private settingsOpen As Boolean
    ' P18 W367: capabilities of a newer Helper (Nothing = old or mini Helper, unchanged /llm/chat path).
    Private capabilities As HelperCapabilities
    Private conversationId As String = HelperModern.NewConversationId()
    Private threadId As String = ""
    Private pending As PendingRun                                                ' 2.1.40: accepted question without its answer
    Private personStop As System.Threading.CancellationTokenSource              ' while a question is on its way
    Private runKept As Boolean                                                   ' saved for the time after an installation
    ' 2.1.28 (P44-P001): field and selection the text came from; Nothing = not from a field (screen region, file).
    Private origin As SelectionResult
    Private placeLost As Boolean        ' 2.1.35: the text was kept over an update, origin was not
    Private exiting As Boolean
    Private manualResizeInProgress As Boolean
    Private suppressAutomaticGrowth As Boolean
    Private resizeStartClientHeight As Integer
    ' 2.1.41 (BUG-19216): the window follows the length of the answer in both directions.
    Private ownHeight As Integer             ' client height the person chose (0 = not known yet); never smaller by itself
    Private followedHeight As Integer        ' client height this rule left behind; another one now = the person changed it
    Private startLocation As System.Drawing.Point
    Private ownTop As Integer                ' place before the window had to move up for a long answer
    Private movedTop As Integer?             ' where it was moved to; another place now = the person moved it

    Protected Overrides Sub OnResizeBegin(e As System.EventArgs)
        manualResizeInProgress = True
        resizeStartClientHeight = Me.ClientSize.Height
        startLocation = Me.Location
        MyBase.OnResizeBegin(e)
    End Sub

    Protected Overrides Sub OnResizeEnd(e As System.EventArgs)
        MyBase.OnResizeEnd(e)
        If manualResizeInProgress AndAlso Me.ClientSize.Height < resizeStartClientHeight Then
            suppressAutomaticGrowth = True
        End If
        If Me.Location <> startLocation Then movedTop = Nothing
        manualResizeInProgress = False
        If Me.Visible AndAlso Me.WindowState = System.Windows.Forms.FormWindowState.Normal Then
            context.RememberAssistantPosition(Me.Location)
        End If
    End Sub

    ' Another scaling (monitor) is not a height the person chose.
    Protected Overrides Sub OnDpiChanged(e As System.Windows.Forms.DpiChangedEventArgs)
        Dim followed As Boolean = Me.ClientSize.Height = followedHeight
        Dim own As Boolean = Me.ClientSize.Height = ownHeight
        MyBase.OnDpiChanged(e)
        ownHeight = If(own, Me.ClientSize.Height, CInt(System.Math.Round(ownHeight * e.DeviceDpiNew / CDbl(e.DeviceDpiOld))))
        If followed Then followedHeight = Me.ClientSize.Height
        resizeStartClientHeight = Me.ClientSize.Height
    End Sub

    ' Pure rule (SelfTest): as high as the answer needs, at most the screen, at least what the person chose.
    Friend Shared Function HeightFor(needed As Integer, own As Integer, highest As Integer) As Integer
        Return System.Math.Max(own, System.Math.Min(needed, highest))
    End Function

    ' Pure rule (SelfTest): the place of the person, moved up only as far as the height needs it.
    Friend Shared Function TopFor(own As Integer, height As Integer, area As System.Drawing.Rectangle) As Integer
        Return System.Math.Min(own, System.Math.Max(area.Top + 6, area.Bottom - height - 12))
    End Function

    ' lower = also back to the own height (only after a question, not while the person looks through the answers).
    Friend Sub FollowContent(needed As Integer, lower As Boolean)
        If manualResizeInProgress OrElse suppressAutomaticGrowth OrElse Me.WindowState <> System.Windows.Forms.FormWindowState.Normal Then Return
        If Me.ClientSize.Height <> followedHeight Then ownHeight = Me.ClientSize.Height
        followedHeight = Me.ClientSize.Height
        Dim area As System.Drawing.Rectangle = System.Windows.Forms.Screen.FromControl(Me).WorkingArea
        Dim nonClient As Integer = Me.Height - Me.ClientSize.Height
        Dim target As Integer = HeightFor(needed, ownHeight, area.Height - nonClient - 24)
        If System.Math.Abs(target - Me.ClientSize.Height) <= 2 OrElse (target < Me.ClientSize.Height AndAlso Not lower) Then Return
        If Not movedTop.HasValue OrElse movedTop.Value <> Me.Top Then ownTop = Me.Top
        Me.ClientSize = New System.Drawing.Size(Me.ClientSize.Width, target)
        followedHeight = Me.ClientSize.Height
        Me.Top = TopFor(ownTop, Me.Height, area)
        movedTop = Me.Top
    End Sub

    Public Sub New(parent As AssistantContext)
        MyBase.New("assistant.html", "Ask Inky", New System.Drawing.Size(600, 710))
        context = parent
        Dim available As System.Drawing.Rectangle = System.Windows.Forms.Screen.FromPoint(System.Windows.Forms.Cursor.Position).WorkingArea
        Dim estimatedNonClientHeight As Integer = Me.Height - Me.ClientSize.Height
        Dim maximumClientHeight As Integer = System.Math.Max(390, available.Height - estimatedNonClientHeight - 24)
        Dim minimumClientHeight As Integer = System.Math.Min(550, maximumClientHeight)
        Me.MinimumSize = New System.Drawing.Size(470, minimumClientHeight + estimatedNonClientHeight)
        Me.ClientSize = New System.Drawing.Size(600, System.Math.Min(710, maximumClientHeight))
        WindowPlacement.RestoreAssistant(Me, parent.Settings())
        RestoreSession(parent.TakeKeptSession())
    End Sub

    ' W1040 round 5, U1: what this window holds, for the next start after an update.
    Friend Function CurrentSession() As SavedSession
        Dim session As New SavedSession With {.Selection = selection, .Question = question, .ConversationId = conversationId, .ThreadId = threadId,
                                              .IncludeHistory = includeHistory, .Displayed = displayedTurnIndex, .Pending = pending}
        For Each turn As ConversationTurn In turns
            session.Turns.Add(New SavedTurn With {.Question = turn.Question, .Answer = turn.Answer})
        Next
        Return session
    End Function

    ' Before the page is ready, so PageReady shows it. The field the text came from is not kept: "Ersetzen" is then not offered.
    Private Sub RestoreSession(session As SavedSession)
        If session Is Nothing Then Return
        selection = session.Selection
        placeLost = selection.Length > 0
        question = session.Question
        If session.ConversationId.Length > 0 Then conversationId = session.ConversationId
        threadId = session.ThreadId
        pending = session.Pending
        includeHistory = session.IncludeHistory
        For Each turn As SavedTurn In session.Turns
            turns.Add(New ConversationTurn With {.Question = turn.Question, .Answer = turn.Answer})
        Next
        displayedTurnIndex = System.Math.Max(-1, System.Math.Min(session.Displayed, turns.Count - 1))
        If displayedTurnIndex >= 0 Then response = turns(displayedTurnIndex).Answer
        If selection.Length > 0 Then statusKey = "desktop.captured"
    End Sub

    Protected Overrides ReadOnly Property Language As String
        Get
            Return context.Settings().UiLanguage
        End Get
    End Property

    Protected Overrides Async Sub PageReady()
        SendView(New With {.[type] = "init", .strings = UiStrings.GetBundle(Language), .language = Language,
                           .darkMode = context.Settings().DarkMode, .fontSize = context.Settings().FontSize,
                           .selectedText = selection, .question = question, .html = ResponseClipboard.Render(response),
                           .turnIndex = displayedTurnIndex, .turnCount = turns.Count, .turnQuestion = DisplayedQuestion(),
                           .includeHistory = includeHistory, .hasAnswer = response.Length > 0,
                           .busy = sending, .stoppable = personStop IsNot Nothing, .locked = settingsOpen, .status = UiStrings.GetText(statusKey, Language),
                           .shortcut = HotkeyService.Format(context.Settings().HotkeyModifiers, context.Settings().HotkeyKey)})
        Try
            Dim available As Boolean = Await HelperClient.SupportsOcrAsync(context.Settings(), Lifetime.Token)
            SendView(New With {.[type] = "ocrCapability", .available = available, .shortcut = HotkeyService.Format(context.Settings().OcrHotkeyModifiers, context.Settings().OcrHotkeyKey)})
        Catch ex As System.Exception
            ClientLog.Write("ocr.capability.probe.failed", ex)
            SendView(New With {.[type] = "ocrCapability", .available = False})
        End Try
        Await RefreshCapabilitiesAsync()
    End Sub

    ' P18 W367: ask the Helper what it supports. Old Helpers: no new controls, no new fields.
    Friend Async Function RefreshCapabilitiesAsync() As System.Threading.Tasks.Task
        Try
            capabilities = Await HelperModern.GetCapabilitiesAsync(context.Settings(), Lifetime.Token)
        Catch ex As System.Exception
            capabilities = Nothing
            ClientLog.Write("helper.capabilities.failed", ex)
        End Try
        PublishModes()
    End Function

    ' 2.0.3 (DARO UID 572): no "Standard" level any more; the start level is the one the Helper names
    ' (admin level of the model, otherwise the lowest), else the first level it offers.
    Private Shared Function StartLevel(model As HelperModelCapability) As String
        If model Is Nothing OrElse model.ThinkingLevels.Count = 0 Then Return ""
        If model.ThinkingLevels.Contains(model.ThinkingStart) Then Return model.ThinkingStart
        Return model.ThinkingLevels(0)
    End Function

    Private Sub PublishModes()
        Dim settings As ClientConfig = context.Settings()
        Dim model As HelperModelCapability = If(capabilities Is Nothing, Nothing, capabilities.ModelFor(settings.Model))
        Dim levels As String() = If(model Is Nothing, New String() {}, model.ThinkingLevels.ToArray())
        SendView(New With {.[type] = "modes", .modern = capabilities IsNot Nothing,
                           .agentAvailable = False,
                           .webAvailable = capabilities IsNot Nothing AndAlso (capabilities.WebSearchAvailable OrElse (model IsNot Nothing AndAlso model.WebGrounding)),
                           .thinkingLevels = levels, .agent = False, .web = settings.WebSearch,
                           .thinking = If(levels.Contains(settings.ThinkingLevel), settings.ThinkingLevel, StartLevel(model)),
                           .replaceMissing = If(settings.EnableReplace, ReplaceRule.MissingTextKey(origin, placeLost), ""),
                           .replaceEnabled = settings.EnableReplace AndAlso ReplaceRule.Offered(origin)})
    End Sub

    Friend Shared Function ReplaceTextKey(outcome As PasteOutcome) As String
        Select Case outcome
            Case PasteOutcome.Replaced : Return "desktop.replaced"
            Case PasteOutcome.Asked : Return "desktop.replaceAsked"
            Case PasteOutcome.Unconfirmed : Return "desktop.replaceUnconfirmed"
            Case PasteOutcome.Changed : Return "desktop.replaceChanged"
            Case PasteOutcome.Unproven : Return "desktop.replaceUnproven"
            Case PasteOutcome.Visited : Return "desktop.replaceVisited"
            Case PasteOutcome.Cells : Return "desktop.replaceCells"
            Case PasteOutcome.Blocked : Return "desktop.replaceBlocked"
            Case Else : Return "desktop.replaceFailed"
        End Select
    End Function

    Friend Async Sub ApplySettings()
        SendView(New With {.[type] = "preferences", .strings = UiStrings.GetBundle(Language), .language = Language,
                           .darkMode = context.Settings().DarkMode, .fontSize = context.Settings().FontSize,
                           .shortcut = HotkeyService.Format(context.Settings().HotkeyModifiers, context.Settings().HotkeyKey),
                           .status = UiStrings.GetText(statusKey, Language)})
        Try
            Dim available As Boolean = Await HelperClient.SupportsOcrAsync(context.Settings(), Lifetime.Token)
            SendView(New With {.[type] = "ocrCapability", .available = available, .shortcut = HotkeyService.Format(context.Settings().OcrHotkeyModifiers, context.Settings().OcrHotkeyKey)})
        Catch ex As System.Exception
            ClientLog.Write("ocr.capability.probe.failed", ex)
        End Try
        Await RefreshCapabilitiesAsync()
    End Sub

    ' W1040 round 6, N1: signed out or another account. An answer that is still on its way is dropped (see SendAsync).
    Friend Sub ForgetConversation()
        origin = Nothing
        placeLost = False
        selection = ""
        question = ""
        response = ""
        turns.Clear()
        displayedTurnIndex = -1
        includeHistory = True
        conversationId = HelperModern.NewConversationId()
        threadId = ""
        pending = Nothing
        selectedFilePath = ""
        statusKey = "desktop.ready"
        SendView(New With {.[type] = "newConversation", .selectedText = "", .includeHistory = True})
        SendView(New With {.[type] = "fileOffer", .name = ""})
        PublishModes()
    End Sub

    Friend Sub LoadSelection(value As String, Optional capture As SelectionResult = Nothing)
        If sending Then Return
        Dim incoming As String = If(value, "")
        ' P44-P001 sibling: text of a screen region or a file has no field. Before, the field of the capture before it stayed
        ' and "Ersetzen" wrote the new answer there.
        origin = capture
        placeLost = False
        ClientLog.Write("selection.replace " & If(ReplaceRule.Offered(origin), "offered", "missing why=" & ReplaceRule.NotOffered(origin)))
        If Not String.Equals(selection, incoming, System.StringComparison.Ordinal) Then
            selection = incoming
            suppressAutomaticGrowth = False
            turns.Clear()
            displayedTurnIndex = -1
            includeHistory = True
            response = ""
            question = ""
            conversationId = HelperModern.NewConversationId()
            threadId = ""
            pending = Nothing
            SendView(New With {.[type] = "newConversation", .selectedText = selection, .includeHistory = includeHistory})
        End If
        statusKey = If(selection.Length > 0, "desktop.captured", "desktop.noSelection")
        Dim statusText As String = UiStrings.GetText(statusKey, Language)
        ' P18 W367: say WHY nothing was taken over, and what helps.
        If selection.Length = 0 AndAlso capture IsNot Nothing AndAlso capture.Reason.Length > 0 AndAlso capture.Reason <> SelectionService.ReasonForeground Then
            statusText = UiStrings.GetText("desktop.selection." & capture.Reason, Language) & " " &
                UiStrings.GetText("desktop.selection.alternatives", Language).Replace("{ocr}", HotkeyService.Format(context.Settings().OcrHotkeyModifiers, context.Settings().OcrHotkeyKey))
        End If
        SendView(New With {.[type] = "selection", .selectedText = selection, .status = statusText})
        ' 2.0.4 (DARO UID 578): the selected text is the path of an existing local file -> offer to send that file.
        selectedFilePath = LocalFilePath(selection)
        SendView(New With {.[type] = "fileOffer", .name = If(selectedFilePath.Length > 0, System.IO.Path.GetFileName(selectedFilePath), "")})
        PublishModes()
    End Sub

    ' 2.1.34: this window was brought to the front, the source is behind it.
    Friend Sub SourceIsBehind()
        SourceWatch.Opened(origin, Me.Handle)
    End Sub

    Private selectedFilePath As String = ""

    Friend Shared Function LocalFilePath(text As String) As String
        Dim value As String = If(text, "").Trim().Trim(""""c)
        If value.Length < 4 OrElse value.Length > 1024 OrElse value.IndexOfAny({ControlChars.Cr, ControlChars.Lf}) >= 0 Then Return ""
        Try
            If Not System.IO.Path.IsPathFullyQualified(value) Then Return ""
            Return If(System.IO.File.Exists(value), System.IO.Path.GetFullPath(value), "")
        Catch
            Return ""
        End Try
    End Function

    Friend Sub SetSettingsOpen(value As Boolean)
        settingsOpen = value
        SendView(New With {.[type] = "locked", .locked = value})
    End Sub

    Friend Sub ShowStatus(text As String)
        SendView(New With {.[type] = "status", .status = text})
    End Sub

    Friend Sub FocusQuestion()
        SendView(New With {.[type] = "focus"})
    End Sub

    Protected Overrides Async Function HandleMessageAsync(message As System.Text.Json.JsonElement) As System.Threading.Tasks.Task
        Select Case HelperClient.TextValue(message, "action")
            Case "preferredHeight"
                Dim heightValue As System.Text.Json.JsonElement
                If message.TryGetProperty("height", heightValue) AndAlso heightValue.ValueKind = System.Text.Json.JsonValueKind.Number Then
                    Dim desiredHeight As Integer
                    If heightValue.TryGetInt32(desiredHeight) AndAlso desiredHeight > 0 Then FollowContent(desiredHeight, HelperClient.IsTrue(message, "lower"))
                End If
            Case "questionChanged"
                Dim value As String = HelperClient.TextValue(message, "question")
                If value.Length <= 200000 AndAlso Not sending Then question = value
            Case "settings"
                If Not sending Then context.ShowSettings()
            Case "historyChanged"
                If Not sending AndAlso Not settingsOpen Then
                    Dim checkedValue As System.Text.Json.JsonElement
                    If message.TryGetProperty("includeHistory", checkedValue) Then
                        If checkedValue.ValueKind = System.Text.Json.JsonValueKind.True Then includeHistory = True
                        If checkedValue.ValueKind = System.Text.Json.JsonValueKind.False Then includeHistory = False
                    End If
                End If
            Case "navigateAnswer"
                If Not sending AndAlso Not settingsOpen AndAlso turns.Count > 0 Then
                    Dim direction As String = HelperClient.TextValue(message, "direction")
                    If direction = "previous" Then
                        ShowTurn(System.Math.Max(0, displayedTurnIndex - 1))
                    ElseIf direction = "next" Then
                        ShowTurn(System.Math.Min(turns.Count - 1, displayedTurnIndex + 1))
                    End If
                End If
            Case "deleteAnswer"
                If Not sending AndAlso Not settingsOpen AndAlso displayedTurnIndex >= 0 AndAlso displayedTurnIndex < turns.Count Then
                    turns.RemoveAt(displayedTurnIndex)
                    ShowTurn(System.Math.Min(displayedTurnIndex, turns.Count - 1))
                End If
            Case "clearAnswers"
                If Not sending AndAlso Not settingsOpen Then
                    turns.Clear()
                    ShowTurn(-1)
                End If
            Case "send"
                Await SendAsync(HelperClient.TextValue(message, "question"))
            Case "stop"
                If personStop IsNot Nothing Then personStop.Cancel()
            Case "copySource"
                If sending OrElse settingsOpen OrElse System.String.IsNullOrEmpty(selection) Then Return
                Try
                    System.Windows.Forms.Clipboard.SetText(selection, System.Windows.Forms.TextDataFormat.UnicodeText)
                    statusKey = "desktop.copied"
                    SendView(New With {.[type] = "status", .status = UiStrings.GetText(statusKey, Language)})
                Catch ex As System.Exception
                    ClientLog.Write("clipboard.copy-source.failed", ex)
                    SendView(New With {.[type] = "error", .message = UiStrings.GetText("desktop.copyFailed", Language)})
                End Try
            Case "copy", "copySelection"
                If sending OrElse settingsOpen OrElse response.Length = 0 Then Return
                Try
                    Dim json As String = Await ReadCopyPayloadAsync(HelperClient.TextValue(message, "action") = "copySelection")
                    Using document As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(json)
                        Dim root As System.Text.Json.JsonElement = document.RootElement
                        Dim html As String = HelperClient.TextValue(root, "html")
                        Dim plain As String = HelperClient.TextValue(root, "text")
                        If html.Length = 0 OrElse html.Length > 16000000 OrElse plain.Length > 16000000 OrElse
                           (HelperClient.TextValue(message, "action") = "copySelection" AndAlso String.IsNullOrWhiteSpace(plain)) Then
                            Throw New System.IO.InvalidDataException("Invalid clipboard payload")
                        End If
                        ResponseClipboard.CopyRendered(html, plain)
                    End Using
                    statusKey = "desktop.copied"
                    SendView(New With {.[type] = "status", .status = UiStrings.GetText(statusKey, Language)})
                Catch ex As System.Exception
                    ClientLog.Write("clipboard.copy.failed", ex)
                    SendView(New With {.[type] = "error", .message = UiStrings.GetText("desktop.copyFailed", Language)})
                End Try
            Case "modeChanged"
                If Not sending AndAlso Not settingsOpen AndAlso capabilities IsNot Nothing Then
                    Dim updated As ClientConfig = ConfigStore.Clone(context.Settings())
                    Dim flag As System.Text.Json.JsonElement
                    If message.TryGetProperty("agent", flag) AndAlso (flag.ValueKind = System.Text.Json.JsonValueKind.True OrElse flag.ValueKind = System.Text.Json.JsonValueKind.False) Then updated.AgentMode = False
                    If message.TryGetProperty("web", flag) AndAlso (flag.ValueKind = System.Text.Json.JsonValueKind.True OrElse flag.ValueKind = System.Text.Json.JsonValueKind.False) Then updated.WebSearch = flag.ValueKind = System.Text.Json.JsonValueKind.True
                    Dim level As String = HelperClient.TextValue(message, "thinking")
                    Dim chosenModel As HelperModelCapability = capabilities.ModelFor(updated.Model)
                    ' The start level is not stored, so the Helper keeps deciding it (no thinking_level sent).
                    If level.Length <= 24 Then updated.ThinkingLevel = If(level = "default" OrElse level = StartLevel(chosenModel), "", level)
                    context.SaveOptions(updated)
                    PublishModes()
                End If
            Case "replace"
                If sending OrElse settingsOpen OrElse response.Length = 0 OrElse Not context.Settings().EnableReplace Then Return
                Dim plainAnswer As String = ""
                Try
                    Using document As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(Await ReadCopyPayloadAsync(False))
                        plainAnswer = HelperClient.TextValue(document.RootElement, "text")
                    End Using
                Catch ex As System.Exception
                    ClientLog.Write("replace.payload.failed", ex)
                End Try
                Dim outcome As PasteOutcome = PasteOutcome.Failed
                If plainAnswer.Trim().Length > 0 Then outcome = Await SelectionService.PasteBackAsync(origin, plainAnswer)
                If outcome <> PasteOutcome.Replaced Then
                    SendView(New With {.[type] = "error", .message = UiStrings.GetText(ReplaceTextKey(outcome), Language)})
                    ' The message is in this window; the other one may be in front now. A question of the other program stays in front.
                    If outcome <> PasteOutcome.Asked Then WindowFront.Bring(Me, True)
                    Return
                End If
                statusKey = "desktop.replaced"
                SendView(New With {.[type] = "status", .status = UiStrings.GetText(statusKey, Language)})
            Case "dropFile", "sendFile"
                If sending OrElse settingsOpen Then Return
                Dim name As String = If(HelperClient.TextValue(message, "action") = "sendFile", selectedFilePath, DroppedFilePath)
                Dim fileBytes As Byte() = Nothing
                Try
                    If name.Length > 0 AndAlso System.IO.File.Exists(name) AndAlso New System.IO.FileInfo(name).Length <= 25000000 Then fileBytes = System.IO.File.ReadAllBytes(name)
                Catch ex As System.Exception
                    ClientLog.Write("file.drop.read.failed", ex)
                End Try
                If fileBytes Is Nothing OrElse fileBytes.Length = 0 Then
                    SendView(New With {.[type] = "error", .message = UiStrings.GetText("desktop.fileTooLarge", Language)})
                    Return
                End If
                Dim askedBy As Integer = context.AccountNumber
                sending = True
                context.SetBusy(True)
                SendView(New With {.[type] = "busy", .busy = True, .status = UiStrings.GetText("desktop.fileReading", Language)})
                Try
                    Dim fileText As String = Await HelperModern.FileTextAsync(ConfigStore.Clone(context.Settings()), name, fileBytes, Lifetime.Token)
                    If askedBy <> context.AccountNumber Then Return      ' O1: the finally part below still ends the busy state
                    sending = False
                    LoadSelection(fileText)
                    SendView(New With {.[type] = "status", .status = UiStrings.GetText("desktop.fileRead", Language).Replace("{name}", System.IO.Path.GetFileName(name))})
                Catch ex As System.Exception
                    ClientLog.Write("file.drop.failed", ex)
                    SendView(New With {.[type] = "error", .message = HelperClient.Describe(ex, Language)})
                Finally
                    sending = False
                    context.SetBusy(False)
                    SendView(New With {.[type] = "busy", .busy = False})
                End Try
            Case "renderWarning"
                Dim imageCount As System.Text.Json.JsonElement
                Dim removedCount As System.Text.Json.JsonElement
                If message.TryGetProperty("images", imageCount) AndAlso imageCount.ValueKind = System.Text.Json.JsonValueKind.Number AndAlso imageCount.GetInt32() > 0 Then ClientLog.Write("render.external-image-replaced-with-alt")
                If message.TryGetProperty("removed", removedCount) AndAlso removedCount.ValueKind = System.Text.Json.JsonValueKind.Number AndAlso removedCount.GetInt32() > 0 Then ClientLog.Write("render.active-content-removed")
        End Select
    End Function

    Private Function DisplayedQuestion() As String
        If displayedTurnIndex < 0 OrElse displayedTurnIndex >= turns.Count Then Return ""
        Return turns(displayedTurnIndex).Question
    End Function

    Private Sub ShowTurn(index As Integer)
        displayedTurnIndex = index
        response = If(index >= 0 AndAlso index < turns.Count, turns(index).Answer, "")
        SendView(New With {.[type] = "answer", .html = ResponseClipboard.Render(response),
                           .question = question, .turnIndex = displayedTurnIndex, .turnCount = turns.Count,
                           .turnQuestion = DisplayedQuestion(), .includeHistory = includeHistory,
                           .status = UiStrings.GetText(statusKey, Language)})
    End Sub

    Private Function BuildQuestionWithHistory(currentQuestion As String) As String
        If Not includeHistory OrElse turns.Count = 0 Then Return currentQuestion
        Dim transcript As New System.Text.StringBuilder()
        transcript.AppendLine("Previous questions and AI responses for this selected text (chronological):")
        Dim index As Integer = 0
        For Each turn As ConversationTurn In turns
            index += 1
            transcript.AppendLine("Question " & index.ToString(System.Globalization.CultureInfo.InvariantCulture) & ":")
            transcript.AppendLine(turn.Question)
            transcript.AppendLine("Response " & index.ToString(System.Globalization.CultureInfo.InvariantCulture) & ":")
            transcript.AppendLine(turn.Answer)
        Next
        transcript.AppendLine("Current follow-up question:")
        transcript.Append(currentQuestion)
        If transcript.Length > 180000 Then Throw New HelperFailure("desktop.historyTooLong")
        Return transcript.ToString()
    End Function

    Private Async Function SendAsync(value As String) As System.Threading.Tasks.Task
        If sending OrElse settingsOpen Then
            SendView(New With {.[type] = "busy", .busy = sending, .stoppable = personStop IsNot Nothing, .status = UiStrings.GetText(statusKey, Language)})
            Return
        End If
        If String.IsNullOrWhiteSpace(value) OrElse value.Length > 200000 Then
            SendView(New With {.[type] = "error", .message = UiStrings.GetText("desktop.invalidQuestion", Language)})
            Return
        End If
        question = value
        Dim askedBy As Integer = context.AccountNumber
        sending = True
        context.SetBusy(True)
        statusKey = "desktop.sending"
        Dim stopper As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(Lifetime.Token)
        personStop = stopper
        Dim fetching As Boolean = False
        SendView(New With {.[type] = "busy", .busy = True, .stoppable = True, .status = UiStrings.GetText(statusKey, Language)})
        Try
            Dim answer As String
            Dim settings As ClientConfig = ConfigStore.Clone(context.Settings())
            Dim followUp As Boolean = includeHistory AndAlso turns.Count > 0
            Dim sentText As String = If(followUp, "", selection)
            Dim choice As String = PendingRun.ChoiceOf(settings, If(followUp, conversationId, ""))
            Dim options As New AskOptions With {.Agent = False, .ThinkingLevel = settings.ThinkingLevel, .Web = settings.WebSearch,
                .StopRun = Function() If(runKept, RunStop.Keep, If(exiting, RunStop.CancelAndWait, RunStop.Cancel))}
            Dim progress As System.Action(Of Integer, Boolean) =
                Sub(seconds As Integer, interrupted As Boolean) BeginInvoke(
                    Sub() SendView(New With {.[type] = "status", .status = If(interrupted, UiStrings.GetText("desktop.interrupted", Language),
                        UiStrings.GetText("desktop.sending", Language) & " · " & seconds.ToString(System.Globalization.CultureInfo.InvariantCulture) & " s")}))
            Dim outcome As AskOutcome = Nothing
            Dim kept As PendingRun = pending
            If kept IsNot Nothing AndAlso Not kept.Fits(question, sentText, choice) Then
                kept = Nothing
                pending = Nothing
            End If
            If kept IsNot Nothing Then
                ' BUG-19211: the same question was accepted before and its answer did not arrive: fetch it, do not ask (and pay) twice.
                options.ConversationId = kept.ConversationId
                fetching = True
                outcome = Await HelperModern.WaitForRunAsync(settings, kept.RunId, options, progress, stopper.Token)
                fetching = False
                If askedBy <> context.AccountNumber Then Return
                If outcome IsNot Nothing AndAlso outcome.Status = "CANCELLED" Then outcome = Nothing      ' there is no answer to fetch
                If outcome Is Nothing Then
                    pending = Nothing
                Else
                    conversationId = kept.ConversationId
                    outcome.ThreadId = kept.ThreadId
                End If
            End If
            If outcome Is Nothing AndAlso capabilities IsNot Nothing Then
                ' Newer Helper: the server thread keeps the history; a cleared history starts a new conversation.
                If Not followUp Then
                    conversationId = HelperModern.NewConversationId()
                    threadId = ""
                End If
                options.ConversationId = conversationId
                options.ThreadId = threadId
                options.Started = Sub(run As String, thread As String)
                                      If askedBy <> context.AccountNumber Then Return
                                      pending = New PendingRun With {.RunId = run, .ThreadId = thread, .ConversationId = options.ConversationId,
                                                                     .Question = question, .Text = sentText, .Choice = choice}
                                  End Sub
                outcome = Await HelperModern.AskAsync(settings, capabilities, question, sentText, options, progress, stopper.Token)
            End If
            If outcome IsNot Nothing Then
                If askedBy = context.AccountNumber Then
                    If outcome.ThreadId.Length > 0 Then threadId = outcome.ThreadId
                    pending = Nothing
                End If
                answer = outcome.Text
            Else
                Dim effectiveQuestion As String = BuildQuestionWithHistory(question)
                answer = Await HelperClient.AskAsync(settings, effectiveQuestion, selection, stopper.Token)
            End If
            If askedBy <> context.AccountNumber Then Return
            turns.Add(New ConversationTurn With {.Question = question, .Answer = answer})
            question = ""
            statusKey = "desktop.done"
            ShowTurn(turns.Count - 1)
        Catch ex As System.OperationCanceledException When stopper.IsCancellationRequested
            If Not exiting AndAlso askedBy = context.AccountNumber Then
                If Not runKept Then pending = Nothing
                statusKey = "desktop.cancelled"
                SendView(New With {.[type] = "status", .status = UiStrings.GetText(statusKey, Language)})
            End If
        Catch ex As System.Exception
            If Not exiting Then
                ClientLog.Write("helper.ask.failed", ex)
                Dim known As HelperFailure = TryCast(ex, HelperFailure)
                If known IsNot Nothing AndAlso known.ResourceKey = "desktop.runGone" AndAlso askedBy = context.AccountNumber Then pending = Nothing
                statusKey = "desktop.failed"
                Dim told As String = HelperClient.Describe(ex, Language)
                ' 2.1.41: the server refuses the answer of the earlier question itself (not the sign-in, not a passing fault).
                If fetching AndAlso HelperClient.RefusesKept(known) Then told &= " " & UiStrings.GetText("desktop.keptRefused", Language)
                SendView(New With {.[type] = "error", .message = told})
            End If
        Finally
            sending = False
            personStop = Nothing
            stopper.Dispose()
            context.SetBusy(False)
            SendView(New With {.[type] = "busy", .busy = False})
            If Not exiting Then FocusQuestion()      ' 2.1.28: the next question can be typed at once (page focus only)
        End Try
    End Function

    Friend Sub Shutdown()
        exiting = True
        Lifetime.Cancel()
        Close()
        Dispose()
    End Sub

    ' 2.1.29: the X, Alt+F4 and the taskbar send SC_CLOSE first. Windows Forms keeps its reason "UserClosing" after a refused closing,
    ' so a later request of an installer (WM_CLOSE alone) looked like the X: hidden, nothing saved.
    Private closedByPerson As Boolean

    Friend Shared Function IsPersonClosing(message As Integer, parameter As Long) As Boolean
        Return message = &H112 AndAlso (parameter And &HFFF0L) = &HF060L
    End Function

    Protected Overrides Sub WndProc(ByRef m As System.Windows.Forms.Message)
        If Not IsPersonClosing(m.Msg, m.WParam.ToInt64()) Then
            MyBase.WndProc(m)
            Return
        End If
        closedByPerson = True
        Try
            MyBase.WndProc(m)
        Finally
            closedByPerson = False
        End Try
    End Sub

    Protected Overrides Sub OnFormClosing(e As System.Windows.Forms.FormClosingEventArgs)
        If Not exiting AndAlso closedByPerson Then
            e.Cancel = True
            context.RememberAssistantPosition(New System.Drawing.Point(Me.Left, If(movedTop.HasValue AndAlso movedTop.Value = Me.Top, ownTop, Me.Top)))
            Hide() ' Keep question and answer; closing the panel does not quit the tray application.
        End If
        ' An installation started by hand or by software distribution asks this window to close and then ends the program.
        If Not exiting AndAlso Not closedByPerson AndAlso (e.CloseReason = System.Windows.Forms.CloseReason.TaskManagerClosing OrElse e.CloseReason = System.Windows.Forms.CloseReason.UserClosing) Then
            Try
                Dim session As SavedSession = CurrentSession()
                context.KeepSession(session)          ' check round 8, E4: Ask Inky may go on; the next question window shows it
                SavedSession.Save(session, SavedSession.DefaultPath)
                runKept = session.Pending IsNot Nothing      ' the run goes on, the next start fetches its answer
            Catch ex As System.Exception
                ClientLog.Write("session.save.failed", ex)
            End Try
        End If
        MyBase.OnFormClosing(e)
    End Sub
End Class
