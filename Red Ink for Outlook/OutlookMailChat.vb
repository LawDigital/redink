' Part of "Red Ink for Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: OutlookMailChat.vb
' Purpose: Offer Inky Chat beside or in place of Inky Auto in inspectors and explorers.
' Architecture: Reuse the Word chat renderer and Outlook's orchestrator. All COM work
' stays on the Office thread. Keep permissions, transcript and draft local to the current item.
' Use shared saved-file readers and typed diagnostics for context files.
' =============================================================================
Option Strict On
Option Explicit On
Option Infer On

Namespace My
    Partial Friend NotInheritable Class MySettings
        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("False")>
        Public Property MailPanesSideBySide As System.Boolean
            Get
                Return DirectCast(Me(NameOf(MailPanesSideBySide)), System.Boolean)
            End Get
            Set(value As System.Boolean)
                Me(NameOf(MailPanesSideBySide)) = value
            End Set
        End Property
        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("True")>
        Public Property MailChatAllowEdits As System.Boolean
            Get
                Return DirectCast(Me(NameOf(MailChatAllowEdits)), System.Boolean)
            End Get
            Set(value As System.Boolean)
                Me(NameOf(MailChatAllowEdits)) = value
            End Set
        End Property

        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("False")>
        Public Property MailChatTrackChanges As System.Boolean
            Get
                Return DirectCast(Me(NameOf(MailChatTrackChanges)), System.Boolean)
            End Get
            Set(value As System.Boolean)
                Me(NameOf(MailChatTrackChanges)) = value
            End Set
        End Property

        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("True")>
        Public Property MailChatMemory As System.Boolean
            Get
                Return DirectCast(Me(NameOf(MailChatMemory)), System.Boolean)
            End Get
            Set(value As System.Boolean)
                Me(NameOf(MailChatMemory)) = value
            End Set
        End Property

        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("False")>
        Public Property MailChatKeepContext As System.Boolean
            Get
                Return DirectCast(Me(NameOf(MailChatKeepContext)), System.Boolean)
            End Get
            Set(value As System.Boolean)
                Me(NameOf(MailChatKeepContext)) = value
            End Set
        End Property

        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("False")>
        Public Property MailChatShowLog As System.Boolean
            Get
                Return DirectCast(Me(NameOf(MailChatShowLog)), System.Boolean)
            End Get
            Set(value As System.Boolean)
                Me(NameOf(MailChatShowLog)) = value
            End Set
        End Property

        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("False")>
        Public Property MailChatTools As System.Boolean
            Get
                Return DirectCast(Me(NameOf(MailChatTools)), System.Boolean)
            End Get
            Set(value As System.Boolean)
                Me(NameOf(MailChatTools)) = value
            End Set
        End Property

        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("False")>
        Public Property MailChatAdvanced As System.Boolean
            Get
                Return DirectCast(Me(NameOf(MailChatAdvanced)), System.Boolean)
            End Get
            Set(value As System.Boolean)
                Me(NameOf(MailChatAdvanced)) = value
            End Set
        End Property

        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("")>
        Public Property MailChatToolSelection As System.String
            Get
                Return DirectCast(Me(NameOf(MailChatToolSelection)), System.String)
            End Get
            Set(value As System.String)
                Me(NameOf(MailChatToolSelection)) = value
            End Set
        End Property
    End Class
End Namespace

Partial Friend NotInheritable Class WordAutoPane
    Private ReadOnly _mailLayout As System.Windows.Forms.CheckBox = ThisAddIn.NewMailLayoutOption()

    Private Sub ChangeMailLayout(sender As System.Object, e As System.EventArgs)
        Globals.ThisAddIn.SetMailLayout(_mailLayout, MailOwner, False)
        If Not _mailLayout.Checked Then _reviewColumn?.UseCurrentWidth()
    End Sub

    Friend Sub SyncMailLayout()
        _mailLayout.Checked = My.Settings.MailPanesSideBySide
    End Sub

    Private _returnToDisabledReview As System.Boolean

    Private Sub FloatingReviewSize(area As System.Drawing.Rectangle, ByRef widthWanted As System.Int32, ByRef heightWanted As System.Int32)
        Dim preferred = ThisAddIn.MailFloatingSize(area, Me.DeviceDpi)
        widthWanted = preferred.Width
        heightWanted = preferred.Height
    End Sub

    Private Sub SizeOfficeReview()
        ThisAddIn.SizeFloatingMailPane(Me, _pane)
    End Sub

    Friend Sub YieldToMailChat(chat As Microsoft.Office.Tools.CustomTaskPane)
        If Not _closing AndAlso _pane IsNot Nothing AndAlso ReviewHostVisible() Then
            KeepReviewDuringChat(chat)
            _returnToDisabledReview = Not _on.Checked
            HideReview()
        End If
    End Sub
End Class

Partial Public Class ThisAddIn
    Private ReadOnly _mailChats As New System.Collections.Generic.List(Of OutlookMailChat)()

    ' Query only the controls bound to this draft. Reading Explorer.Selection
    ' or asking Outlook for its editor here would defeat the input guard.
    Friend Function MailChatHasInput(review As WordAutoPane) As System.Boolean
        For Each panel As OutlookMailChat In _mailChats
            If panel.Review Is review AndAlso panel.WindowOwner Is review.MailOwner AndAlso
                panel.Source Is review.MailDraft AndAlso panel.OwnsMailInput() Then Return True
        Next
        Return False
    End Function

    Friend Shared Function NewMailLayoutOption() As System.Windows.Forms.CheckBox
        Return New System.Windows.Forms.CheckBox With {.Text = "Chat and Inky Auto side by side",
            .AutoSize = True, .Checked = My.Settings.MailPanesSideBySide}
    End Function

    Friend Sub SetMailLayout(box As System.Windows.Forms.CheckBox, owner As System.Object, fromChat As System.Boolean)
        Dim previous = My.Settings.MailPanesSideBySide
        Try
            My.Settings.MailPanesSideBySide = box.Checked
            My.Settings.Save()
        Catch ex As System.Exception
            box.Checked = previous
            My.Settings.MailPanesSideBySide = previous
            System.Diagnostics.Trace.WriteLine("MailChat.Layout " & ex.GetType().Name)
            Using scope = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(box)
                Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Outlook could not save the panel layout.", "Inky Chat")
            End Using
            Return
        End Try
        For Each c In _mailChats.ToArray()
            c.SyncLayout()
        Next
        For Each review In _mailReviews.ToArray()
            review.SyncMailLayout()
            If review.MailOwner IsNot owner Then Continue For
            If box.Checked Then
                If fromChat Then
                    ShowMailReview(owner)
                Else
                    ShowMailChat(owner)
                End If
            ElseIf fromChat Then
                For Each chat In _mailChats
                    If chat.Review Is review AndAlso chat.Showing Then review.YieldToMailChat(chat.ActiveChatPane)
                Next
            Else
                SelectMailAuto(owner)
            End If
        Next
    End Sub

    Private Function ExclusiveChatVisible(owner As System.Object) As System.Boolean
        Return Not My.Settings.MailPanesSideBySide AndAlso _mailChats.Exists(Function(c) c.WindowOwner Is owner AndAlso c.Showing)
    End Function

    Private Sub SelectMailAuto(owner As System.Object)
        For Each c In _mailChats.ToArray()
            If c.WindowOwner Is owner AndAlso (c.Review Is Nothing OrElse Not My.Settings.MailPanesSideBySide) Then c.HidePanel()
        Next
    End Sub

    Friend Sub ShowMailChat(owner As System.Object, Optional readWindow As System.Boolean = False)
        If Not StartupCommandsAvailable OrElse AutoDocumentBusy() Then Return
        Try
            If Not INIloaded Then InitializeConfig(False, False)
            If Not INIloaded OrElse GPTSetupError OrElse INIValuesMissing() Then Return
            Dim activeWindow = Application.ActiveWindow()
            If Not TypeOf owner Is Microsoft.Office.Interop.Outlook.Inspector AndAlso
               Not TypeOf owner Is Microsoft.Office.Interop.Outlook.Explorer Then owner = activeWindow
            If owner Is Nothing OrElse activeWindow IsNot owner Then Throw New System.InvalidOperationException("Inactive mail window.")
            If readWindow OrElse (TypeOf owner Is Microsoft.Office.Interop.Outlook.Explorer AndAlso
                    DirectCast(owner, Microsoft.Office.Interop.Outlook.Explorer).ActiveInlineResponse Is Nothing) Then
                If readWindow AndAlso Not TypeOf owner Is Microsoft.Office.Interop.Outlook.Inspector Then Throw New System.InvalidOperationException()
                ' Explorer selections and read inspectors never supply a write target.
                OpenMailConversation(owner, Nothing, Nothing)
                Return
            End If
            Dim item As Microsoft.Office.Interop.Outlook.MailItem = Nothing
            Dim editor = DraftEditor(owner, item)
            If item IsNot Nothing AndAlso Not item.Sent AndAlso Not item.Submitted Then
                If editor Is Nothing Then
                    WaitForMailEditor(owner, item)
                    Return
                End If
                ShowMailReview(owner, openChat:=True)
            Else
                OpenMailConversation(owner, Nothing, Nothing)
            End If
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("MailChat.Open " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Return to the Outlook window and reopen Inky Chat.", "Inky Chat")
        End Try
    End Sub

    ' The compose ribbon can become usable before WordEditor is ready. Never
    ' resolve an outstanding click against another inspector or inline response.
    Private Sub WaitForMailEditor(owner As System.Object, pinned As Microsoft.Office.Interop.Outlook.MailItem)
        Dim stamp As System.UInt32
        Dim origin = WordAutoPane.MailFocus(stamp)
        Dim clock As New System.Windows.Forms.Timer With {.Interval = 250}
        Dim attempts As System.Int32 = 0
        AddHandler clock.Tick,
            Sub()
                clock.Stop()
                Try
                    If Not WordAutoPane.ContinueOpeningMail(origin, stamp) Then Return
                    If AutoDocumentBusy() OrElse Application.ActiveWindow() IsNot owner Then Return
                    Dim current As Microsoft.Office.Interop.Outlook.MailItem = Nothing
                    Dim editor = DraftEditor(owner, current)
                    If current IsNot pinned OrElse pinned.Sent OrElse pinned.Submitted Then Return
                    If editor IsNot Nothing Then
                        If Not WordAutoPane.ContinueOpeningMail(origin, stamp) Then Return
                        ShowMailReview(owner, openChat:=True)
                        Return
                    End If
                    attempts += 1
                    If attempts < 20 Then
                        clock.Start()
                        Return
                    End If
                    If Not WordAutoPane.ContinueOpeningMail(origin, stamp) Then Return
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("The mail editor is still loading. Click in the draft and reopen Inky Chat.", "Inky Chat")
                Catch ex As System.Exception
                    System.Diagnostics.Trace.WriteLine("MailChat.WaitForEditor " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
                Finally
                    If Not clock.Enabled Then clock.Dispose()
                End Try
            End Sub
        clock.Start()
    End Sub

    Friend Sub DiscussMailFinding(review As WordAutoPane, finding As Global.SharedLibrary.SharedLibrary.InkyAutoDiscussion)
        If review Is Nothing OrElse finding Is Nothing OrElse Not _mailReviews.Contains(review) OrElse
            Application.ActiveWindow() IsNot review.MailOwner Then Throw New System.InvalidOperationException()
        OpenMailConversation(review.MailOwner, review.MailDraft, review, finding)
    End Sub

    Private Sub OpenMailConversation(owner As System.Object, item As Microsoft.Office.Interop.Outlook.MailItem, review As WordAutoPane,
                                     Optional finding As Global.SharedLibrary.SharedLibrary.InkyAutoDiscussion = Nothing)
        Dim panel As OutlookMailChat = Nothing
        For Each c In _mailChats.ToArray()
            If c.WindowOwner IsNot owner Then Continue For
            If c.Source Is item AndAlso c.Review Is review AndAlso Not c.IsDisposed Then
                panel = c
            Else
                RemoveMailChat(c)
            End If
        Next
        If panel Is Nothing Then
            panel = New OutlookMailChat(owner, item, review)
            _mailChats.Add(panel)
        End If
        Try
            panel.OpenPanel()
            If review IsNot Nothing AndAlso Not My.Settings.MailPanesSideBySide Then review.YieldToMailChat(panel.ActiveChatPane)
            If finding IsNot Nothing Then panel.Discuss(finding)
        Catch
            RemoveMailChat(panel)
            Throw
        End Try
    End Sub

    Friend Sub RemoveMailChat(panel As OutlookMailChat, Optional shutdown As System.Boolean = False)
        If _mailChats.Remove(panel) Then panel.EndChat(shutdown)
    End Sub

    Private Sub CloseChatForReview(review As WordAutoPane)
        For Each c In _mailChats.ToArray()
            If c.Review Is review Then RemoveMailChat(c)
        Next
    End Sub

    Private Sub CloseMailConversations()
        For Each c In _mailChats.ToArray()
            RemoveMailChat(c, True)
        Next
    End Sub

    Friend Shared Function MailFloatingSize(area As System.Drawing.Rectangle, dpi As System.Int32) As System.Drawing.Size
        Dim scale = If(dpi > 0, dpi / 96.0R, 1.0R)
        Return New System.Drawing.Size(System.Math.Min(CInt(660 * scale), area.Width * 9 \ 10),
            System.Math.Min(CInt(880 * scale), area.Height * 9 \ 10))
    End Function

    Friend Shared Sub SizeFloatingMailPane(host As System.Windows.Forms.Control, pane As Microsoft.Office.Tools.CustomTaskPane)
        If host.IsDisposed OrElse pane Is Nothing OrElse Not host.IsHandleCreated Then Return
        Try
            ' Office resets the floating dimensions after DockPositionChanged returns.
            host.BeginInvoke(New System.Action(
                Sub()
                    Try
                        If host.IsDisposed OrElse Not host.IsHandleCreated OrElse Not pane.Visible OrElse
                            pane.DockPosition <> Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionFloating Then Return
                        Dim area = System.Windows.Forms.Screen.FromControl(host).WorkingArea
                        Dim preferred = MailFloatingSize(area, host.DeviceDpi)
                        pane.Width = System.Math.Min(area.Width * 9 \ 10, System.Math.Max(pane.Width, preferred.Width))
                        pane.Height = System.Math.Min(area.Height * 9 \ 10, System.Math.Max(pane.Height, preferred.Height))
                    Catch ex As System.Exception
                        System.Diagnostics.Trace.WriteLine("MailChat.Float " & ex.GetType().Name)
                    End Try
                End Sub))
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("MailChat.Dock " & ex.GetType().Name)
        End Try
    End Sub

    Friend Function MailAgentCaption() As System.String
        Dim caption As System.String = Nothing
        Dim agent = FindAgentDefaultModel(caption)
        If agent Is Nothing OrElse agent.Tool OrElse Not Global.SharedLibrary.SharedLibrary.SharedMethods.ModelSupportsTooling(agent) Then Return ""
        Return If(caption, "")
    End Function

    Friend Function MailModels() As System.Collections.Generic.List(Of System.String)
        Dim names As New System.Collections.Generic.List(Of System.String)()
        If Not System.String.IsNullOrWhiteSpace(INI_Model) Then names.Add(INI_Model)
        If INI_SecondAPI AndAlso Not System.String.IsNullOrWhiteSpace(INI_Model_2) AndAlso Not names.Contains(INI_Model_2) Then names.Add(INI_Model_2)
        If Not System.String.IsNullOrWhiteSpace(INI_AlternateModelPath) Then
            For Each m In Global.SharedLibrary.SharedLibrary.SharedMethods.LoadAlternativeModels(INI_AlternateModelPath, _context)
                If m Is Nothing OrElse m.Tool OrElse m.ToolOnly Then Continue For
                Dim caption = If(System.String.IsNullOrWhiteSpace(m.ModelDescription), m.Model, m.ModelDescription)
                If Not System.String.IsNullOrWhiteSpace(caption) AndAlso Not names.Contains(caption) Then names.Add(caption)
            Next
        End If
        If names.Count = 0 Then names.Add("Default model")
        Return names
    End Function

    ' A chat request includes preparation and any pending review or write.
    ' The short lock protects only admission. It never spans COM, UI or await.
    Private ReadOnly _chatAdmission As New System.Object()
    Private _openMailTurn As System.Object
    Private _preparingBrowserTurns As System.Int32
    Private Const MailBusyNotice As System.String = "A mail chat is still working. Your input is saved in the editor. Please send it again when the other request is finished."

    Private Function MailTurnOpen() As System.Boolean
        SyncLock _chatAdmission
            Return _openMailTurn IsNot Nothing
        End SyncLock
    End Function

    Private Function TryEnterBrowserTurn() As System.Boolean
        SyncLock _chatAdmission
            If _openMailTurn IsNot Nothing Then Return False
            _preparingBrowserTurns += 1
            Return True
        End SyncLock
    End Function

    Private Sub ExitBrowserTurn()
        SyncLock _chatAdmission
            _preparingBrowserTurns -= 1
        End SyncLock
    End Sub

    Friend Function TryEnterMailTurn(ByRef notice As System.String) As System.Object
        SyncLock _chatAdmission
            If _openMailTurn IsNot Nothing Then
                notice = MailBusyNotice
            ElseIf _preparingBrowserTurns > 0 OrElse System.Threading.Volatile.Read(activeJobs) > 0 Then
                ' The original Local Chat increments activeJobs before returning
                ' a job ID and decrements it in the background job's Finally.
                notice = "Local Chat is still working. Your input is saved in the editor. Please send it again when the other request is finished."
            ElseIf MailAgentsBusy() Then
                notice = "Another agent is running. Your input is saved in the editor. Please retry when it has finished."
            Else
                _openMailTurn = New System.Object()
                Return _openMailTurn
            End If
            Return Nothing
        End SyncLock
    End Function

    Friend Sub ExitMailTurn(owner As System.Object)
        SyncLock _chatAdmission
            If owner IsNot Nothing AndAlso owner Is _openMailTurn Then _openMailTurn = Nothing
        End SyncLock
    End Sub

    ' Mail is a new top-level job, never a nested call in the ribbon's ambient
    ' execution flow. Inheriting an existing AgentGate owner holder would let
    ' another job see the mail turn as its own nested work. Suppress only when
    ' scheduling, before any await. Inside this job child calls must inherit.
    Friend Shared Function QueueMailTurn(job As System.Func(Of System.Threading.Tasks.Task(Of System.String)),
                                          token As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of System.String)
        Dim culture = System.Globalization.CultureInfo.CurrentCulture
        Dim uiCulture = System.Globalization.CultureInfo.CurrentUICulture
        Dim start As System.Func(Of System.Threading.Tasks.Task(Of System.String)) =
            Function()
                Dim worker = System.Threading.Thread.CurrentThread
                Dim previousCulture = worker.CurrentCulture
                Dim previousUiCulture = worker.CurrentUICulture
                Try
                    worker.CurrentCulture = culture
                    worker.CurrentUICulture = uiCulture
                    Return job()
                Finally
                    worker.CurrentCulture = previousCulture
                    worker.CurrentUICulture = previousUiCulture
                End Try
            End Function
        If System.Threading.ExecutionContext.IsFlowSuppressed() Then Return System.Threading.Tasks.Task.Run(Of System.String)(start, token)
        Using isolated = System.Threading.ExecutionContext.SuppressFlow()
            Return System.Threading.Tasks.Task.Run(Of System.String)(start, token)
        End Using
    End Function

    Friend Async Function RunMailChatAsync(instruction As System.String, payload As System.String, model As System.String, agent As System.Boolean,
                                          showLog As System.Boolean, memory As System.Boolean, files As MailAgentFiles, token As System.Threading.CancellationToken,
                                          chosen As System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.ModelConfig),
                                          progressSink As System.Action(Of System.String), Optional findingOnly As System.Boolean = False,
                                          Optional followUp As System.Boolean = False,
                                          Optional alignFormats As System.Boolean = False) As System.Threading.Tasks.Task(Of System.String)
        If findingOnly AndAlso (agent OrElse memory OrElse files IsNot Nothing) Then Throw New System.InvalidOperationException()
        If alignFormats AndAlso (findingOnly OrElse followUp OrElse memory OrElse files IsNot Nothing) Then Throw New System.InvalidOperationException()
        If agent AndAlso Not alignFormats Then
            files.Prepare(token)
            payload = files.WithInputs(payload)
        End If
        Await Global.SharedLibrary.Agents.AgentGate.BeginOwnedScopeAsync(token).ConfigureAwait(False)
        Dim gateOwned As System.Boolean = True
        Dim callContext = _context
        Dim saved As Global.SharedLibrary.SharedLibrary.SharedMethods.ModelConfigScopeSnapshot
        Try
            token.ThrowIfCancellationRequested()
            If _apActive OrElse _chatAgentActive OrElse _activeToolingContext IsNot Nothing Then Throw New System.InvalidOperationException("Agent busy.")
            If Not agent OrElse alignFormats Then callContext = Global.SharedLibrary.SharedLibrary.SharedMethods.CreateIsolatedModelCallContext(_context)
            Dim prompt = If(findingOnly, Global.SharedLibrary.SharedLibrary.InkyAutoDiscussion.Guidance, MailChatPlan.Instructions)
            If followUp Then prompt &= System.Environment.NewLine & Global.SharedLibrary.SharedLibrary.InkyAutoDiscussion.FollowUp
            If memory Then
                Dim notes = Global.SharedLibrary.SharedLibrary.SharedMethods.ReadInkyMemory(_context.INI_InkyMemoryCap)
                prompt &= System.Environment.NewLine & _context.SP_Add_InkyMemory
                If Not System.String.IsNullOrWhiteSpace(notes) Then
                    prompt &= System.Environment.NewLine & "<INKY_MEMORY_CURRENT>" & notes & "</INKY_MEMORY_CURRENT>"
                End If
                prompt &= System.Environment.NewLine & "For Outlook put any optional INKY_MEMORY block, including its tags, in a separate JSON string field memory. " &
                    "Use escaped newlines. Do not add memory to the response text, subject or mail. Output the JSON object only."
            End If
            If _context.INI_DoubleS Then prompt &= " In German use Swiss spelling." & Global.SharedLibrary.SharedLibrary.SharedMethods.SwissSalutationGuidance
            If _context.INI_NoDash Then prompt &= " Avoid em dashes."
            Dim alternative As Global.SharedLibrary.SharedLibrary.ModelConfig = Nothing
            Dim secondary = INI_SecondAPI AndAlso model <> INI_Model AndAlso model = INI_Model_2
            If agent Then
                Dim name As System.String = Nothing
                alternative = FindAgentDefaultModel(name)
                If alternative Is Nothing OrElse alternative.Tool OrElse Not Global.SharedLibrary.SharedLibrary.SharedMethods.ModelSupportsTooling(alternative) Then Throw New System.InvalidOperationException("Agent model unavailable.")
            ElseIf Not secondary AndAlso model <> INI_Model AndAlso model <> "Default model" Then
                For Each m In Global.SharedLibrary.SharedLibrary.SharedMethods.LoadAlternativeModels(INI_AlternateModelPath, callContext)
                    If m IsNot Nothing AndAlso Not m.Tool AndAlso Not m.ToolOnly AndAlso
                       If(System.String.IsNullOrWhiteSpace(m.ModelDescription), m.Model, m.ModelDescription) = model Then
                        alternative = m
                        Exit For
                    End If
                Next
                If alternative Is Nothing Then Throw New System.InvalidOperationException("Model unavailable.")
            End If
            If alternative IsNot Nothing Then
                SyncLock AlternateModelLock
                    saved = Global.SharedLibrary.SharedLibrary.SharedMethods.CaptureModelConfigScope(callContext)
                    If saved.ActiveConfig Is Nothing Then Throw New System.InvalidOperationException("No model snapshot.")
                    Dim failed As System.Boolean = False
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ApplyModelConfig(callContext, alternative, failed)
                    If failed Then Throw New System.InvalidOperationException("Model configuration failed.")
                    secondary = True
                End SyncLock
            End If
            If agent AndAlso Not alignFormats Then
                Return Await RunMailTools(prompt, instruction, payload, chosen, files, secondary, showLog, progressSink, token).ConfigureAwait(False)
            End If
            If alignFormats Then
                ' Use the same selected model, without tools, history, memory or draft permissions.
                prompt = InkyChatFormatting.Instructions
            ElseIf Not findingOnly Then
                prompt &= System.Environment.NewLine & InkyChatCapability.MailGuidance
            End If
            ' The general LLM routine owns its own concurrency policy. A normal
            ' mail query has no reason to reserve the agent slot for its duration.
            gateOwned = False
            Global.SharedLibrary.Agents.AgentGate.EndOwnedScope()
            Return Await Global.SharedLibrary.SharedLibrary.SharedMethods.LLM(callContext, prompt, payload, UseSecondAPI:=secondary,
                Hidesplash:=True, cancellationToken:=token).ConfigureAwait(False)
        Finally
            Try
                If saved.ActiveConfig IsNot Nothing Then
                    SyncLock AlternateModelLock
                        Global.SharedLibrary.SharedLibrary.SharedMethods.RestoreModelConfigScope(callContext, saved)
                    End SyncLock
                End If
            Finally
                If gateOwned Then Global.SharedLibrary.Agents.AgentGate.EndOwnedScope()
            End Try
        End Try
    End Function
End Class

' Capture mail references on the Office thread. Only plain text goes to the model
' and history. No item from this collection is ever an editable target.
Friend NotInheritable Class MailChatSelection
    Private ReadOnly _items As New System.Collections.Generic.List(Of Microsoft.Office.Interop.Outlook.MailItem)()

    Friend Sub New(owner As System.Object)
        Dim inspector = TryCast(owner, Microsoft.Office.Interop.Outlook.Inspector)
        If inspector IsNot Nothing Then
            AddItem(inspector.CurrentItem)
            Return
        End If
        Dim explorer = TryCast(owner, Microsoft.Office.Interop.Outlook.Explorer)
        If explorer Is Nothing OrElse explorer.ActiveInlineResponse IsNot Nothing Then Throw New System.InvalidOperationException()
        Dim entries = explorer.Selection
        Dim total = entries.Count
        For position As System.Int32 = 1 To total
            AddItem(entries.Item(position))
        Next
        If entries.Count <> total Then Throw New System.InvalidOperationException()
    End Sub

    Private Sub AddItem(value As System.Object)
        If value Is Nothing Then Throw New System.InvalidOperationException()
        Dim item = TryCast(value, Microsoft.Office.Interop.Outlook.MailItem)
        If item IsNot Nothing Then _items.Add(item)
    End Sub

    Friend ReadOnly Property Count As System.Int32
        Get
            Return _items.Count
        End Get
    End Property

    Friend ReadOnly Property SingleMail As Microsoft.Office.Interop.Outlook.MailItem
        Get
            Return If(Count = 1, _items(0), Nothing)
        End Get
    End Property

    Friend Function SameAs(other As MailChatSelection) As System.Boolean
        If other Is Nothing OrElse Count <> other.Count Then Return False
        For i As System.Int32 = 0 To Count - 1
            Dim current = _items(i)
            Dim previous = other._items(i)
            If current Is previous Then Continue For
            ' A different COM wrapper for a saved item must identify the same store and item.
            Dim id = current.EntryID
            If System.String.IsNullOrEmpty(id) OrElse Not System.String.Equals(id, previous.EntryID, System.StringComparison.Ordinal) Then Return False
            Dim folder = TryCast(current.Parent, Microsoft.Office.Interop.Outlook.MAPIFolder)
            Dim oldFolder = TryCast(previous.Parent, Microsoft.Office.Interop.Outlook.MAPIFolder)
            If folder Is Nothing OrElse oldFolder Is Nothing OrElse System.String.IsNullOrEmpty(folder.StoreID) OrElse
               Not System.String.Equals(folder.StoreID, oldFolder.StoreID, System.StringComparison.Ordinal) Then Return False
        Next
        Return True
    End Function

    Friend NotInheritable Class MailText
        Public Property Number As System.Int32
        Public Property Subject As System.String
        Public Property Body As System.String
    End Class

    ' Read bodies only at Send. Never submit an incomplete subset on a COM error.
    Friend Function ReadAll(ByRef position As System.Int32) As MailText()
        Dim texts As New System.Collections.Generic.List(Of MailText)(Count)
        For Each item As Microsoft.Office.Interop.Outlook.MailItem In _items
            position = texts.Count + 1
            texts.Add(New MailText With {.Number = position, .Subject = If(item.Subject, ""), .Body = If(item.Body, "")})
        Next
        Return texts.ToArray()
    End Function

    Friend Shared Function Archive(texts As MailText()) As System.String
        Dim result As New System.Text.StringBuilder()
        For Each mail As MailText In texts
            If result.Length > 0 Then result.AppendLine().AppendLine()
            result.Append("Mail ").Append(mail.Number).Append(" · ").AppendLine(mail.Subject).Append(mail.Body)
        Next
        Return result.ToString()
    End Function
End Class

Partial Friend NotInheritable Class OutlookMailChat
    Inherits System.Windows.Forms.UserControl

    Friend ReadOnly WindowOwner As System.Object
    Friend ReadOnly Source As Microsoft.Office.Interop.Outlook.MailItem   ' Bound draft only.
    Private _readMails As MailChatSelection
    Private _selectionChangedDuringTurn As System.Boolean
    Friend ReadOnly Review As WordAutoPane
    Private WithEvents _inspector As Microsoft.Office.Interop.Outlook.InspectorEvents_10_Event
    Private WithEvents _explorer As Microsoft.Office.Interop.Outlook.ExplorerEvents_10_Event
    Private _pane As Microsoft.Office.Tools.CustomTaskPane
    Private _chatColumn As InkyPaneColumn
    Private _surface As WordInkySurface

    Friend Function OwnsMailInput() As System.Boolean
        Return WordAutoPane.PaneHasInput(Me, _surface)
    End Function

    Private _closing, _reading, _started As System.Boolean
    Private _request As System.Threading.CancellationTokenSource
    Private _turnId As System.String = ""
    Private _version As System.Int64
    Private _agentName, _lastPrompt, _lastAnswer, _contextText, _contextName As System.String
    Private ReadOnly _models As System.Collections.Generic.List(Of System.String)
    Private _index As System.Int32
    Private ReadOnly _messages As New System.Collections.Generic.List(Of OutlookMailHistory.Line)()
    Private ReadOnly _fragments As New System.Collections.Generic.List(Of System.String)()
    Private _answerPipeline As Markdig.MarkdownPipeline
    Private ReadOnly _native As New System.Windows.Forms.TableLayoutPanel With {.Dock = System.Windows.Forms.DockStyle.Fill, .ColumnCount = 1, .RowCount = 5}
    Private ReadOnly _history As New System.Windows.Forms.RichTextBox With {.Dock = System.Windows.Forms.DockStyle.Fill, .ReadOnly = True, .DetectUrls = False, .BackColor = System.Drawing.SystemColors.Window}
    Private ReadOnly _input As New System.Windows.Forms.TextBox With {.Multiline = True, .AcceptsReturn = True, .Dock = System.Windows.Forms.DockStyle.Fill, .ScrollBars = System.Windows.Forms.ScrollBars.Vertical}
    Private ReadOnly _status As New System.Windows.Forms.Label With {.AutoSize = True}
    Private ReadOnly _selection As System.Windows.Forms.CheckBox = Flag("Selection")
    Private ReadOnly _mail As System.Windows.Forms.CheckBox = Flag("Mail")
    Private ReadOnly _allow As System.Windows.Forms.CheckBox = Flag("Allow edits")
    Private ReadOnly _changes As System.Windows.Forms.CheckBox = Flag("Track Changes")
    Private _toolsReady As System.Boolean
    Private ReadOnly _keep As System.Windows.Forms.CheckBox = Flag("Keep context files")
    Private ReadOnly _log As System.Windows.Forms.CheckBox = Flag("Show tooling log")
    Private ReadOnly _memory As System.Windows.Forms.CheckBox = Flag("Inky Memory")
    Private ReadOnly _editMemory As System.Windows.Forms.Button = ButtonFor("Edit memory…")
    Private ReadOnly _choose As System.Windows.Forms.Button = ButtonFor("Agents…")
    Private _mainTools, _advancedTools As New System.Collections.Generic.List(Of System.String)()
    Private ReadOnly _layoutOption As System.Windows.Forms.CheckBox = ThisAddIn.NewMailLayoutOption()
    Private ReadOnly _agent As System.Windows.Forms.CheckBox = Flag("Agentic Mode")
    Private ReadOnly _auto As System.Windows.Forms.Button = ButtonFor("Inky Auto")
    Private ReadOnly _model As System.Windows.Forms.Button = ButtonFor("Model")
    Private ReadOnly _send As System.Windows.Forms.Button = ButtonFor("Send")
    Private ReadOnly _cancel As System.Windows.Forms.Button = ButtonFor("Cancel")
    Private ReadOnly _clear As System.Windows.Forms.Button = ButtonFor("Clear")
    Private ReadOnly _load As System.Windows.Forms.Button = ButtonFor("Load context")
    Private _mic As System.Windows.Forms.Button

    Private Shared Function Flag(caption As System.String, Optional onByDefault As System.Boolean = False) As System.Windows.Forms.CheckBox
        Return New System.Windows.Forms.CheckBox With {.Text = caption, .AutoSize = True, .Checked = onByDefault}
    End Function

    Private Shared Function ButtonFor(caption As System.String) As System.Windows.Forms.Button
        Return New System.Windows.Forms.Button With {.Text = caption, .AutoSize = True}
    End Function

    Friend Sub New(owner As System.Object, item As Microsoft.Office.Interop.Outlook.MailItem, draft As WordAutoPane)
        WindowOwner = owner
        Source = item
        Review = draft
        Dock = System.Windows.Forms.DockStyle.Fill
        _models = Globals.ThisAddIn.MailModels()
        _agentName = Globals.ThisAddIn.MailAgentCaption()
        _mail.Checked = Review IsNot Nothing
        _auto.Enabled = Review IsNot Nothing
        _agent.Visible = _agentName <> ""
        _agent.Appearance = System.Windows.Forms.Appearance.Button
        _native.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100))
        For i As System.Int32 = 0 To 4
            _native.RowStyles.Add(New System.Windows.Forms.RowStyle(If(i = 1, System.Windows.Forms.SizeType.Percent, System.Windows.Forms.SizeType.AutoSize), 100))
        Next
        _native.RowStyles(3).SizeType = System.Windows.Forms.SizeType.Absolute
        _native.RowStyles(3).Height = Me.Font.Height * 4
        Dim bar As New System.Windows.Forms.FlowLayoutPanel With {.Dock = System.Windows.Forms.DockStyle.Fill, .AutoSize = True}
        Dim controlsRow As New System.Windows.Forms.FlowLayoutPanel With {.Dock = System.Windows.Forms.DockStyle.Fill, .AutoSize = True}
        bar.Controls.AddRange(New System.Windows.Forms.Control() {_auto, _recent, _clear, _layoutOption, _selection, _mail, _allow, _changes, _keep, _memory, _editMemory, _log, _choose})
        controlsRow.Controls.AddRange(New System.Windows.Forms.Control() {_load, _model, _agent})
        If Global.SharedLibrary.SharedLibrary.SharedMethods.AddDictationButton(controlsRow, _input, ThisAddIn._context) Then
            _mic = DirectCast(controlsRow.Controls(controlsRow.Controls.Count - 1), System.Windows.Forms.Button)
        End If
        controlsRow.Controls.Add(_send)
        controlsRow.Controls.Add(_cancel)
        _native.Controls.Add(bar, 0, 0)
        _native.Controls.Add(_history, 0, 1)
        _native.Controls.Add(_status, 0, 2)
        _native.Controls.Add(_input, 0, 3)
        _native.Controls.Add(controlsRow, 0, 4)
        Me.Controls.Add(_native)
        AddHandler _mail.Click, AddressOf ScopeChanged
        AddHandler _selection.Click, AddressOf ScopeChanged
        AddHandler _layoutOption.Click, AddressOf ChangeLayout
        RestoreMailOptions()
        AddHandler _agent.CheckedChanged,
            Sub()
                If _agent.Checked Then PrepareMailTools()
                UpdateCommands()
            End Sub
        AddHandler _input.KeyDown, AddressOf InputKey
        AddHandler _input.TextChanged, Sub()
                                           If Not _reading AndAlso _surface IsNot Nothing AndAlso _surface.Active Then PushDraft()
                                       End Sub
        AddHandler _choose.Click, Sub() Route("tools", Nothing)
        AddHandler _auto.Click, Sub() Route("auto", Nothing)
        AddHandler _send.Click, Sub() StartTurn(_version + 1)
        AddHandler _editMemory.Click, Sub() Route("editmem", Nothing)
        AddHandler _recent.Click, Sub() RecentConversations()
        AddHandler _clear.Click, Sub() Route("clearNow", Nothing)
        AddHandler _cancel.Click, Sub() CancelTurn()
        AddHandler _model.Click, Sub() Route("model", Nothing)
        AddHandler _load.Click, Sub() Route("context", Nothing)
        Try
            _surface = New WordInkySurface(Me, _native, AddressOf Presentation, AddressOf Route, "Outlook.Chat", "Loading Inky Chat…")
            With _surface
                .DeferViewFocus = Function() Not _openingPanel AndAlso Not WordAutoPane.PaneHasInput(Me)
                .StartupAvailable = Function() ThisAddIn.StartupCommandsAvailable
                .CanRebuildFromNative = True
                .CheckDialogOwner = Function() Me
                .SetClassicDock("Undock")
                .Bind("selection", _selection, AddressOf ScopeChanged)
                .Bind("document", _mail, AddressOf ScopeChanged)
                .Bind("write", _allow)
                .Bind("trackMail", _changes)
                .Bind("persist", _keep)
                .Bind("memory", _memory)
                .Bind("log", _log)
                .Bind("sideBySide", _layoutOption, AddressOf ChangeLayout)
            End With
            AddHandler _surface.Connected, AddressOf Replay
            AddHandler _surface.DisplayChanged, Sub() PushDraft()
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("OUTLOOK_CHAT_CLASSIC", ex.ToString())
            If _surface IsNot Nothing Then _surface.RestoreClassic(ex)
        End Try
        UpdateCommands()
    End Sub

    Friend ReadOnly Property ActiveChatPane As Microsoft.Office.Tools.CustomTaskPane
        Get
            Return _pane
        End Get
    End Property

    Friend ReadOnly Property Showing As System.Boolean
        Get
            Return Not _closing AndAlso Not IsDisposed AndAlso _pane IsNot Nothing AndAlso _pane.Visible
        End Get
    End Property

    Friend Sub SyncLayout()
        _layoutOption.Checked = My.Settings.MailPanesSideBySide
    End Sub

    Private Sub ChangeLayout(sender As System.Object, e As System.EventArgs)
        Globals.ThisAddIn.SetMailLayout(_layoutOption, WindowOwner, True)
        If Not _layoutOption.Checked Then _chatColumn?.UseCurrentWidth()
    End Sub

    Private _openingPanel As System.Boolean

    Friend Sub OpenPanel()
        If _pane Is Nothing Then
            If TypeOf WindowOwner Is Microsoft.Office.Interop.Outlook.Inspector Then
                _inspector = DirectCast(WindowOwner, Microsoft.Office.Interop.Outlook.InspectorEvents_10_Event)
            Else
                _explorer = DirectCast(WindowOwner, Microsoft.Office.Interop.Outlook.ExplorerEvents_10_Event)
            End If
            Dim host As New WordAutoHost()
            host.Controls.Add(Me)
            _pane = Globals.ThisAddIn.CustomTaskPanes.Add(host, "Inky Chat", WindowOwner)
            Global.SharedLibrary.SharedLibrary.InkyDisplay.TrackPane(host, _pane)
            _pane.DockPosition = Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionRight
            _chatColumn = New InkyPaneColumn(WindowOwner, host, _pane, _layoutOption, False)
            AddHandler _pane.VisibleChanged, AddressOf VisibilityChanged
            AddHandler _pane.DockPositionChanged, AddressOf DockChanged
        End If
        SyncLayout()
        If Review Is Nothing Then RefreshReading()
        CheckAge()
        _chatColumn.ShowPane()
        If Not _started Then
            _started = True
            _surface?.Start()
        End If
        ' Only an explicit open may transfer focus from the mail to Inky.
        ' A later WebView callback must respect the current input owner.
        _openingPanel = True
        Try
            If _surface IsNot Nothing AndAlso _surface.Active Then
                _surface.FocusView()
            Else
                _input.Focus()
            End If
        Finally
            _openingPanel = False
        End Try
    End Sub

    Private Sub DockChanged(sender As System.Object, e As System.EventArgs)
        If _closing Then Return
        If IsFloating() Then
            ThisAddIn.SizeFloatingMailPane(Me, _pane)
        Else
            _chatColumn?.Restore()
        End If
        If _surface Is Nothing Then Return
        _surface.SetClassicDock(If(IsFloating(), "Dock in Outlook", "Undock"))
        _surface.RefreshView()
    End Sub

    Private Function IsFloating() As System.Boolean
        Return _pane IsNot Nothing AndAlso _pane.DockPosition = Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionFloating
    End Function

    Private Sub VisibilityChanged(sender As System.Object, e As System.EventArgs)
        If Not _closing AndAlso Not Showing Then
            CancelTurn()
        End If
    End Sub

    Friend Sub HidePanel()
        If Showing Then _pane.Visible = False
    End Sub

    Private Sub OwnerClosed() Handles _inspector.Close, _explorer.Close
        If Not _closing Then Globals.ThisAddIn.RemoveMailChat(Me)
    End Sub

    Private Sub InlineClosed() Handles _explorer.InlineResponseClose
        If Review IsNot Nothing Then OwnerClosed()
    End Sub

    Private Sub ReadingChanged() Handles _explorer.SelectionChange
        If _closing OrElse Review IsNot Nothing OrElse Not Showing Then Return
        RefreshReading()
    End Sub

    Private Sub RefreshReading()
        Dim current As MailChatSelection = Nothing
        Try
            current = New MailChatSelection(WindowOwner)
            If current.SameAs(_readMails) Then Return
        Catch ex As System.Exception
            ' A failed capture leaves current unavailable. If only comparison with a
            ' removed item failed, use the fresh set and discard the old binding.
            System.Diagnostics.Trace.WriteLine("MailChat.Selection " & ex.GetType().Name)
        End Try
        _readMails = current
        ' Keep unsent input and the pane. Keep mail history and permissions scoped
        ' to the original selection, including while an earlier request unwinds.
        If _request IsNot Nothing Then
            _selectionChangedDuringTurn = True
            CancelTurn()
        ElseIf _fragments.Count > 0 OrElse _loading Then
            ResetConversation()
        End If
        UpdateCommands()
    End Sub

    Private Sub InlineStarted(item As System.Object) Handles _explorer.InlineResponse
        If Review Is Nothing Then OwnerClosed()
    End Sub

    Friend Sub EndChat(shutdown As System.Boolean)
        If _closing Then Return
        _closing = True
        _mailFinding = Nothing
        CancelTurn()
        Try
            _inspector = Nothing
            _explorer = Nothing
            If _pane IsNot Nothing Then
                _chatColumn?.Dispose()
                RemoveHandler _pane.VisibleChanged, AddressOf VisibilityChanged
                RemoveHandler _pane.DockPositionChanged, AddressOf DockChanged
                If Not shutdown Then Globals.ThisAddIn.CustomTaskPanes.Remove(_pane)
            End If
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("MailChat.Close " & ex.GetType().Name)
        Finally
            _pane = Nothing
            If Not IsDisposed Then Dispose()
        End Try
    End Sub

    Private _readingOptions As System.Boolean

    Private Sub RestoreMailOptions()
        Try
            ' Never write a temporary read-only state back to compose preferences.
            _allow.Checked = Review IsNot Nothing AndAlso My.Settings.MailChatAllowEdits
            _changes.Checked = Review IsNot Nothing AndAlso My.Settings.MailChatTrackChanges
            _keep.Checked = My.Settings.MailChatKeepContext
            _log.Checked = My.Settings.MailChatShowLog
            _memory.Checked = My.Settings.MailChatMemory
            Dim saved = My.Settings.MailChatToolSelection
            If Not System.String.IsNullOrEmpty(saved) Then
                Dim names = Newtonsoft.Json.JsonConvert.DeserializeObject(Of System.String()())(saved)
                If names Is Nothing OrElse names.Length <> 2 OrElse names(0) Is Nothing OrElse names(1) Is Nothing Then Throw New System.IO.InvalidDataException()
                _mainTools = New System.Collections.Generic.List(Of System.String)(names(0))
                _advancedTools = New System.Collections.Generic.List(Of System.String)(names(1))
                _toolsReady = True
            End If
        Catch ex As System.Exception
            ' Never broaden a damaged saved tool scope to all mail agents.
            _toolsReady = True
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("OUTLOOK_CHAT_SETTINGS_READ", ex.GetType().Name)
            Entry("error", "Some chat options could not be restored. Check Settings and choose your tools again.")
        End Try
        For Each box As System.Windows.Forms.CheckBox In {_allow, _changes, _keep, _log, _memory}
            AddHandler box.CheckedChanged, AddressOf SaveMailOption
        Next
    End Sub

    Private Sub SaveMailOption(sender As System.Object, e As System.EventArgs)
        If _closing OrElse _readingOptions Then Return
        Try
            ' Only change this preference. Another inspector can still be open.
            If sender Is _allow Then My.Settings.MailChatAllowEdits = _allow.Checked
            If sender Is _changes Then My.Settings.MailChatTrackChanges = _changes.Checked
            If sender Is _keep Then My.Settings.MailChatKeepContext = _keep.Checked
            If sender Is _log Then My.Settings.MailChatShowLog = _log.Checked
            If sender Is _memory Then
                My.Settings.MailChatMemory = _memory.Checked
                _editMemory.Visible = _memory.Checked
            End If
            If sender Is _choose Then
                My.Settings.MailChatToolSelection = Newtonsoft.Json.JsonConvert.SerializeObject({_mainTools.ToArray(), _advancedTools.ToArray()})
            End If
            My.Settings.Save()
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("OUTLOOK_CHAT_SETTINGS_WRITE", ex.GetType().Name)
            Entry("error", "This change is active here. Outlook could not save it for future chats.")
        End Try
    End Sub

    Private Sub ScopeChanged(sender As System.Object, e As System.EventArgs)
        If Review Is Nothing Then
            _selection.Checked = False
            _mail.Checked = ReadingCount > 0
        ElseIf sender Is _selection Then
            _mail.Checked = Not _selection.Checked
        Else
            _selection.Checked = Not _mail.Checked AndAlso Review IsNot Nothing
            _mail.Checked = Not _selection.Checked
        End If
    End Sub

    Private ReadOnly Property ReadingCount As System.Int32
        Get
            Return If(_readMails Is Nothing, 0, _readMails.Count)
        End Get
    End Property

    Private Sub UpdateCommands()
        If _closing OrElse IsDisposed Then Return
        Dim idle = _request Is Nothing AndAlso Not _loading
        _send.Enabled = idle
        _send.Visible = idle
        _cancel.Visible = _request IsNot Nothing
        _cancel.Enabled = _request IsNot Nothing AndAlso Not _request.IsCancellationRequested
        _recent.Enabled = idle
        _clear.Enabled = idle AndAlso _fragments.Count > 0
        _load.Text = If(System.String.IsNullOrEmpty(_contextName), "Load context", "Remove " & _contextName)
        _model.Text = If(_agent.Checked, _agentName, _models(_index))
        _model.Enabled = idle AndAlso Not _agent.Checked AndAlso _models.Count > 1
        For Each control As System.Windows.Forms.Control In New System.Windows.Forms.Control() {_load, _agent, _log, _keep}
            control.Enabled = idle
        Next
        _memory.Enabled = idle
        _editMemory.Enabled = idle
        _editMemory.Visible = _memory.Checked
        _choose.Enabled = idle
        _choose.Text = If(_toolsReady, "Agents… (" & (_mainTools.Count + _advancedTools.Count).ToString() & ")", "Agents…")
        Dim composing = Review IsNot Nothing
        _selection.Enabled = idle AndAlso composing
        _mail.Enabled = idle AndAlso (composing OrElse ReadingCount > 0)
        _allow.Enabled = idle AndAlso composing
        _changes.Enabled = idle AndAlso composing
        If Not composing Then
            _mail.Checked = ReadingCount > 0
            _mail.Text = If(ReadingCount > 1, "Mail (" & ReadingCount.ToString() & ")", "Mail")
        End If
        _surface?.RefreshView()
    End Sub

    Private Function Presentation() As System.Object
        Return New With {.mode = "chat", .mailChat = True, .mailHistoryDays = OutlookMailHistory.Days,
            .host = "Outlook", .compose = Review IsNot Nothing,
            .mailCount = ReadingCount, .name = If(Review IsNot Nothing, "Draft",
                If(_readMails Is Nothing, "Selection unavailable", If(ReadingCount = 0, "No mail selected", _mail.Text & " · read only"))), .floating = IsFloating(),
            .model = _model.Text, .modelAction = "Switch model", .switchable = _model.Enabled,
            .agentAvailable = _agentName <> "", .agentActive = _agent.Checked, .agentName = _agentName,
            .requestId = _turnId, .cancelling = _request IsNot Nothing AndAlso _request.IsCancellationRequested,
            .canSend = _send.Enabled, .canClear = _clear.Enabled, .thinkingCaption = "Inky: Thinking...", .draftVersion = _version,
            .loaded = Not System.String.IsNullOrEmpty(_contextName), .context = _load.Text, .canLoad = _load.Enabled,
            .contextTip = "Keep the selected text file for subsequent questions", .tools = _choose.Text, .canChoose = _choose.Enabled,
            .dictate = _mic IsNot Nothing, .library = False, .status = _status.Text,
            .help = If(Review IsNot Nothing, "Ask for a nested list, convert selected paragraphs or style specific words. Enter to send.",
                If(ReadingCount = 0, "Ask a question or request a new draft.", "Ask about the selected mail or request a separate draft."))}
    End Function

    Private Sub Replay(sender As System.Object, e As System.EventArgs)
        PublishMailHistory()
        PushDraft()
    End Sub

    Private Sub PublishMailHistory()
        _history.SelectionStart = _history.TextLength
        _history.ScrollToCaret()
        _surface?.Post(New With {.mailTranscript = System.String.Concat(_fragments)})
    End Sub

    Private Sub PushDraft()
        If _closing OrElse _surface Is Nothing OrElse Not _surface.Active Then Return
        _surface.Post(New With {.draft = _input.Text, .version = _version, .caret = _input.SelectionStart, .length = _input.SelectionLength})
    End Sub

    ' Render the assistant's conversational text only. The same entry path
    ' rebuilds saved chats. Keep the original source for history and prompts.
    Private Function MessageBody(role As System.String, text As System.String) As System.String
        If role = "assistant" AndAlso Not System.String.IsNullOrWhiteSpace(text) Then
            Try
                If _answerPipeline Is Nothing Then
                    _answerPipeline = Global.SharedLibrary.SharedLibrary.SharedMethods.CreateMarkdownHtmlPipeline(
                        useSoftlineBreakAsHardlineBreak:=True, usePreciseSourceLocation:=False, disableHtml:=True)
                End If
                Dim markdown = Global.SharedLibrary.SharedLibrary.SharedMethods.NormalizeMarkdownForHtmlDisplay(text)
                Dim html = Markdig.Markdown.ToHtml(markdown, _answerPipeline)
                If Not System.String.IsNullOrWhiteSpace(html) Then Return "<div class=""content"">" & html & "</div>"
                System.Diagnostics.Trace.WriteLine("MailChat.Render: empty Markdown output, retaining original text.")
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine("MailChat.Render: plain text fallback, " & ex.GetType().Name)
            End Try
        End If
        Dim plain = System.Net.WebUtility.HtmlEncode(If(text, "")).Replace(Microsoft.VisualBasic.vbCrLf, Microsoft.VisualBasic.vbLf).
            Replace(Microsoft.VisualBasic.vbCr, Microsoft.VisualBasic.vbLf).Replace(Microsoft.VisualBasic.vbLf, "<br>")
        Return "<span class=""content"">" & plain & "</span>"
    End Function

    Private Sub Entry(role As System.String, text As System.String, Optional version As System.Int64 = -1, Optional restoring As System.Boolean = False)
        Dim title = If(role = "user", "You", If(role = "assistant", "Inky", "System"))
        Dim html = "<div class=""msg " & role & """>" & If(role = "user", "", "<div class=""who"">" & title & "</div>") &
            MessageBody(role, text) & "</div>"
        _fragments.Add(html)
        _history.AppendText(title & System.Environment.NewLine & text & System.Environment.NewLine & System.Environment.NewLine)
        If Not restoring Then
            _history.SelectionStart = _history.TextLength
            _history.ScrollToCaret()
        End If
        If (role = "user" OrElse role = "assistant") AndAlso Not System.String.IsNullOrWhiteSpace(text) Then
            _messages.Add(New OutlookMailHistory.Line With {.role = role, .text = text})
            If Not restoring Then RecordChat()
        End If
        If role = "assistant" Then _lastAnswer = text
        If Not restoring Then _surface?.Post(New With {.fragment = html, .userDraftVersion = version})
    End Sub

    Private Sub InputKey(sender As System.Object, e As System.Windows.Forms.KeyEventArgs)
        If e.KeyCode = System.Windows.Forms.Keys.Enter AndAlso Not e.Shift Then
            e.SuppressKeyPress = True
            If _send.Enabled Then StartTurn(_version + 1)
        ElseIf e.Control AndAlso e.KeyCode = System.Windows.Forms.Keys.P Then
            e.SuppressKeyPress = True
            _input.Text = _lastPrompt
            _input.SelectionStart = _input.TextLength
        End If
    End Sub

    Private Sub CancelTurn()
        If _request Is Nothing OrElse _request.IsCancellationRequested Then Return
        _request.Cancel()
        If _mailReviewer IsNot Nothing AndAlso Not _mailReviewer.IsDisposed Then _mailReviewer.Close()
        UpdateCommands()
    End Sub

    Private Sub Route(key As System.String, data As Newtonsoft.Json.Linq.JObject)
        If _closing OrElse IsDisposed Then Return
        Try
            Select Case key
                Case "draft", "mic", "previous", "send"
                    Dim version = CLng(data("version"))
                    If version < _version OrElse (key = "send" AndAlso version = _version) Then
                        If key = "send" Then _surface.Post(New With {.wordSendFinished = version})
                        Return
                    End If
                    _version = version
                    _reading = True
                    Try
                        Dim text = CStr(data("text"))
                        If Not System.String.Equals(_input.Text, text, System.StringComparison.Ordinal) Then _input.Text = text
                        _input.Select(CInt(data("caret")), CInt(data("length")))
                    Finally
                        _reading = False
                    End Try
                    If key = "draft" Then Return
                    If key = "send" Then
                        StartTurn(version)
                    ElseIf key = "previous" Then
                        _input.Text = _lastPrompt
                        _input.SelectionStart = _input.TextLength
                        PushDraft()
                    ElseIf _mic IsNot Nothing Then
                        Using scope = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(Me)
                            _mic.PerformClick()
                        End Using
                        PushDraft()
                    End If
                Case "auto"
                    If Review IsNot Nothing Then Globals.ThisAddIn.ShowMailReview(WindowOwner)
                Case "hide"
                    HidePanel()
                Case "detach"
                    _pane.DockPosition = If(IsFloating(), Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionRight,
                        Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionFloating)
                Case "cancelRequest"
                    If CStr(data("requestId")) = _turnId Then CancelTurn()
                Case "model"
                    If _model.Enabled Then ChooseModel()
                Case "agentModel"
                    If _agentName <> "" AndAlso _request Is Nothing AndAlso Not _loading Then _agent.Checked = Not _agent.Checked
                Case "tools"
                    If _choose.Enabled Then ChooseTools()
                Case "context"
                    If _load.Enabled Then LoadContextFile()
                Case "editmem"
                    If Not _memory.Checked OrElse Not _memory.Enabled Then Return
                    Using owner = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(Me)
                        Global.SharedLibrary.SharedLibrary.SharedMethods.EditInkyMemoryFile(ThisAddIn._context, Me.Handle)
                    End Using
                Case "importChat"
                    If _recent.Enabled Then RecentConversations()
                Case "historyPeriod"
                    If _recent.Enabled Then EditHistoryPeriod()
                Case "clearNow", "clear"
                    If _clear.Enabled Then ClearConversation(_chatId)
                Case "link"
                    If Not Global.SharedLibrary.SharedLibrary.SharedMethods.SafeOpenExternalLink(CStr(data("url"))) Then
                        _surface?.Post(New With {.toast = "Could not open this link."})
                    End If
                Case "copy", "copylast", "copyall"
                    Dim value = If(key = "copyall", _history.Text, If(key = "copylast", _lastAnswer, CStr(data("text"))))
                    If Not System.String.IsNullOrEmpty(value) Then
                        System.Windows.Forms.Clipboard.SetText(value)
                        _surface?.Post(New With {.toast = "Copied"})
                    End If
            End Select
            UpdateCommands()
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("MailChat.Command " & key & " " & ex.GetType().Name)
            _surface?.Post(New With {.toast = "This action is unavailable. Check the current message."})
            If key = "send" Then _surface?.Post(New With {.wordSendFinished = data("version")})
        End Try
    End Sub

    Private Function PrepareMailTools() As System.Boolean
        If _toolsReady Then Return True
        Try
            Globals.ThisAddIn.MailToolDefaults(_mainTools, _advancedTools)
            _toolsReady = True
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("OUTLOOK_CHAT_TOOLS", ex.GetType().Name & " " & ex.HResult.ToString("X8"))
        End Try
        Return _toolsReady
    End Function

    Private Sub ChooseTools()
        If Globals.ThisAddIn.MailAgentsBusy() OrElse Not PrepareMailTools() Then
            Entry("error", "The agent catalogue is busy. Try again when the active task has finished.")
            Return
        End If
        If _loading OrElse _request IsNot Nothing OrElse Not Showing Then Return
        Dim chat = _chatId
        Dim pending = _mailInputs.Copy()
        Dim advanced As System.Collections.Generic.List(Of System.String) = Nothing
        _loading = True
        Try
            UpdateCommands()
            Using scope = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(Me)
                Dim main = Globals.ThisAddIn.ShowMailAgentSelectionDialog(_mainTools, _advancedTools, advanced,
                    Sub(selector) ConfigureMailInputs(selector, pending))
                If main Is Nothing OrElse Not Showing OrElse chat <> _chatId OrElse _request IsNot Nothing Then Return
                _mailInputs = pending
                _toolsReady = True
                _mainTools = main
                _advancedTools = If(advanced, New System.Collections.Generic.List(Of System.String)())
                SaveMailOption(_choose, System.EventArgs.Empty)
            End Using
        Finally
            _loading = False
            UpdateCommands()
        End Try
    End Sub

    Private Sub ChooseModel()
        Dim choices As New System.Windows.Forms.ContextMenuStrip()
        For i As System.Int32 = 0 To _models.Count - 1
            Dim index = i
            Dim menuItem As New System.Windows.Forms.ToolStripMenuItem(_models(i)) With {.Checked = index = _index}
            AddHandler menuItem.Click, Sub()
                                           If _request Is Nothing AndAlso Not _closing Then
                                               _index = index
                                               UpdateCommands()
                                           End If
                                       End Sub
            choices.Items.Add(menuItem)
        Next
        AddHandler choices.Closed, Sub() DisposeMailMenu(choices)
        choices.Show(Me, New System.Drawing.Point(4, System.Math.Max(0, Me.ClientSize.Height - Me.Font.Height * 2)),
            System.Windows.Forms.ToolStripDropDownDirection.AboveRight)
    End Sub

    Private Shared Function ReadMailContext(path As System.String) As Global.SharedLibrary.SharedLibrary.SharedMethods.FileReadResult
        Dim file As New Global.SharedLibrary.SharedLibrary.SharedMethods.FileReadResult()
        Dim failure As System.String = Nothing
        Select Case System.IO.Path.GetExtension(path).ToLowerInvariant()
            Case ".docx"
                Dim complete As System.Nullable(Of System.Boolean) = Nothing
                file.Content = Global.SharedLibrary.SharedLibrary.SharedMethods.ReadDocxSandboxed(path, False, failure, complete)
                If complete.HasValue AndAlso Not complete.Value Then file.ContentWarning = "Red Ink could not read every header, footer or note."
            Case ".xlsx"
                file.Content = Global.SharedLibrary.SharedLibrary.SharedMethods.ReadXlsxSandboxed(path, True, False, failure)
            Case ".rtf"
                file.Content = Global.SharedLibrary.SharedLibrary.SharedMethods.ReadRtfAsText(path, False, failure)
            Case ".txt", ".md", ".csv", ".json"
                file.Content = Global.SharedLibrary.SharedLibrary.SharedMethods.ReadTextFile(path, False, failure)
            Case Else
                failure = "Choose TXT, MD, CSV, JSON, DOCX, XLSX, RTF or PDF."
        End Select
        file.ReadError = failure
        If Not System.String.IsNullOrWhiteSpace(failure) Then file.Content = ""
        Return file
    End Function

    Private Async Sub LoadContextFile()
        If Not System.String.IsNullOrEmpty(_contextName) Then
            _contextName = ""
            _contextText = ""
            _fileText = ""
            _historyAttached = False
            RecordChat(False)
            UpdateCommands()
            Return
        End If
        Dim path As System.String = ""
        Try
            Using scope = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(Me)
                Dim owner = Global.SharedLibrary.SharedLibrary.SharedMethods.ResolveSameThreadDialogOwner()
                Using picker As New DragDropForm(DragDropMode.FileOnly)
                    picker.SetInstructionText("Drop a saved TXT, MD, CSV, JSON, DOCX, XLSX, RTF or PDF file here or browse.")
                    Dim result = If(owner Is Nothing, picker.ShowDialog(), picker.ShowDialog(owner))
                    If result <> System.Windows.Forms.DialogResult.OK Then Return
                    path = picker.SelectedFilePath
                End Using
            End Using
            If _closing OrElse _request IsNot Nothing OrElse Not Showing Then Return
            _loading = True
            _status.Text = "Loading context…"
            UpdateCommands()
            Dim token = Globals.ThisAddIn.HostWindowLifetimeToken
            Dim resultFile As Global.SharedLibrary.SharedLibrary.SharedMethods.FileReadResult
            If System.String.Equals(System.IO.Path.GetExtension(path), ".pdf", System.StringComparison.OrdinalIgnoreCase) Then
                Dim pdf = Await Global.SharedLibrary.SharedLibrary.SharedMethods.ReadPdfAsTextEx(path, False, False, False, CancellationToken:=token)
                resultFile = New Global.SharedLibrary.SharedLibrary.SharedMethods.FileReadResult(pdf.Content,
                    pdf.OcrWasSkippedDueToHeuristics OrElse (pdf.ExtractionComplete.HasValue AndAlso Not pdf.ExtractionComplete.Value))
                If Not System.String.IsNullOrEmpty(pdf.ErrorCode) Then resultFile.ReadError = pdf.ErrorCode & " — " & pdf.ErrorMessage
            Else
                resultFile = Await System.Threading.Tasks.Task.Run(Function() ReadMailContext(path), token)
            End If
            Await ThisAddIn.AutoUiThread()
            If _closing OrElse Not Showing Then Return
            Dim failure = resultFile.ContextFailure()
            If failure IsNot Nothing Then
                Entry("error", System.IO.Path.GetFileName(path) & " — " & failure)
                Return
            End If
            If resultFile.ImportWarning() <> "" Then Entry("error", System.IO.Path.GetFileName(path) & " — " & resultFile.ImportWarning())
            _contextName = System.IO.Path.GetFileName(path)
            _contextText = resultFile.Content
            _fileText = resultFile.Content
            _historyAttached = False
            RecordChat(False)
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("MailChat.File " & ex.GetType().Name)
            If Not _closing Then Entry("error", "Could not import " & System.IO.Path.GetFileName(path) & ". " & ex.Message)
        Finally
            _loading = False
            If Not _closing Then
                _status.Text = ""
                UpdateCommands()
            End If
        End Try
    End Sub

    Private _loading As System.Boolean

    Private Function CurrentSource(Optional afterRequest As System.Boolean = False,
                                   Optional ByRef unavailable As System.Boolean = False) As System.Boolean
        unavailable = False
        If Not Showing Then Return False
        If Review Is Nothing Then
            If Globals.ThisAddIn.Application.ActiveWindow() IsNot WindowOwner Then Return False
            Dim current As New MailChatSelection(WindowOwner)
            Return current.SameAs(_readMails)
        End If
        ' An Auto pane can precede its first WordEditor. Bind only that exact
        ' unsent item, never another active window, and never rebind after Send.
        If Source Is Nothing OrElse Review.MailOwner IsNot WindowOwner OrElse
           Review.MailDraft IsNot Source OrElse Not Review.MailSessionOpen() Then Return False
        If Not afterRequest AndAlso Review.Document Is Nothing Then
            Dim editor = Globals.ThisAddIn.PinnedDraftEditor(WindowOwner, Source, unavailable)
            If editor Is Nothing Then Return False
            If Not Review.BindMailEditor(editor) Then
                unavailable = Review.MailSessionOpen() AndAlso Review.Document Is Nothing
                Return False
            End If
        End If
        Return Review.ChatTargetValid(unavailable)
    End Function

    Private Function BeginMailRequest(app As ThisAddIn) As System.Threading.CancellationTokenSource
        Dim pending = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(app.HostWindowLifetimeToken)
        _request = pending
        _turnId = System.Guid.NewGuid().ToString("N")
        Return pending
    End Function

    Private Function MailWindowActive() As System.Boolean
        Return Global.SharedLibrary.SharedLibrary.SharedMethods.IsWindowInCurrentProcess(
            Global.SharedLibrary.SharedLibrary.NativeMethods.GetForegroundWindow()) AndAlso
            Globals.ThisAddIn.Application.ActiveWindow() Is WindowOwner
    End Function

    Private Function MailInputProtected() As System.Boolean
        ' A non-interactive edit can still finish in a different, pinned
        ' Inspector. Protect the active message's header and other controls.
        Return Review IsNot Nothing AndAlso Not Review.MailOwnsInput() AndAlso MailWindowActive()
    End Function

    Private Function MailActionReady(needsWindow As System.Boolean) As System.Boolean
        If MailInputProtected() Then Return False
        If needsWindow AndAlso Not MailWindowActive() Then Return False
        Dim unavailable As System.Boolean
        If CurrentSource(afterRequest:=True, unavailable:=unavailable) Then Return True
        ' Some inline editors temporarily expose no Word document while inactive.
        ' Only a missing editor for the same unsent draft may wait for focus.
        If unavailable AndAlso Not MailWindowActive() Then Return False
        Throw New System.InvalidOperationException("Original mail editor changed.")
    End Function

    Private _finishedModelTurn As System.String = ""

    Private _mailFinding As Global.SharedLibrary.SharedLibrary.InkyAutoDiscussion

    Friend Sub Discuss(finding As Global.SharedLibrary.SharedLibrary.InkyAutoDiscussion)
        If Not Showing OrElse Review Is Nothing OrElse finding Is Nothing Then Return
        If _request IsNot Nothing OrElse _loading Then
            Entry("error", "Chat is busy. Reopen the suggestion when the current request finishes.")
            Return
        End If
        StartTurn(-1, finding)
    End Sub

    Private Async Sub StartTurn(version As System.Int64, Optional finding As Global.SharedLibrary.SharedLibrary.InkyAutoDiscussion = Nothing)
        Dim findingOnly = finding IsNot Nothing
        Dim sourceToken As System.Threading.CancellationTokenSource = Nothing
        Dim attempted As System.Boolean = False
        Dim accepted As System.Boolean = False
        Dim admission As System.Object = Nothing
        Dim app As ThisAddIn = Nothing
        Dim files As MailAgentFiles = Nothing
        Dim proposed As System.String = ""
        Dim target As WordAutoPane.ReplyTarget = Nothing
        Dim phase As System.String = "capture"
        Dim preflight = "Inky could not prepare this request. Nothing was sent."
        Try
            If _request IsNot Nothing OrElse _loading OrElse Not Showing OrElse (Not findingOnly AndAlso System.String.IsNullOrWhiteSpace(_input.Text)) Then Return
            app = Globals.ThisAddIn
            Dim busy As System.String = Nothing
            admission = app.TryEnterMailTurn(busy)
            If admission Is Nothing Then
                Entry("error", busy)
                Return
            End If
            Dim composing = Not findingOnly AndAlso Review IsNot Nothing
            Dim reading As MailChatSelection = Nothing
            Dim captured As MailChatSelection.MailText() = Nothing
            Dim singleSource As Microsoft.Office.Interop.Outlook.MailItem = Nothing
            If Review Is Nothing Then
                preflight = "Outlook could not verify the selected messages. Check the selection and retry. Nothing was sent."
                If app.Application.ActiveWindow() IsNot WindowOwner Then Throw New System.InvalidOperationException()
                ' Outlook may replace a COM wrapper for an unchanged selection. Read
                ' fresh objects at Send, then keep that binding for any native draft.
                reading = New MailChatSelection(WindowOwner)
                If Not reading.SameAs(_readMails) Then
                    RefreshReading()
                    Throw New System.InvalidOperationException()
                End If
                _readMails = reading
            ElseIf findingOnly Then
                preflight = "Reopen this suggestion from Inky Auto in the original draft. Nothing was sent."
                If MailInputProtected() OrElse Not CurrentSource() Then Throw New System.InvalidOperationException()
            End If
            Dim selected As System.String = ""
            Dim subject As System.String = ""
            Dim thread As System.String = ""
            If composing Then
                ' Only the read-only capture may retry. A request, a review dialog
                ' or a write must never be replayed, even if Outlook becomes busy.
                CheckAge()
                Dim promptAtSend = _input.Text
                Dim versionAtSend = _version
                Dim scopeAtSend = _selection.Checked
                sourceToken = BeginMailRequest(app)
                For attempt As System.Int32 = 0 To 20
                    sourceToken.Token.ThrowIfCancellationRequested()
                    If Not Showing OrElse _request IsNot sourceToken OrElse Not Review.MailSessionOpen() Then Throw New System.OperationCanceledException()
                    phase = "draft-editor"
                    If Not Review.MailOwnsInput() OrElse (attempt > 0 AndAlso Not OwnsMailInput()) Then
                        preflight = "Return to Inky Chat when you have finished typing in Outlook. Nothing was sent."
                        Throw New System.InvalidOperationException()
                    End If
                    Dim unavailable As System.Boolean = False
                    Try
                        If CurrentSource(unavailable:=unavailable) Then
                            phase = "draft-snapshot"
                            target = Review.ChatSnapshot(selected)
                        ElseIf Not unavailable Then
                            preflight = "The original draft or its editor has changed. Reopen Inky Chat in the draft. Nothing was sent."
                            Throw New System.InvalidOperationException()
                        End If
                    Catch ex As System.Runtime.InteropServices.COMException
                        System.Diagnostics.Trace.WriteLine("MailChat.Capture " & phase & " " & ex.HResult.ToString("X8"))
                    End Try
                    If _version <> versionAtSend OrElse _selection.Checked <> scopeAtSend OrElse
                       Not System.String.Equals(_input.Text, promptAtSend, System.StringComparison.Ordinal) Then
                        preflight = "The request or scope changed while Outlook was opening the draft. Check it and send again. Nothing was sent."
                        Throw New System.InvalidOperationException()
                    End If
                    If target IsNot Nothing Then Exit For
                    If attempt = 20 Then
                        preflight = "Outlook could not read this draft yet. Nothing was sent. Please retry when the editor is ready."
                        Throw New System.InvalidOperationException()
                    End If
                    If attempt = 0 Then
                        Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("OUTLOOK_CHAT_CAPTURE_WAIT", "turn=" & _turnId & " phase=" & phase)
                        _status.Text = "Waiting for Outlook to finish opening the draft…"
                        UpdateCommands()
                    End If
                    Await System.Threading.Tasks.Task.Delay(250, sourceToken.Token)
                    Await ThisAddIn.AutoUiThread()
                Next
                sourceToken.Token.ThrowIfCancellationRequested()
                If Not Showing OrElse _request IsNot sourceToken Then Throw New System.OperationCanceledException()
                subject = target.Subject
                thread = target.Remainder
                phase = "draft-context"
                preflight = "Inky could not prepare the draft context. Nothing was sent."
            ElseIf Not findingOnly Then
                Dim position As System.Int32 = 0
                Try
                    captured = reading.ReadAll(position)
                Catch ex As System.Exception
                    preflight = "Outlook could not read message " & position.ToString() & " of " & reading.Count.ToString() &
                        ". Open that message or remove it from the selection and retry. Nothing was sent."
                    Throw
                End Try
                singleSource = reading.SingleMail
                If singleSource IsNot Nothing Then
                    subject = captured(0).Subject
                    thread = captured(0).Body
                End If
            End If
            Dim selectionOnly = composing AndAlso _selection.Checked
            If selectionOnly AndAlso System.String.IsNullOrWhiteSpace(selected) Then
                preflight = "Select text in the editable part of this draft or choose Mail."
                Throw New System.InvalidOperationException()
            End If
            If Not composing Then CheckAge()
            Dim instruction = If(findingOnly, "", _input.Text.Trim())
            Dim received = singleSource IsNot Nothing AndAlso singleSource.Sent
            Dim rights As New MailChatPermissions(composing, _allow.Checked, selectionOnly, received)
            Dim edits = rights.AllowEdits
            Dim listContext As MailChatLayout.ListInfo() = If(composing, Review.ChatLists(target, selectionOnly), Nothing)
            Dim data = New With {
                .instruction = instruction, .allowEdits = edits, .draft = composing, .received = received,
                .allowNewDraft = rights.AllowNewDraft, .allowReplyForward = rights.AllowReplyForward, .allowDocument = rights.AllowDocument,
                .readOnlyMailCount = If(captured Is Nothing, 0, captured.Length),
                .readOnlyMails = If(captured IsNot Nothing AndAlso captured.Length > 1, captured, Nothing),
                .insertion = If(Not composing, "", If(target.InsertionIssue <> "", "unavailable",
                    If(target.HasSelection, "replace the selected text", If(target.HasCursor, "cursor between before and after", "empty draft")))),
                .listContext = listContext, .selectionOnly = selectionOnly, .selection = selected, .richText = composing AndAlso Review.ChatRichText(),
                .subject = If(selectionOnly, "", subject), .before = If(selectionOnly, "", target?.Before),
                .after = If(selectionOnly, "", target?.After), .readOnlyThread = If(selectionOnly, "", thread),
                .history = _messages.ToArray(), .contextFile = _contextText}
            Dim payload As System.String
            Dim followUp = Not findingOnly AndAlso _mailFinding IsNot Nothing
            If findingOnly Then
                payload = finding.Request()
            ElseIf followUp Then
                Dim request = Newtonsoft.Json.Linq.JObject.FromObject(data)
                request.Add("inkyAuto", _mailFinding.ModelData())
                payload = request.ToString(Newtonsoft.Json.Formatting.None)
            Else
                payload = Newtonsoft.Json.JsonConvert.SerializeObject(data)
            End If
            Dim model = _models(_index)
            Dim agent = Not findingOnly AndAlso _agent.Checked
            Dim memory = Not findingOnly AndAlso _memory.Checked
            Dim showLog = Not findingOnly AndAlso _log.Checked
            Dim chosen As New System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.ModelConfig)()
            If agent AndAlso app.MailAgentsBusy() Then
                preflight = "Another agent is running. Please retry when it has finished."
                Throw New System.InvalidOperationException("Agent busy.")
            End If
            If agent AndAlso Not PrepareMailTools() Then
                preflight = "Could not load the tool selection. Open Settings and choose the tools for this mail."
                Throw New System.InvalidOperationException()
            End If
            If agent AndAlso (_mainTools.Count > 0 OrElse _advancedTools.Count > 0) Then
                chosen = app.MailToolsSelected(_mainTools, _advancedTools)
            End If
            If agent AndAlso chosen.Count = 0 Then
                preflight = "Choose at least one agent under Settings or turn off Agentic Mode."
                Throw New System.InvalidOperationException()
            End If
            ' An Outlook call may pump a selection-change event even before the first Await.
            If Review Is Nothing AndAlso (reading IsNot _readMails OrElse Not CurrentSource()) Then
                preflight = "The selection changed. Check the selected messages and send again."
                RefreshReading()
                Throw New System.InvalidOperationException()
            End If
            If sourceToken Is Nothing Then sourceToken = BeginMailRequest(app)
            Dim token = sourceToken.Token
            token.ThrowIfCancellationRequested()
            If Not findingOnly Then
                _version = version
                _lastPrompt = instruction
            End If
            _status.Text = "Inky: Thinking..."
            Dim reviewChanges As System.Boolean = edits AndAlso _changes.Checked
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("OUTLOOK_CHAT_START", "turn=" & _turnId & " agent=" & agent.ToString() & " tools=" & chosen.Count.ToString() & " edits=" & edits.ToString())
            If findingOnly Then
                ' No draft acknowledgement, input clearing, context consumption
                ' or private evidence in the transcript and its saved copies.
                _mailFinding = finding
                Entry("user", finding.Caption)
                accepted = True
            Else
                ' Preserve the exact permitted input scope. Selection-only never archives the rest of this mail.
                If data.readOnlyMails IsNot Nothing Then
                    _mailText = MailChatSelection.Archive(data.readOnlyMails)
                ElseIf composing OrElse singleSource IsNot Nothing Then
                    _mailText = If(selectionOnly, selected,
                        System.String.Join(System.Environment.NewLine, New System.String() {data.subject, data.before & data.after, data.readOnlyThread}))
                Else
                    _mailText = ""
                End If
                If Not System.String.IsNullOrEmpty(_contextText) Then _fileText = _contextText
                Entry("user", instruction, version)
                accepted = True
                _input.Clear()
                _surface?.Post(New With {.wordSendFinished = version})
                If Not _keep.Checked Then
                    _historyAttached = False
                    _contextText = ""
                    _contextName = ""
                End If
            End If
            UpdateCommands()
            ' Same progress channel as Word. An old callback must never replace
            ' the next turn, an open review dialog, or a cancellation message.
            Dim liveTurn = _turnId
            Dim reportProgress As System.Action(Of System.String) =
                Sub(status)
                    If token.IsCancellationRequested OrElse System.String.IsNullOrWhiteSpace(status) Then Return
                    Try
                        Me.BeginInvoke(New System.Action(
                            Sub()
                                If _closing OrElse IsDisposed OrElse token.IsCancellationRequested OrElse
                                    _request IsNot sourceToken OrElse _turnId <> liveTurn OrElse _mailReviewer IsNot Nothing OrElse
                                    _finishedModelTurn = liveTurn Then Return
                                _status.Text = "Inky: " & status
                                _surface?.RefreshView()
                            End Sub))
                    Catch ex As System.InvalidOperationException
                        System.Diagnostics.Trace.WriteLine("MailChat.Progress " & ex.GetType().Name)
                    End Try
                End Sub
            If agent Then
                files = New MailAgentFiles(_mailInputs.Files.ToArray(), _mailInputs.Folder)
                files.SkillNoticeSink = Global.SharedLibrary.SharedLibrary.InkyConversationHost.SkillNoticeSink(
                    Me, token, Sub(message)
                                   If Not _closing AndAlso _request Is sourceToken AndAlso _turnId = liveTurn AndAlso
                                       _finishedModelTurn <> liveTurn Then Entry("system", message)
                               End Sub)
            End If
            phase = "model"
            Dim raw = Await ThisAddIn.QueueMailTurn(Function() app.RunMailChatAsync(instruction, payload, model, agent, showLog, memory, files, token, chosen, reportProgress, findingOnly, followUp), token)
            Await ThisAddIn.AutoUiThread()
            token.ThrowIfCancellationRequested()
            If _closing OrElse _request IsNot sourceToken Then Return
            _finishedModelTurn = liveTurn
            _status.Text = ""
            _surface?.RefreshView()
            If findingOnly Then
                phase = "discussion"
                Entry("assistant", finding.Answer(raw))
                Return
            End If
            ' Only verified outputs from the completed run are staged. A malformed
            ' closing message must never discard them or authorise a mail edit.
            If files IsNot Nothing AndAlso files.HasResults Then
                Await System.Threading.Tasks.Task.Run(Sub() files.Deliver(), token)
                Await ThisAddIn.AutoUiThread()
                If _closing OrElse _request IsNot sourceToken Then Return
                token.ThrowIfCancellationRequested()
            End If
            phase = "decode"
            ' Tolerate a bare mode notice from a model that omitted the JSON
            ' wrapper. This route only displays a reply, never an action.
            Dim modeNotice As System.String = Nothing
            If Not agent AndAlso InkyChatCapability.TryNotice(raw, _agentName <> "", modeNotice) Then
                Entry("assistant", modeNotice)
                Return
            End If
            Dim plan As MailChatPlan
            Try
                If followUp Then _mailFinding.CheckReply(raw)
                plan = MailChatPlan.Decode(raw, rights, composing AndAlso target.HasSelection)
                If followUp Then
                    _mailFinding.CheckReply(plan.Message)
                    _mailFinding.CheckReply(plan.Text)
                    _mailFinding.CheckReply(plan.Subject)
                    _mailFinding.CheckReply(plan.Title)
                    _mailFinding.CheckReply(plan.MemoryBlock)
                End If
            Catch ex As System.Exception When TypeOf ex Is System.IO.InvalidDataException OrElse TypeOf ex Is Newtonsoft.Json.JsonException OrElse
                                             TypeOf ex Is System.UnauthorizedAccessException OrElse TypeOf ex Is MailLayoutException
                Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("OUTLOOK_CHAT_DECODE", "turn=" & liveTurn & " error=" & ex.GetType().Name)
                If files IsNot Nothing AndAlso files.Output <> "" Then
                    Throw New MailFileException("Open Settings > Agents > Agent files > Open output folder for the verified files. The final reply could not be read. The mail is unchanged.")
                End If
                Throw
            End Try
            If Not agent AndAlso
                (InkyChatCapability.TryNotice(plan.Message, _agentName <> "", modeNotice) OrElse
                 InkyChatCapability.TryNotice(plan.Text, _agentName <> "", modeNotice)) Then
                Entry("assistant", modeNotice)
                Return
            End If
            If plan.Kind = "document" Then
                If Not rights.AllowDocument OrElse (composing AndAlso Not _allow.Checked) Then Throw New MailFileException("No document was created. Check the edit permission for this draft.")
                ' Work exclusively from the captured text, even when the active mail changes.
                If files Is Nothing Then files = New MailAgentFiles(New System.String() {}, "")
                Dim outputFiles = files
                Await System.Threading.Tasks.Task.Run(
                    Sub()
                        If Not agent Then outputFiles.Prepare(token)
                        outputFiles.CreateDocument(plan.Title, plan.Text, token)
                        token.ThrowIfCancellationRequested()
                        outputFiles.Deliver()
                    End Sub, token)
                Await ThisAddIn.AutoUiThread()
                If _closing OrElse _request IsNot sourceToken Then Return
                token.ThrowIfCancellationRequested()
            End If
            If memory AndAlso _memory.Checked AndAlso My.Settings.MailChatMemory AndAlso plan.MemoryBlock <> "" Then
                Global.SharedLibrary.SharedLibrary.SharedMethods.ProcessInkyMemoryResponse(plan.MemoryBlock, ThisAddIn._context.INI_InkyMemoryCap)
            End If
            If plan.Kind = "answer" OrElse plan.Kind = "document" Then
                Entry("assistant", plan.AssistantText(selected))
                Return
            End If
            phase = "scope"
            ' The final paragraph mark is structural. Never delete it or move
            ' the insertion just because an editor exposes the mark as selected.
            If plan.Kind = "selection" AndAlso Not selectionOnly AndAlso target IsNot Nothing AndAlso target.HasCursor AndAlso
               Not target.HasSelection AndAlso (selected = "" OrElse selected = Microsoft.VisualBasic.vbCr) Then plan.Kind = "insert"
            proposed = If(plan.Subject = "", "", plan.Subject & System.Environment.NewLine) & plan.Text
            If Not rights.Allows(plan.Kind) OrElse (composing AndAlso Not _allow.Checked) Then Throw New System.UnauthorizedAccessException()
            If composing AndAlso (plan.Kind = "insert" OrElse plan.Kind = "selection") AndAlso target.InsertionIssue <> "" Then
                Throw New MailLayoutException(target.InsertionIssue)
            End If
            phase = "editor"
            Dim needsWindow = reviewChanges OrElse Not composing OrElse plan.Kind = "new" OrElse plan.Kind = "reply" OrElse plan.Kind = "forward"
            ' A model call, review dialog or drained keystroke can all leave
            ' focus in another control. Release only this turn's admission.
            ' Resume on the UI thread and validate the original snapshot again.
            Dim waitForMail As System.Func(Of System.Threading.Tasks.Task) =
                Async Function()
                    app.ExitMailTurn(admission)
                    admission = Nothing
                    _status.Text = If(composing, "Return to the message body or Inky Chat to continue.", "Return to the original mail window to continue.")
                    UpdateCommands()
                    Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("OUTLOOK_CHAT_WAIT", "turn=" & _turnId & " interactive=" & needsWindow.ToString())
                    Do
                        Await System.Threading.Tasks.Task.Delay(350, token)
                        Await ThisAddIn.AutoUiThread()
                        token.ThrowIfCancellationRequested()
                        If _closing OrElse _request IsNot sourceToken OrElse Not Showing OrElse
                            (composing AndAlso Not _allow.Checked) Then Throw New System.OperationCanceledException()
                        If composing AndAlso Not Review.MailSessionOpen() Then Throw New System.InvalidOperationException("Original mail editor closed.")
                        If composing AndAlso Not Review.MailOwnsInput() Then Continue Do
                        If Not MailWindowActive() Then Continue Do
                        admission = app.TryEnterMailTurn(busy)
                        If admission IsNot Nothing Then Exit Do
                    Loop
                    _status.Text = ""
                End Function
            If Not MailActionReady(needsWindow) Then
                Await waitForMail()
                Await ThisAddIn.AutoUiThread()
                token.ThrowIfCancellationRequested()
                If _closing OrElse _request IsNot sourceToken Then Return
                If Not CurrentSource(afterRequest:=True) Then Throw New System.InvalidOperationException()
            End If
            phase = "scope"
            If plan.Layout IsNot Nothing Then
                If composing AndAlso plan.Kind <> "new" AndAlso Not Review.ChatRichText() AndAlso plan.Layout.Faces.Count > 0 Then
                    Throw New MailLayoutException("Plain text mail cannot store word formatting. Switch this message to HTML or Rich Text first.")
                End If
                plan.Layout.Bind(plan, target, selected, listContext, selectionOnly)
                proposed = plan.Layout.Display(plan.Text)
            End If
            If reviewChanges Then
                phase = "review"
                If composing AndAlso Not Review.SameChatDraft(target) Then Throw New System.InvalidOperationException()
                If Not ReviewMailChange(plan, target, selected, token) Then Return
                token.ThrowIfCancellationRequested()
                If MailInputProtected() Then
                    Await waitForMail()
                    Await ThisAddIn.AutoUiThread()
                    token.ThrowIfCancellationRequested()
                    If _closing OrElse _request IsNot sourceToken Then Return
                End If
                If _closing OrElse Not Showing OrElse Not _allow.Checked OrElse _request IsNot sourceToken OrElse Not CurrentSource(afterRequest:=True) Then Throw New System.InvalidOperationException()
            End If
            If composing AndAlso plan.Layout IsNot Nothing AndAlso plan.Layout.Rows.Count > 0 AndAlso
                plan.Kind <> "new" AndAlso plan.Kind <> "insert" AndAlso
                (Not Review.SameChatDraft(target) OrElse Not Review.SameLists(target, selectionOnly, listContext)) Then
                Throw New MailLayoutException("The list structure changed or could not be read. Select the paragraphs again.")
            End If
            If composing AndAlso edits AndAlso (plan.Kind = "selection" OrElse plan.Kind = "replace" OrElse plan.Kind = "rewrite") Then
                phase = "inline-formatting"
                Try
                    Review.CaptureInlineFormats(target, plan)
                    If plan.InlineFormats IsNot Nothing AndAlso plan.InlineFormats.Required Then
                        _status.Text = "Matching formatting…"
                        _surface?.RefreshView()
                        Dim evidence = plan.InlineFormats.Payload()
                        Dim mapping = Await ThisAddIn.QueueMailTurn(
                            Function() app.RunMailChatAsync("", evidence, model, agent, False, False, Nothing, token, Nothing, Nothing, alignFormats:=True), token)
                        Await ThisAddIn.AutoUiThread()
                        token.ThrowIfCancellationRequested()
                        If _closing OrElse _request IsNot sourceToken Then Return
                        plan.InlineFormats.Bind(mapping)
                        _status.Text = ""
                        If MailInputProtected() Then
                            Await waitForMail()
                            Await ThisAddIn.AutoUiThread()
                            token.ThrowIfCancellationRequested()
                            If _closing OrElse _request IsNot sourceToken Then Return
                        End If
                        If Not _allow.Checked OrElse Not CurrentSource(afterRequest:=True) OrElse Not Review.SameChatDraft(target) Then
                            Throw New MailLayoutException(InkyChatFormatting.Stale)
                        End If
                    End If
                Catch ex As System.Exception When Not TypeOf ex Is System.OperationCanceledException AndAlso Not TypeOf ex Is MailLayoutException
                    Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("OUTLOOK_CHAT_ALIGNMENT", "turn=" & liveTurn & " " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
                    Throw New MailLayoutException(InkyChatFormatting.Unresolved)
                End Try
            End If
            phase = "commit-" & plan.Kind
            If composing AndAlso (plan.Kind = "insert" OrElse plan.Kind = "selection") Then
                ' A queued keystroke is not evidence that the target moved. Give Office
                ' a bounded opportunity to drain its queue, then revalidate the ORIGINAL
                ' snapshot. Never move the target and never repeat a write.
                For waitIndex As System.Int32 = 0 To 6
                    If Not Review.ChatInputBusy() Then Exit For
                    If waitIndex = 6 Then Throw New MailLayoutException("Outlook is still processing input. Wait briefly and try again.")
                    Await System.Threading.Tasks.Task.Delay(40, token)
                    Await ThisAddIn.AutoUiThread()
                    token.ThrowIfCancellationRequested()
                    If MailInputProtected() Then
                        Await waitForMail()
                        Await ThisAddIn.AutoUiThread()
                        token.ThrowIfCancellationRequested()
                        If _closing OrElse _request IsNot sourceToken Then Return
                    End If
                    If _closing OrElse _request IsNot sourceToken OrElse Not _allow.Checked OrElse Not CurrentSource(afterRequest:=True) Then Throw New System.InvalidOperationException()
                Next
            End If
            Dim ok As System.Boolean
            Select Case plan.Kind
                Case "new", "reply", "forward"
                    token.ThrowIfCancellationRequested()
                    If composing Then
                        If Not _allow.Checked OrElse Not Review.SameChatDraft(target) Then Throw New System.InvalidOperationException()
                    Else
                        If reading IsNot _readMails OrElse Not CurrentSource(afterRequest:=True) Then Throw New System.InvalidOperationException()
                        If singleSource IsNot Nothing AndAlso (Not System.String.Equals(If(singleSource.Body, ""), thread, System.StringComparison.Ordinal) OrElse
                            Not System.String.Equals(If(singleSource.Subject, ""), subject, System.StringComparison.Ordinal)) Then Throw New System.InvalidOperationException()
                    End If
                    ' A new draft never needs a source. Reply and forward only receive the pinned, single item.
                    ok = app.OpenChatDraft(If(plan.Kind = "new", Nothing, singleSource), plan, token, attempted)
                Case Else
                    If Not composing OrElse Not edits OrElse Not _allow.Checked Then Throw New System.UnauthorizedAccessException()
                    ok = Review.CommitChat(target, plan, token, attempted)
            End Select
            If Not ok Then Throw New System.InvalidOperationException()
            Entry("assistant", plan.AssistantText(selected))
            If plan.ListAsText Then Entry("system", "Outlook could not create a native list. The list was inserted once with visible markers and indentation.")
        Catch ex As MailFileException
            If Not _closing Then Entry("error", ex.Message)
        Catch ex As MailLayoutException
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("OUTLOOK_CHAT_FORMAT", "turn=" & _turnId & " attempted=" & attempted.ToString() & " " & ex.Message)
            If Not _closing Then Entry("error", ex.Message & If(attempted, " Check the open draft before retrying.", " No changes were made."))
        Catch ex As System.OperationCanceledException
            If Not _closing Then Entry("error", If(attempted, "Check the draft before retrying.", "Cancelled. No changes were made."))
        Catch ex As System.Exception
            Dim diagnostic = "turn=" & _turnId & " phase=" & phase & " accepted=" & accepted.ToString() & " writeAttempt=" & attempted.ToString() &
                " error=" & ex.GetType().Name & " hresult=" & ex.HResult.ToString("X8")
            System.Diagnostics.Trace.WriteLine("MailChat.Turn " & diagnostic)
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("OUTLOOK_CHAT_TURN", diagnostic)
            If _closing OrElse IsDisposed Then Return
            Dim message = If(Not accepted, preflight, If(attempted,
                "Outlook could not verify the result. Check the open draft before trying again.",
                If(proposed <> "", "The target changed, is protected or is not unique. No edit was applied.",
                   "No usable response. Check the model or retry with a more specific request. No changes were made.")))
            If accepted AndAlso Not attempted AndAlso TypeOf ex Is System.UnauthorizedAccessException AndAlso Review Is Nothing Then
                message = "Open an editable draft to change a message, or ask for a separate new draft. To reply or forward, select exactly one received message."
            ElseIf accepted AndAlso findingOnly Then
                message = "Inky could not discuss this finding. Retry from Inky Auto. The mail is unchanged."
            ElseIf accepted AndAlso Not attempted AndAlso proposed = "" AndAlso _agent.Checked Then
                Select Case ex.Message
                    Case "Agent busy."
                        message = "Another agent is running. Wait for it to finish and retry."
                    Case "Agent model unavailable."
                        message = "No agent model is available. Choose a model that supports agents or switch off Agentic Mode."
                    Case "Incomplete mail agent result.", "Empty mail agent result."
                        message = "The agent did not complete the request. No files or mail edits were confirmed. Enable Show log and retry."
                    Case Else
                        message = "No usable response from the agent. The mail is unchanged. Enable Show log and retry."
                End Select
            End If
            If Not attempted AndAlso proposed <> "" AndAlso phase = "editor" Then
                message = "Outlook could not verify the original mail and editor. Check that the same draft is still open and editable. No edit was applied."
            End If
            If Not attempted AndAlso proposed <> "" AndAlso phase = "commit-insert" Then
                Dim detail = If(target?.Problem, "")
                If detail = "" Then detail = "Outlook could not prepare the insertion. Click in an editable paragraph and try again."
                message = detail & " No edit was applied."
            End If
            If proposed <> "" Then message &= System.Environment.NewLine & proposed
            Entry("error", message)
        Finally
            If admission IsNot Nothing Then app.ExitMailTurn(admission)
            If files IsNot Nothing Then
                Dim cleanup = System.Threading.Tasks.Task.Run(Sub() files.Dispose())
            End If
            If sourceToken IsNot Nothing Then
                If _request Is sourceToken Then
                    _request = Nothing
                    _turnId = ""
                End If
                sourceToken.Dispose()
            End If
            If Not _closing AndAlso Not IsDisposed Then
                If files IsNot Nothing Then FinishAgentFiles(files)
                If Not accepted AndAlso Not findingOnly Then _surface?.Post(New With {.wordSendFinished = version})
                If _request Is Nothing Then _status.Text = ""
                If _selectionChangedDuringTurn AndAlso _request Is Nothing Then
                    _selectionChangedDuringTurn = False
                    ResetConversation()
                    If Not attempted Then Entry("system", "The mail selection changed. The previous request was cancelled.")
                End If
                UpdateCommands()
            End If
        End Try
    End Sub
End Class
