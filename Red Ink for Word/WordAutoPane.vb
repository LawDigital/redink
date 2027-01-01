' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: WordAutoPane.vb
' Purpose:
'   Render review settings, cards and previews for Word and Outlook editors.
' Architecture:
'   Share the UI and result lifecycle. Each application supplies its editor adapter.
' =============================================================================

Option Strict On
Option Explicit On
Option Infer On

Friend NotInheritable Class WordPaneButtons
    ' Exact foreground colour of Red_Ink_Logo_Large.png.
    Friend Shared ReadOnly Accent As System.Drawing.Color = System.Drawing.Color.FromArgb(185, 19, 18)

    Friend Shared Sub Style(button As System.Windows.Forms.Button)
        button.AutoSize = True
        button.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink
        button.Margin = New System.Windows.Forms.Padding(2)
        button.Padding = New System.Windows.Forms.Padding(5, 1, 5, 1)
        button.FlatStyle = System.Windows.Forms.FlatStyle.Standard
        button.UseVisualStyleBackColor = True
        button.ForeColor = If(System.Windows.Forms.SystemInformation.HighContrast,
            System.Drawing.SystemColors.ControlText, System.Drawing.Color.Black)
    End Sub
End Class

Namespace My
    Partial Friend NotInheritable Class MySettings
        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("0")>
        Public Property InkyAutoWidth96 As System.Int32
            Get
                Return DirectCast(Me(NameOf(InkyAutoWidth96)), System.Int32)
            End Get
            Set(value As System.Int32)
                Me(NameOf(InkyAutoWidth96)) = value
            End Set
        End Property

        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute(WordAutoPane.IdleDefault)>
        Public Property InkyAutoIdleSeconds As System.Int32
            Get
                Return CInt(Me(NameOf(InkyAutoIdleSeconds)))
            End Get
            Set(value As System.Int32)
                Me(NameOf(InkyAutoIdleSeconds)) = value
            End Set
        End Property

        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute(WordAutoPane.ProofDefault)>
        Public Property InkyAutoProofSeconds As System.Int32
            Get
                Return CInt(Me(NameOf(InkyAutoProofSeconds)))
            End Get
            Set(value As System.Int32)
                Me(NameOf(InkyAutoProofSeconds)) = value
            End Set
        End Property

        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute(WordAutoPane.ContentDefault)>
        Public Property InkyAutoContentSeconds As System.Int32
            Get
                Return CInt(Me(NameOf(InkyAutoContentSeconds)))
            End Get
            Set(value As System.Int32)
                Me(NameOf(InkyAutoContentSeconds)) = value
            End Set
        End Property

    End Class
End Namespace

' Use a separate native host so undocking or hiding Chat never disposes Auto.
Public NotInheritable Class WordAutoHost
    Inherits System.Windows.Forms.UserControl
End Class

' One tab width per Office window, stored in logical pixels. A window entry
' owns no controls or COM objects. Each pane keeps its own parallel width.
Friend NotInheritable Class InkyPaneColumn
    Implements System.IDisposable

    Private NotInheritable Class WindowSize
        Friend Width96 As System.Int32
        Friend Fitting As System.Boolean
    End Class

    Private Shared ReadOnly Windows As New System.Runtime.CompilerServices.ConditionalWeakTable(Of System.Object, WindowSize)()
    Private Const Default96 As System.Int32 = 360
    Private ReadOnly _window As WindowSize
    Private ReadOnly _host As System.Windows.Forms.Control
    Private ReadOnly _pane As Microsoft.Office.Tools.CustomTaskPane
    Private ReadOnly _paired As System.Windows.Forms.CheckBox
    Private ReadOnly _isReview As System.Boolean
    Private ReadOnly _save As New System.Windows.Forms.Timer With {.Interval = 500}
    Private _own96 As System.Int32
    Private _pixels As System.Int32
    Private _dpi As System.Int32
    Private _disposed As System.Boolean

    Friend Sub New(owner As System.Object, host As System.Windows.Forms.Control, pane As Microsoft.Office.Tools.CustomTaskPane,
                   paired As System.Windows.Forms.CheckBox, review As System.Boolean)
        _window = Windows.GetValue(owner, Function(key) New WindowSize())
        _host = host
        _pane = pane
        _paired = paired
        _isReview = review
        AddHandler _host.SizeChanged, AddressOf Resized
        AddHandler _host.Disposed, AddressOf Release
        AddHandler _save.Tick, AddressOf SaveTick
    End Sub

    Private Function IsColumn() As System.Boolean
        Dim dock = _pane.DockPosition
        Return dock = Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionRight OrElse
            dock = Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionLeft
    End Function

    Friend Sub ShowPane()
        If _pane.Visible AndAlso _pixels > 0 Then Return
        Dim previous = _window.Fitting
        _window.Fitting = True
        Try
            _pane.Visible = True
            Restore()
        Finally
            _window.Fitting = previous
        End Try
    End Sub

    Friend Sub Restore()
        Dim previous = _window.Fitting
        _window.Fitting = True
        Try
            If _disposed OrElse Not IsColumn() OrElse Not _pane.Visible Then Return
            If _window.Width96 <= 0 Then
                Dim stored As System.Int32 = My.Settings.InkyAutoWidth96
                _window.Width96 = If(stored >= 80, System.Math.Min(8192, stored), Default96)
            End If
            Dim logical = If(_paired.Checked AndAlso _own96 > 0, _own96, _window.Width96)
            _dpi = System.Math.Max(1, _host.DeviceDpi)
            Dim screenWidth = System.Windows.Forms.Screen.FromControl(_host).WorkingArea.Width
            Dim width = CInt(logical * (_dpi / 96.0R))
            If width > screenWidth * 2 \ 3 Then width = screenWidth \ 2
            If _pane.Width <> width Then _pane.Width = width
            _pixels = _pane.Width
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("Inky.Column.Restore " & ex.HResult.ToString("X8"))
        Finally
            _window.Fitting = previous
        End Try
    End Sub

    ' On leaving parallel mode the pane containing the clicked switch wins.
    Friend Sub UseCurrentWidth()
        If _disposed OrElse _window.Fitting Then Return
        Try
            If Not _pane.Visible OrElse Not IsColumn() Then Return
            _pixels = _pane.Width
            _dpi = _host.DeviceDpi
            If _dpi <= 0 OrElse _pixels < 80 Then Return
            Dim logical = CInt(_pixels * 96.0R / _dpi)
            If _paired.Checked Then
                _own96 = logical
                If Not _isReview Then Return
            Else
                _window.Width96 = logical
            End If
            If My.Settings.InkyAutoWidth96 = logical Then Return
            ' Publish now, coalesce disk writes. A delayed timer must never
            ' restore the previous tab's value after a rapid tab switch.
            My.Settings.InkyAutoWidth96 = logical
            _save.Stop()
            _save.Start()
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("Inky.Column.Width " & ex.HResult.ToString("X8"))
        End Try
    End Sub

    Private Sub Resized(sender As System.Object, e As System.EventArgs)
        If _disposed OrElse _window.Fitting OrElse _pixels <= 0 OrElse Not _host.Visible Then Return
        Try
            If Not _pane.Visible OrElse Not IsColumn() Then Return
            If _dpi <> _host.DeviceDpi Then
                _dpi = _host.DeviceDpi
                _pixels = _pane.Width
            ElseIf _pixels <> _pane.Width Then
                UseCurrentWidth()
            End If
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("Inky.Column.Resize " & ex.HResult.ToString("X8"))
        End Try
    End Sub

    Private Sub SaveTick(sender As System.Object, e As System.EventArgs)
        Flush()
    End Sub

    Friend Sub Flush()
        If _disposed OrElse Not _save.Enabled Then Return
        _save.Stop()
        Try
            My.Settings.Save()
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("Inky.Column.Save " & ex.GetType().Name)
        End Try
    End Sub

    Private Sub Release(sender As System.Object, e As System.EventArgs)
        Dispose()
    End Sub

    Public Sub Dispose() Implements System.IDisposable.Dispose
        If _disposed Then Return
        Flush()
        _disposed = True
        RemoveHandler _host.SizeChanged, AddressOf Resized
        RemoveHandler _host.Disposed, AddressOf Release
        RemoveHandler _save.Tick, AddressOf SaveTick
        _save.Dispose()
    End Sub
End Class

Partial Friend NotInheritable Class WordAutoPane
    Inherits System.Windows.Forms.UserControl

    ' The user settings provider stores the existing Boolean choices as
    ' "True"/"False". An empty string keeps an untouched key inheriting the
    ' current INI default even when another setting causes a profile save.
    Private Shared Function ReviewPreference(stored As System.String, inherited As System.Boolean) As System.Boolean
        If System.String.IsNullOrWhiteSpace(stored) Then Return inherited
        Dim choice As System.Boolean
        If System.Boolean.TryParse(stored, choice) Then Return choice
        System.Diagnostics.Trace.WriteLine("InkyAuto.Preference: invalid saved choice. Automatic review remains off.")
        Return False
    End Function

    ' Outlook can display a compose pane before its Word editor exists.
    ' Word supplies its document in the constructor as before.
    Private _reviewDocument As Microsoft.Office.Interop.Word.Document
    Friend ReadOnly Property Document As Microsoft.Office.Interop.Word.Document
        Get
            Return _reviewDocument
        End Get
    End Property
    Private _window As Microsoft.Office.Interop.Word.Window
    Private _hwnd As System.IntPtr
    Private _pane As Microsoft.Office.Tools.CustomTaskPane
    Private _host As WordAutoHost
    ' A host may move this same control into a modeless window. Keep the
    ' document binding and the review clocks independent of pane visibility.
    Private _reviewWindow As System.Windows.Forms.Form
    Private _movingReview As System.Boolean
    Private _closing As System.Boolean
    Private _configuring As System.Boolean
    Private _accepted As System.Boolean
    Private _pauseUntil As System.DateTime
    Private ReadOnly _viewClock As New System.Windows.Forms.Timer() With {.Interval = 120}
    Private ReadOnly _clock As New System.Windows.Forms.Timer() With {.Interval = 350}
    Private ReadOnly _layout As New System.Windows.Forms.TableLayoutPanel() With {.ColumnCount = 1, .RowCount = 3, .Dock = System.Windows.Forms.DockStyle.Fill}
    Private _summaryTile As System.Windows.Forms.Panel
    Private ReadOnly _cards As New HintList() With {.Dock = System.Windows.Forms.DockStyle.Fill,
        .FlowDirection = System.Windows.Forms.FlowDirection.TopDown, .WrapContents = False, .AutoScroll = True}
    Private ReadOnly _options As New HintList() With {.Dock = System.Windows.Forms.DockStyle.Fill,
        .FlowDirection = System.Windows.Forms.FlowDirection.TopDown, .WrapContents = False, .AutoScroll = True, .Visible = False}
    Private ReadOnly _on As System.Windows.Forms.CheckBox = Check("On", False)
    Private ReadOnly _track As System.Windows.Forms.CheckBox = Check("Track changes", True)
    Private ReadOnly _content As System.Windows.Forms.CheckBox = Check("Content review", True)
    Private ReadOnly _rest As System.Windows.Forms.CheckBox = Check("Full document", True)
    Private ReadOnly _idleDelay As New System.Windows.Forms.NumericUpDown With {
        .Minimum = 0D, .Maximum = 300D, .Value = CInt(IdleDefault), .Increment = 1D, .Width = 84, .DecimalPlaces = 0}
    Private Shared _idleSeconds As System.Int32 = CInt(IdleDefault)
    Private _initialIdleDelay As System.Int32
    Private ReadOnly _proofDelay As System.Windows.Forms.NumericUpDown = IntervalInput(CInt(ProofDefault))
    Private ReadOnly _contentDelay As System.Windows.Forms.NumericUpDown = IntervalInput(CInt(ContentDefault))
    Private Shared _proofSeconds As System.Int32 = CInt(ProofDefault)
    Private Shared _contentSeconds As System.Int32 = CInt(ContentDefault)
    Private Shared _loadedIntervals As System.Boolean
    Private _initialProofDelay As System.Int32
    Private _initialContentDelay As System.Int32
    Private ReadOnly _types As New System.Collections.Generic.List(Of System.Windows.Forms.CheckBox)()
    Private ReadOnly _goal As New System.Windows.Forms.TextBox With {.Multiline = True, .MaxLength = 800,
        .Height = 64, .ScrollBars = System.Windows.Forms.ScrollBars.Vertical, .AccessibleName = "Writing goal for this session"}
    Private _savedGoal As System.String
    Private ReadOnly _guidance As New System.Windows.Forms.TextBox() With {.Multiline = True, .MaxLength = 1440,
        .Height = 96, .ScrollBars = System.Windows.Forms.ScrollBars.Vertical, .AccessibleName = "Review questions, perspective and exclusions"}
    Private ReadOnly _hintCount As System.Windows.Forms.Label = Caption("")
    Private ReadOnly _status As New System.Windows.Forms.LinkLabel With {
        .AutoSize = True, .UseMnemonic = False, .TabStop = False, .LinkArea = New System.Windows.Forms.LinkArea(0, 0)}
    Private ReadOnly _openNote As System.Windows.Forms.Label = Caption("")
    Private ReadOnly _showOpen As System.Windows.Forms.Button = ActionButton("Show", Sub(sender, e) QueuePassage("showPassage"))
    Private ReadOnly _openPrev As System.Windows.Forms.Button = ActionButton("‹", Sub(sender, e) QueuePassage("previousPassage"))
    Private ReadOnly _openNext As System.Windows.Forms.Button = ActionButton("›", Sub(sender, e) QueuePassage("nextPassage"))
    Private ReadOnly _retryOpen As System.Windows.Forms.Button = ActionButton("Retry", Sub(sender, e) QueuePassage("retryPassage"))
    Private ReadOnly _retryGroup As System.Windows.Forms.Button = ActionButton("Retry all open", Sub(sender, e) QueuePassage("retryOpen"))
    Private ReadOnly _closeOpen As System.Windows.Forms.Button = ActionButton("×", Sub(sender, e) QueuePassage("closePassage"))
    Private _openLinkStamp As System.String

    Private Sub ConfigurePassages(header As System.Windows.Forms.FlowLayoutPanel)
        If Not System.Windows.Forms.SystemInformation.HighContrast Then _status.LinkColor = WordPaneButtons.Accent
        _openPrev.AccessibleName = "Previous open check"
        _openNext.AccessibleName = "Next open check"
        _closeOpen.AccessibleName = "Close details"
        _clearTip.SetToolTip(_openPrev, _openPrev.AccessibleName)
        _clearTip.SetToolTip(_openNext, _openNext.AccessibleName)
        _clearTip.SetToolTip(_closeOpen, _closeOpen.AccessibleName)
        _clearTip.SetToolTip(_retryOpen, "Retry this check for the selected passage")
        _clearTip.SetToolTip(_retryGroup, "Retry only the open checks")
        header.SetFlowBreak(_status, True)
        header.Controls.AddRange(New System.Windows.Forms.Control() {_openNote, _openPrev, _openNext, _showOpen, _retryOpen, _retryGroup, _closeOpen})
        header.SetFlowBreak(_openNote, True)
        AddHandler _status.LinkClicked, Sub(sender, e) QueuePassage(CStr(e.Link.LinkData))
        AddHandler _status.TextChanged, Sub(sender, e) RefreshPassageLinks()
        RefreshPassageLinks()
    End Sub

    Private Sub UpdateProgressTip()
        Dim detail As System.String = If(HasProgressCaption(), _progressDetail, _status.Text)
        If _status.TabStop Then detail &= System.Environment.NewLine & "Select an underlined count to show the open passages"
        If _status.AccessibleDescription = detail Then Return
        _status.AccessibleDescription = detail
        _clearTip.SetToolTip(_status, detail)
    End Sub

    Private Sub RefreshPassageLinks()
        If _closing OrElse IsDisposed Then Return
        Dim stamp = _openVersion.ToString() & "|" & _status.Text & "|" & _openProof & "|" & _openContent
        If _openLinkStamp <> stamp Then
            _openLinkStamp = stamp
            _status.Links.Clear()
            If Not System.Windows.Forms.SystemInformation.HighContrast Then
                _status.LinkColor = If(CheckFailedIn(False) OrElse CheckFailedIn(True), WordPaneButtons.Accent, System.Drawing.Color.FromArgb(48, 84, 119))
            End If
            For Each labelText As System.String In {_openProof, _openContent}
                If labelText = "" Then Continue For
                Dim at = _status.Text.IndexOf(labelText, System.StringComparison.Ordinal)
                If at >= 0 Then _status.Links.Add(at, labelText.Length, If(labelText = _openProof, "showSpelling", "showContent"))
            Next
            _status.TabStop = _status.Links.Count > 0
            UpdateProgressTip()
            Dim expanded = _openIndex >= 0 AndAlso _status.TabStop
            _openNote.Text = If(expanded, OpenCheckText(), "")
            _openNote.Visible = expanded
            _showOpen.Visible = expanded
            _openPrev.Visible = expanded AndAlso _openChecks.Length > 1
            _openNext.Visible = expanded AndAlso _openChecks.Length > 1
            _closeOpen.Visible = expanded
        End If
        _retryOpen.Enabled = CanRetryChecks(False)
        _retryGroup.Enabled = CanRetryChecks(True)
        _retryOpen.Visible = _openIndex >= 0 AndAlso _status.TabStop AndAlso _retryOpen.Enabled
        _retryGroup.Visible = _retryOpen.Visible AndAlso _openChecks.Length > 1 AndAlso _retryGroup.Enabled
    End Sub

    Private Sub QueuePassage(key As System.String, Optional expected As System.Int64 = -1)
        If _cardPending OrElse _closing OrElse _acting OrElse IsDisposed OrElse Not IsHandleCreated Then Return
        Dim version = If(expected < 0, _openVersion, expected)
        _cardPending = True
        Me.BeginInvoke(New System.Action(
            Sub()
                _cardPending = False
                If IsDisposed OrElse _closing OrElse Not Me.Visible Then Return
                Try
                    PassageCommand(key, version)
                    RefreshPassageLinks()
                    If _reviewView IsNot Nothing Then _reviewView.RefreshView()
                Catch ex As System.Exception
                    ReviewTrace("Passage action unavailable " & ex.GetType().Name)
                    _status.Text = "Could not open this passage. Please try again."
                End Try
            End Sub))
    End Sub
    Private ReadOnly _models As System.Windows.Forms.Label = Caption("")
    Private ReadOnly _all As System.Windows.Forms.Button = ActionButton("Accept all spelling and grammar", AddressOf ApplyAll)
    Private _shownSpelling As AutoSuggestion() = System.Array.Empty(Of AutoSuggestion)()
    Private _spellingRevision As System.Int64
    Private ReadOnly _clearHints As System.Windows.Forms.Button = ActionButton(Microsoft.VisualBasic.ChrW(&HE74D).ToString(), AddressOf ClearHintsClick)
    Private ReadOnly _clearFont As New System.Drawing.Font("Segoe MDL2 Assets", 11.0F, System.Drawing.FontStyle.Regular)
    Private ReadOnly _clearTip As New System.Windows.Forms.ToolTip()
    Private Const CardBatch As System.Int32 = 24
    Private _cardLimit As System.Int32 = CardBatch
    Private ReadOnly _moreHints As System.Windows.Forms.Button = ActionButton("Show more", AddressOf MoreHintsClick)
    Private ReadOnly _reviewAll As System.Windows.Forms.Button = ActionButton("Review all", AddressOf ReviewAllClick)
    Private ReadOnly _pause As System.Windows.Forms.Button = ActionButton("Pause", AddressOf TogglePause)
    Private ReadOnly _settings As System.Windows.Forms.Button = ActionButton("Settings", AddressOf QueueOptions)
    Private ReadOnly _resetIgnored As System.Windows.Forms.Button = ActionButton("Reset ignored", AddressOf ResetIgnored)
    Private _noticeText As System.String = ""
    Private _noticeIsConfirmation As System.Boolean
    Private Property _notice As System.String
        Get
            Return _noticeText
        End Get
        Set(value As System.String)
            _noticeText = value
            _noticeIsConfirmation = False
        End Set
    End Property

    Private Sub ReportApplied(done As System.Int32, requested As System.Int32, suffix As System.String)
        _notice = "Applied: " & done.ToString() & ". " & suffix
        _noticeIsConfirmation = done > 0 AndAlso done = requested AndAlso suffix.Length = 0
        If Not _noticeIsConfirmation Then
            Dim reason = If(suffix.Length > 0, suffix, "The review context changed. Check the current suggestion.")
            Dim summary = If(done = 0, "No correction confirmed. ", done.ToString() & " of " & requested.ToString() & " corrections confirmed. ")
            ReviewTrace("Apply " & done.ToString() & "/" & requested.ToString() & " " & reason)
            ReportCardIssue(summary & reason)
        Else
            ReportCardIssue("")
        End If
    End Sub
    ' Only the presentation queue owns this low-priority WinForms timer.
    ' Never poll Office, the keyboard, the selection or a worker from it.
    Private Const CardInterval As System.Int32 = 35
    Private ReadOnly _cardClock As New System.Windows.Forms.Timer() With {.Interval = CardInterval}
    Private _cardHostShown As System.Boolean
    Private _cardsDirty As System.Boolean
    Private _cardFailures As System.Int32

    Private Sub RequestCardRefresh()
        If _closing OrElse IsDisposed Then Return
        _cardsDirty = True
        If Not _cardClock.Enabled Then ScheduleCards()
    End Sub

    Private Function CanDisplayCards() As System.Boolean
        Return _cardHostShown AndAlso Not _behindChat AndAlso Not _movingReview AndAlso Not _configuring AndAlso
            Not _closing AndAlso Not IsDisposed AndAlso Not Disposing AndAlso IsHandleCreated AndAlso Me.Visible
    End Function

    Private Sub CardVisibilityChanged(sender As System.Object, e As System.EventArgs)
        ScheduleCards()
    End Sub

    Private Sub ScheduleCards()
        If _closing OrElse IsDisposed Then Return
        _cardClock.Enabled = (_cardsDirty OrElse _followView) AndAlso CanDisplayCards()
    End Sub

    Private Sub CardTick(sender As System.Object, e As System.EventArgs)
        If Not CanDisplayCards() OrElse (Not _cardsDirty AndAlso Not _followView) Then
            If Not _closing AndAlso Not IsDisposed Then _cardClock.Stop()
            Return
        End If
        ' Native modal loops can pump timers. Finish the current mutation or
        ' button gesture first. Word typing and document selection are unrelated.
        If _inTick OrElse _acting OrElse CardInteraction() Then Return
        _inTick = True
        Try
            If _showActive OrElse System.DateTime.UtcNow < _freeze Then
                _followView = False
                _documentScrolled = False
            End If
            If Not _cardsDirty Then
                If Not _followView Then Return
                If _views.Count = _hints.Count AndAlso AlignCachedHint() Then Return
            End If
            _cardsDirty = False
            BuildCardBatch()
            If _cardFailures > 0 Then
                _cardFailures = 0
                _cardClock.Interval = CardInterval
            End If
        Catch ex As System.Exception
            If _closing OrElse IsDisposed Then Return
            _cardsDirty = True
            _cardFailures = System.Math.Min(5, _cardFailures + 1)
            _cardClock.Interval = 100 * (1 << _cardFailures)
            ReviewTrace("Card display retry " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
        Finally
            _inTick = False
            ScheduleCards()
        End Try
    End Sub

    Private Shared Function Check(title As System.String, value As System.Boolean) As System.Windows.Forms.CheckBox
        Return New System.Windows.Forms.CheckBox With {.AutoSize = True, .Text = title, .Checked = value, .UseMnemonic = False,
            .Margin = New System.Windows.Forms.Padding(4, 6, 4, 4)}
    End Function

    Private Shared Function Caption(value As System.String) As System.Windows.Forms.Label
        Return New System.Windows.Forms.Label With {.AutoSize = True, .Text = value, .UseMnemonic = False,
            .Margin = New System.Windows.Forms.Padding(5, 4, 5, 4)}
    End Function

    Private Shared Function ActionButton(title As System.String, handler As System.EventHandler) As System.Windows.Forms.Button
        Dim button As New HintButton With {.Text = title}
        WordPaneButtons.Style(button)
        AddHandler button.Click, handler
        Return button
    End Function

    Private Shared Function Row() As System.Windows.Forms.FlowLayoutPanel
        Return New System.Windows.Forms.FlowLayoutPanel With {.AutoSize = True, .AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink,
            .Dock = System.Windows.Forms.DockStyle.Fill, .Margin = System.Windows.Forms.Padding.Empty, .WrapContents = True}
    End Function

    Private Shared Function IntervalInput(seconds As System.Int32) As System.Windows.Forms.NumericUpDown
        Return New System.Windows.Forms.NumericUpDown With {.Minimum = 0D, .Maximum = 86400D, .Value = seconds,
            .Increment = 5D, .Width = 84, .DecimalPlaces = 0}
    End Function

    Private Shared Function IntervalRow(title As System.String, field As System.Windows.Forms.NumericUpDown) As System.Windows.Forms.FlowLayoutPanel
        Dim line = Row()
        line.Dock = System.Windows.Forms.DockStyle.None
        field.AccessibleName = title & " interval in seconds"
        line.Controls.Add(field)
        line.Controls.Add(Caption(title))
        Return line
    End Function

    Private _reviewColumn As InkyPaneColumn

    Private Shared Sub LoadIntervals()
        If _loadedIntervals Then Return
        Try
            _idleSeconds = System.Math.Max(0, System.Math.Min(300, My.Settings.InkyAutoIdleSeconds))
            _proofSeconds = System.Math.Max(0, System.Math.Min(86400, My.Settings.InkyAutoProofSeconds))
            _contentSeconds = System.Math.Max(0, System.Math.Min(86400, My.Settings.InkyAutoContentSeconds))
            _loadedIntervals = True
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("InkyAuto.LoadIntervals: " & ex.GetType().Name)
        End Try
    End Sub

    Private Function SaveIntervals() As System.Boolean
        Dim idle As System.Int32 = CInt(_idleDelay.Value)
        Dim proof As System.Int32 = CInt(_proofDelay.Value)
        Dim content As System.Int32 = CInt(_contentDelay.Value)
        If idle = _initialIdleDelay AndAlso proof = _initialProofDelay AndAlso content = _initialContentDelay Then Return True
        If idle = _initialIdleDelay Then idle = _idleSeconds
        If proof = _initialProofDelay Then proof = _proofSeconds
        If content = _initialContentDelay Then content = _contentSeconds
        Try
            My.Settings.InkyAutoIdleSeconds = idle
            My.Settings.InkyAutoProofSeconds = proof
            My.Settings.InkyAutoContentSeconds = content
            My.Settings.Save()
            _idleSeconds = idle
            _proofSeconds = proof
            _contentSeconds = content
            _loadedIntervals = True
            Return True
        Catch ex As System.Exception
            Try
                My.Settings.InkyAutoIdleSeconds = _idleSeconds
                My.Settings.InkyAutoProofSeconds = _proofSeconds
                My.Settings.InkyAutoContentSeconds = _contentSeconds
            Catch restoreError As System.Exception
                System.Diagnostics.Trace.WriteLine("InkyAuto.RestoreIntervals: " & restoreError.GetType().Name)
            End Try
            System.Diagnostics.Trace.WriteLine("InkyAuto.SaveIntervals: " & ex.GetType().Name)
            _status.Text = "Cannot save intervals. Check your user settings."
            Return False
        End Try
    End Function

    Friend Sub New(doc As Microsoft.Office.Interop.Word.Document)
        LoadIntervals()
        _reviewDocument = doc
        Me.Dock = System.Windows.Forms.DockStyle.Fill
        Me.Font = New System.Drawing.Font("Segoe UI", 9.0F)
        Me.Padding = New System.Windows.Forms.Padding(3)
        Me.AccessibleName = "Inky Auto"
        _layout.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100))
        For i As System.Int32 = 0 To 2
            _layout.RowStyles.Add(New System.Windows.Forms.RowStyle(If(i = 1, System.Windows.Forms.SizeType.Percent, System.Windows.Forms.SizeType.AutoSize), 100))
        Next
        Dim header = Row()
        _all.Visible = False
        _clearTip.SetToolTip(_all, "Accept all verified spelling and grammar corrections in the current review scope, including those below the visible cards. Punctuation, style and content stay unchanged.")
        _hintCount.Margin = New System.Windows.Forms.Padding(2, 7, 4, 2)
        _clearHints.AccessibleName = "Clear all hints"
        _clearHints.Font = _clearFont
        _clearHints.Enabled = False
        If Not System.Windows.Forms.SystemInformation.HighContrast Then _clearHints.ForeColor = WordPaneButtons.Accent
        _clearTip.SetToolTip(_clearHints, "Clear all Inky Auto hints for this text without changing the text")
        _moreHints.Visible = False
        header.Controls.AddRange(New System.Windows.Forms.Control() {_on, _hintCount, _moreHints, _clearHints, _reviewAll, _all, _status})
        Dim footer = Row()
        footer.Controls.AddRange(New System.Windows.Forms.Control() {_track, _rest, _pause, _settings})
        ConfigurePassages(header)
        _status.Margin = New System.Windows.Forms.Padding(2, 7, 2, 2)
        _layout.Controls.Add(header, 0, 0)
        Dim body As New System.Windows.Forms.Panel With {.Dock = System.Windows.Forms.DockStyle.Fill, .Margin = System.Windows.Forms.Padding.Empty}
        body.Controls.Add(_cards)
        body.Controls.Add(_options)
        _layout.Controls.Add(body, 0, 1)
        _layout.Controls.Add(footer, 0, 2)
        Me.Controls.Add(_layout)
        ConfigureHostOptions()
        _options.Controls.Add(Caption(If(_reviewExistingText,
            "Automatic checks wait for the typing pause, including the first check. Set 0 to check while typing. Review all starts immediately. Only relevant changes trigger an overall recheck. Saved hints use the retention period in Word Chat.",
            "Initial checks run while typing. Changes are checked locally first. Only relevant changes trigger a later overall review.")))
        _options.Controls.Add(IntervalRow("Typing pause (s, 0 = none)", _idleDelay))
        _options.Controls.Add(Caption("Minimum seconds between repeat scans (0 = no delay)"))
        _options.Controls.Add(IntervalRow("Scan for changed passages", _proofDelay))
        _options.Controls.Add(IntervalRow("Overall content review", _contentDelay))
        _options.Controls.Add(_content)
        _options.Controls.Add(Caption("Writing goal for this session (optional)"))
        _options.Controls.Add(_goal)
        For Each labelText As System.String In {"Contradictions", "Arguments and counterarguments", "Logic and missing steps", "Reading flow", "Clarity and tone", "Risks", "Improve sentence wording", "Substantive improvements", "Additional aspects"}
            Dim enabledCheck = Check(labelText, True)
            _types.Add(enabledCheck)
            _options.Controls.Add(enabledCheck)
        Next
        _options.Controls.Add(Caption("Questions, perspective or exclusions"))
        _options.Controls.Add(_guidance)
        _options.Controls.Add(_models)
        _options.Controls.Add(_resetIgnored)
        _pause.Enabled = False
        _reviewAll.Enabled = False
        AddHandler _rest.CheckedChanged, AddressOf RefreshFullReview
        AddHandler _pause.EnabledChanged, AddressOf RefreshFullReview
        AddHandler _pause.TextChanged, AddressOf RefreshFullReview
        AddHandler _clock.Tick, AddressOf RefreshFullReview
        AddHandler _clock.Tick, AddressOf Tick
        AddHandler _cardClock.Tick, AddressOf CardTick
        AddHandler Me.VisibleChanged, AddressOf CardVisibilityChanged
        AddHandler Me.HandleCreated, AddressOf CardVisibilityChanged
        AddHandler _viewClock.Tick, AddressOf ViewTick
        AddHandler _on.CheckedChanged, AddressOf ToggleReview
        AddHandler _rest.CheckedChanged, AddressOf ScopeChanged
        AddHandler Me.DpiChangedAfterParent, AddressOf FitCards
        AddHandler _cards.ClientSizeChanged, AddressOf FitCards
        AddHandler _options.ClientSizeChanged, AddressOf FitCards
        PrepareReviewSurface()
    End Sub

    Private Function ReviewHostVisible() As System.Boolean
        If _reviewWindow IsNot Nothing Then Return Not _reviewWindow.IsDisposed AndAlso _reviewWindow.Visible AndAlso
            _reviewWindow.WindowState <> System.Windows.Forms.FormWindowState.Minimized
        Return _pane IsNot Nothing AndAlso _pane.Visible
    End Function

    ' A covered tab is active only for the lifetime of its own, explicitly shown chat.
    Private _coveringChat As Microsoft.Office.Tools.CustomTaskPane

    Private Sub ReleaseChatTab()
        If _coveringChat IsNot Nothing Then
            RemoveHandler _coveringChat.VisibleChanged, AddressOf CoverChanged
            _coveringChat = Nothing
        End If
        _behindChat = False
    End Sub

    Private Sub KeepReviewDuringChat(chat As Microsoft.Office.Tools.CustomTaskPane)
        ReleaseChatTab()
        If _closing OrElse Not _on.Checked OrElse chat Is Nothing OrElse Not chat.Visible OrElse Not ReviewHostVisible() Then Return
        _coveringChat = chat
        _behindChat = True
        AddHandler chat.VisibleChanged, AddressOf CoverChanged
    End Sub

    Private Sub CoverChanged(sender As System.Object, e As System.EventArgs)
        If _closing OrElse _coveringChat Is Nothing OrElse _coveringChat.Visible Then Return
        ReleaseChatTab()
        If Not ReviewHostVisible() Then StopReading()
    End Sub

    Private _floatingVisible As System.Boolean

    Private Sub ReviewVisibilityChanged(sender As System.Object, e As System.EventArgs)
        If _closing OrElse _movingReview OrElse sender IsNot _reviewWindow Then Return
        Dim showing = ReviewHostVisible()
        If showing = _floatingVisible Then Return
        _floatingVisible = showing
        ViewChanged(sender, e)
    End Sub

    Private Sub ViewChanged(sender As System.Object, e As System.EventArgs)
        If _closing OrElse _movingReview OrElse _pane Is Nothing Then Return
        Try
            _floatingVisible = _reviewWindow IsNot Nothing AndAlso ReviewHostVisible()
            _cardHostShown = ReviewHostVisible()
            If Not _cardHostShown Then
                _cardClock.Stop()
                If _behindChat AndAlso _on.Checked AndAlso _coveringChat IsNot Nothing AndAlso _coveringChat.Visible Then
                    _viewClock.Stop()
                    If _accepted AndAlso Not _configuring Then _clock.Start()
                    Return
                End If
                ReleaseChatTab()
                StopReading()
                Return
            End If
            ReleaseChatTab()
            CardVisibilityChanged(Me, System.EventArgs.Empty)
            If _accepted AndAlso Not _configuring Then
                _sampled = False
                _viewRefresh = System.DateTime.MinValue
                _clock.Start()
                _viewClock.Start()
            End If
            FitCards(Me, System.EventArgs.Empty)
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("WordAuto.View: " & ex.GetType().Name)
            _status.Text = "Cannot update review layout."
        End Try
    End Sub

    ' Outlook links this file into its own assembly. Optional host-specific
    ' presentation hooks are omitted by VB when the host has no implementation.
    Partial Private Sub DetachReviewSurface(pane As Microsoft.Office.Tools.CustomTaskPane)
    End Sub

    Partial Private Sub DisposeReviewSurface()
    End Sub

    Partial Private Sub SyncReviewSurface(target As AutoSuggestion, follow As System.Boolean)
    End Sub

    Private Sub DetachHost(shutdown As System.Boolean)
        _cardHostShown = False
        _cardClock.Stop()
        ReleaseChatTab()
        StopReading()
        _reviewColumn?.Dispose()
        _reviewColumn = Nothing
        Dim old = _pane
        _pane = Nothing
        If _host IsNot Nothing Then _host.Controls.Remove(Me)
        Try
            If old IsNot Nothing Then
                RemoveHandler old.VisibleChanged, AddressOf ViewChanged
                DetachReviewSurface(old)
                If Not shutdown Then Globals.ThisAddIn.CustomTaskPanes.Remove(old)
            ElseIf _host IsNot Nothing Then
                _host.Dispose()
            End If
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("WordAuto.Detach: " & ex.GetType().Name)
        Finally
            _host = Nothing
        End Try
    End Sub

    Friend Sub EndSession(Optional shutdown As System.Boolean = False)
        If _closing OrElse Me.IsDisposed Then Return
        _closing = True
        DetachHost(shutdown)
        Me.Dispose()
    End Sub

    Protected Overrides Sub Dispose(disposing As System.Boolean)
        If disposing AndAlso Not Me.IsDisposed Then
            _closing = True
            _reviewColumn?.Dispose()
            _clearTip.Dispose()
            _clearFont.Dispose()
            ReleaseReviewHost()
            _accepted = False
            StopReading()
            _cardClock.Dispose()
            _viewClock.Dispose()
            _clock.Dispose()
            _views.Clear()
            DisposeReviewSurface()
            _ignored.Clear()
            _uncertain.Clear()
            ResetReview()
            _window = Nothing
        End If
        MyBase.Dispose(disposing)
    End Sub

    Private Function CanClearHints() As System.Boolean
        Return _accepted AndAlso Not _configuring AndAlso Not _closing AndAlso Not _acting AndAlso
            (_clearRetry OrElse (Not FindingsCleared() AndAlso (_hints.Count > 0 OrElse _proof.Pending IsNot Nothing OrElse
            _deep.Pending IsNot Nothing OrElse (_summaryTile IsNot Nothing AndAlso _summaryTile.Visible))))
    End Function

    Private Sub ClearHintsClick(sender As System.Object, e As System.EventArgs)
        If Not CanClearHints() OrElse _inTick OrElse Not IsTarget() Then Return
        ClearReviewEntries()
        RefreshFullReview(Me, System.EventArgs.Empty)
    End Sub

    Private Function CanReviewAll() As System.Boolean
        Return _accepted AndAlso _rest.Checked AndAlso Not _manualScan AndAlso Not _configuring AndAlso
            Not _closing AndAlso Not _acting AndAlso _pauseUntil <= System.DateTime.UtcNow
    End Function

    Private Sub RefreshFullReview(sender As System.Object, e As System.EventArgs)
        If _closing OrElse (_reviewExistingText AndAlso sender Is _clock AndAlso YieldLiveReview()) Then Return
        _clearHints.Enabled = CanClearHints()
        RefreshPassageLinks()
        _reviewAll.Enabled = CanReviewAll()
        _reviewAll.Text = If(_manualScan, "Reviewing…", "Review all")
    End Sub

    Private Sub ReviewAllClick(sender As System.Object, e As System.EventArgs)
        If Not CanReviewAll() OrElse Not IsTarget() OrElse _inTick Then Return
        StartManualReview()
        RefreshFullReview(Me, System.EventArgs.Empty)
        ViewChanged(Me, System.EventArgs.Empty)
    End Sub

    Private Sub TogglePause(sender As System.Object, e As System.EventArgs)
        StopReading()
        If _pauseUntil > System.DateTime.UtcNow Then
            _pauseUntil = System.DateTime.MinValue
            _pause.Text = "Pause"
            _status.Text = ""
        Else
            _pauseUntil = System.DateTime.UtcNow.AddMinutes(30)
            _pause.Text = "Resume"
            _status.Text = "Paused until " & _pauseUntil.ToLocalTime().ToShortTimeString()
        End If
        ViewChanged(Me, System.EventArgs.Empty)
    End Sub

    Private Function ContentChecks() As System.String
        If Not _content.Checked Then Return ""
        Dim names As System.String() = {"contradiction", "argument", "logic", "flow", "clarity", "risk", "wording", "improvement", "aspect"}
        Dim selected As New System.Collections.Generic.List(Of System.String)()
        For i As System.Int32 = 0 To names.Length - 1
            If _types(i).Checked Then selected.Add(names(i))
        Next
        If _goal.Text.Trim().Length > 0 Then selected.Add("goal")
        If _guidance.Text.Trim().Length > 0 Then selected.Add("question")
        Return System.String.Join(",", selected)
    End Function

    Private Sub UpdateIgnoredButton()
        _resetIgnored.Text = "Reset ignored (" & _ignored.Count.ToString() & ")"
        _resetIgnored.Enabled = _ignored.Count > 0
    End Sub

    Private _optionsPending As System.Boolean

    ' Finish the initiating mouse or keyboard event before changing the layout.
    Private Sub QueueOptions(sender As System.Object, e As System.EventArgs)
        If _closing OrElse _acting OrElse _optionsPending OrElse IsDisposed Then Return
        _optionsPending = True
        Dim wasOpen As System.Boolean = _configuring
        Me.BeginInvoke(New System.Action(Sub() RunOptions(wasOpen)))
    End Sub

    Private Sub RunOptions(wasOpen As System.Boolean)
        _optionsPending = False
        If _closing OrElse _acting OrElse IsDisposed OrElse Not Me.Visible OrElse
            Not _settings.Enabled OrElse wasOpen <> _configuring Then Return
        ToggleOptions(_settings, System.EventArgs.Empty)
    End Sub

    Private Sub ToggleOptions(sender As System.Object, e As System.EventArgs)
        If _closing OrElse _acting Then Return
        If Not _configuring Then
            ' Suspend the UI pump only. The workers own immutable snapshots.
            _configuring = True
            _cardClock.Stop()
            _viewClock.Stop()
            _clock.Stop()
            _initialIdleDelay = _idleSeconds
            _idleDelay.Value = _initialIdleDelay
            _initialProofDelay = _proofSeconds
            _initialContentDelay = _contentSeconds
            _proofDelay.Value = _initialProofDelay
            _contentDelay.Value = _initialContentDelay
            RefreshHostOptions()
            _savedChecks = ContentChecks()
            _savedGuide = _guidance.Text
            _savedGoal = _goal.Text.Trim()
            _rest.Enabled = False
            _models.Text = If(_accepted, "InkyAutoLight · " & If(_proof.Model Is Nothing, "", _proof.Model.ModelName) &
                System.Environment.NewLine & "InkyAuto · " & If(_deep.Model Is Nothing, "", _deep.Model.ModelName), "")
            UpdateIgnoredButton()
            _options.Visible = True
            _options.BringToFront()
            _cards.Visible = False
            _settings.Text = "Done"
            _all.Visible = False
            _on.Enabled = False
            _pause.Enabled = False
            _status.Text = "Settings"
        Else
            If Not SaveIntervals() Then Return
            _configuring = False
            _options.Visible = False
            _cards.Visible = True
            _settings.Text = "Settings"
            _on.Enabled = True
            _pause.Enabled = _accepted
            _rest.Enabled = True
            If _savedChecks <> ContentChecks() OrElse _savedGuide <> _guidance.Text OrElse _savedGoal <> _goal.Text.Trim() Then
                InvalidateContentReview()
            End If
            ' Resume even if a response arrived while the cards were hidden.
            ' Revalidate from the beginning after possible edits in Settings.
            _proof.Validation = Nothing
            _deep.Validation = Nothing
            _probeAfter = System.DateTime.MinValue
            _viewAfter = System.DateTime.MinValue
            _freeze = System.DateTime.MinValue
            RequestCardRefresh()
            If _accepted Then
                If ReviewHostVisible() Then _clock.Start()
                If _pauseUntil > System.DateTime.UtcNow Then
                    _status.Text = "Paused"
                Else
                    ReviewStatus(System.DateTime.UtcNow)
                End If
            Else
                _status.Text = ""
            End If
            ViewChanged(Me, System.EventArgs.Empty)
        End If
        FitCards(Me, System.EventArgs.Empty)
    End Sub

    Private _fitting As System.Boolean

    Private Sub FitCards(sender As System.Object, e As System.EventArgs)
        If _fitting OrElse _closing OrElse IsDisposed Then Return
        _fitting = True
        Try
            Dim unit As System.Int32 = System.Math.Max(1, CInt(Me.DeviceDpi / 96.0R * 2))
            ' Each list owns its own viewport. Its sibling can be hidden or
            ' have a different scrollbar state while switching panels.
            Dim statusWidth As System.Int32 = System.Math.Max(1, Me.ClientSize.Width - Me.Padding.Horizontal - _status.Margin.Horizontal - unit)
            Dim line As System.Drawing.Size = System.Windows.Forms.TextRenderer.MeasureText("⚠ Spelling 888/888   ·   Content 888/888", _status.Font)
            _status.MaximumSize = New System.Drawing.Size(statusWidth, 0)
            ' Reserve wrapping space based on pane width, independent of the running check.
            _status.MinimumSize = New System.Drawing.Size(statusWidth, If(statusWidth < line.Width, 2, 1) * line.Height)
            _openNote.MaximumSize = New System.Drawing.Size(System.Math.Max(1, Me.ClientSize.Width - Me.Padding.Horizontal - _openNote.Margin.Horizontal - unit), 0)
            If _configuring Then
                Dim width As System.Int32 = _options.ColumnWidth()
                _options.SuspendLayout()
                Try
                    For Each item As System.Windows.Forms.Control In _options.Controls
                        Dim inner As System.Int32 = System.Math.Max(1, width - item.Margin.Horizontal - unit)
                        item.MaximumSize = New System.Drawing.Size(inner, 0)
                        If item Is _guidance OrElse item Is _goal Then item.Width = inner
                        Dim rowPanel = TryCast(item, System.Windows.Forms.FlowLayoutPanel)
                        If rowPanel Is Nothing Then Continue For
                        For Each field As System.Windows.Forms.Control In rowPanel.Controls
                            field.MaximumSize = New System.Drawing.Size(System.Math.Max(1, inner - rowPanel.Padding.Horizontal - field.Margin.Horizontal), 0)
                        Next
                    Next
                Finally
                    _options.ResumeLayout(True)
                End Try
                Return
            End If
            ' WebView uses DisplayRuns directly. Measure native text only in Classic.
            If _reviewView IsNot Nothing AndAlso _reviewView.Active Then Return
            Dim available As System.Int32 = System.Math.Max(1, _cards.ColumnWidth() - 3 * unit)
            _cards.SuspendLayout()
            Try
                For Each tile As System.Windows.Forms.Control In _cards.Controls
                    FitTile(tile, available, unit)
                Next
            Finally
                _cards.ResumeLayout(True)
            End Try
        Finally
            _fitting = False
        End Try
    End Sub

    ' Compute the height from the final wrapped text and button rows. The
    ' scrolling parent must never infer a tile height from its previous bounds.
    Private Sub FitTile(tile As System.Windows.Forms.Control, available As System.Int32, unit As System.Int32)
        Dim stamp As System.String = available.ToString() & "/" & Me.DeviceDpi.ToString() & "/" & Me.Font.Height.ToString()
        If System.String.Equals(TryCast(tile.Tag, System.String), stamp, System.StringComparison.Ordinal) Then Return
        tile.SuspendLayout()
        Try
            Dim inset As System.Int32 = 2 * unit
            Dim inner As System.Int32 = System.Math.Max(1, available - 2 * inset)
            Dim y As System.Int32 = inset
            tile.Margin = New System.Windows.Forms.Padding(unit, unit, unit, unit)
            For Each child As System.Windows.Forms.Control In tile.Controls
                If TypeOf child Is HintHeading Then
                    DirectCast(child, HintHeading).FitWidth(inner)
                ElseIf TypeOf child Is System.Windows.Forms.Label Then
                    child.AutoSize = False
                    child.MaximumSize = New System.Drawing.Size(inner, 0)
                    child.Size = New System.Drawing.Size(inner, child.GetPreferredSize(New System.Drawing.Size(inner, 0)).Height + unit)
                Else
                    Dim rowTop As System.Int32 = 0
                    Dim rowHeight As System.Int32 = 0
                    Dim x As System.Int32 = 0
                    For Each button As System.Windows.Forms.Control In child.Controls
                        Dim preferred As System.Drawing.Size = button.GetPreferredSize(System.Drawing.Size.Empty)
                        Dim buttonWidth As System.Int32 = System.Math.Min(inner, preferred.Width + unit)
                        If x > 0 AndAlso x + buttonWidth > inner Then
                            rowTop += rowHeight + unit
                            rowHeight = 0
                            x = 0
                        End If
                        button.SetBounds(x, rowTop, buttonWidth, preferred.Height)
                        rowHeight = System.Math.Max(rowHeight, button.Height)
                        x += button.Width + unit
                    Next
                    child.Size = New System.Drawing.Size(inner, rowTop + rowHeight)
                End If
                child.Location = New System.Drawing.Point(inset, y)
                y = child.Bottom + unit
            Next
            tile.Size = New System.Drawing.Size(available, y + unit)
            tile.Tag = stamp
        Finally
            tile.ResumeLayout(False)
        End Try
    End Sub

    ' Both measurement and drawing use the native control's graphics context
    ' and the same typographic format. No per-word GDI padding or justification.
    Private NotInheritable Class HintHeading
        Inherits System.Windows.Forms.Label

        Private ReadOnly _runs As New System.Collections.Generic.List(Of (Value As System.String, Style As System.Drawing.FontStyle, Ink As System.Drawing.Color))()
        Friend Property Comparison As System.Boolean
        Friend Function DisplayRuns() As System.Object
            Return _runs.Select(Function(part) New With {
                .text = part.Value, .style = CInt(part.Style), .comparison = Comparison}).ToArray()
        End Function

        Private Function FaceStyle(style As System.Drawing.FontStyle) As System.Drawing.FontStyle
            If Comparison AndAlso Not System.Windows.Forms.SystemInformation.HighContrast AndAlso
               (style = System.Drawing.FontStyle.Strikeout OrElse style = System.Drawing.FontStyle.Underline) Then Return System.Drawing.FontStyle.Regular
            Return style
        End Function

        Private ReadOnly _pieces As New System.Collections.Generic.List(Of (Value As System.String, Index As System.Int32, AtPoint As System.Drawing.PointF))()

        Friend Sub Append(value As System.String, style As System.Drawing.FontStyle, ink As System.Drawing.Color)
            _runs.Add((value, style, ink))
            Me.Text &= value
        End Sub

        Private Shared Function RunFormat() As System.Drawing.StringFormat
            Dim fmt As System.Drawing.StringFormat = System.Drawing.StringFormat.GenericTypographic
            fmt.FormatFlags = fmt.FormatFlags Or System.Drawing.StringFormatFlags.MeasureTrailingSpaces Or System.Drawing.StringFormatFlags.NoWrap
            Return fmt
        End Function

        Friend Sub FitWidth(available As System.Int32)
            Me.Width = available
            _pieces.Clear()
            Try
                Using surface As System.Drawing.Graphics = Me.CreateGraphics(), fmt As System.Drawing.StringFormat = RunFormat()
                    Dim lineHeight As System.Single = CSng(System.Math.Ceiling(Me.Font.GetHeight(surface))) + 1.0F
                    Dim x As System.Single = 0.0F
                    Dim y As System.Single = 0.0F
                    For i As System.Int32 = 0 To _runs.Count - 1
                        Dim part = _runs(i)
                        Using face As New System.Drawing.Font(Me.Font, FaceStyle(part.Style))
                            For Each token As System.Text.RegularExpressions.Match In System.Text.RegularExpressions.Regex.Matches(part.Value, "\r\n|[\r\n]|\S+|[^\S\r\n]+")
                                Dim value As System.String = token.Value
                                If value(0) = Microsoft.VisualBasic.ChrW(10) OrElse value(0) = Microsoft.VisualBasic.ChrW(13) Then
                                    x = 0.0F
                                    y += lineHeight
                                    Continue For
                                End If
                                Dim advance As System.Single = surface.MeasureString(value, face, System.Drawing.PointF.Empty, fmt).Width
                                If x > 0 AndAlso x + advance > available Then
                                    x = 0.0F
                                    y += lineHeight
                                End If
                                If x = 0 AndAlso System.String.IsNullOrWhiteSpace(value) Then Continue For
                                If advance > available Then
                                    Dim elements = System.Globalization.StringInfo.GetTextElementEnumerator(value)
                                    While elements.MoveNext()
                                        Dim glyph As System.String = elements.GetTextElement()
                                        Dim stepWidth As System.Single = surface.MeasureString(glyph, face, System.Drawing.PointF.Empty, fmt).Width
                                        If x > 0 AndAlso x + stepWidth > available Then
                                            x = 0.0F
                                            y += lineHeight
                                        End If
                                        _pieces.Add((glyph, i, New System.Drawing.PointF(x, y)))
                                        x += stepWidth
                                    End While
                                Else
                                    _pieces.Add((value, i, New System.Drawing.PointF(x, y)))
                                    x += advance
                                End If
                            Next
                        End Using
                    Next
                    Me.Height = CInt(System.Math.Ceiling(y + lineHeight + surface.DpiY / 48.0F))
                End Using
            Catch ex As System.Exception
                _pieces.Clear()
                System.Diagnostics.Trace.WriteLine("WordAuto.Measure: " & ex.GetType().Name)
                Me.Height = Me.GetPreferredSize(New System.Drawing.Size(available, 0)).Height + 4
            End Try
            Me.Invalidate()
        End Sub

        Protected Overrides Sub OnPaint(e As System.Windows.Forms.PaintEventArgs)
            If _pieces.Count = 0 Then
                MyBase.OnPaint(e)
                Return
            End If
            Using fmt As System.Drawing.StringFormat = RunFormat()
                Dim j As System.Int32 = 0
                For i As System.Int32 = 0 To _runs.Count - 1
                    Dim part = _runs(i)
                    Using face As New System.Drawing.Font(Me.Font, FaceStyle(part.Style)), brush As New System.Drawing.SolidBrush(part.Ink)
                        While j < _pieces.Count AndAlso _pieces(j).Index = i
                            Dim piece = _pieces(j)
                            e.Graphics.DrawString(piece.Value, face, brush, piece.AtPoint, fmt)
                            j += 1
                        End While
                    End Using
                Next
            End Using
        End Sub
    End Class

    Private Shared Sub AddRun(box As HintHeading, value As System.String,
            Optional style As System.Drawing.FontStyle = System.Drawing.FontStyle.Regular)
        If value.Length = 0 Then Return
        Dim ink As System.Drawing.Color = System.Drawing.Color.Black
        If System.Windows.Forms.SystemInformation.HighContrast Then
            ink = System.Drawing.SystemColors.WindowText
        ElseIf style = System.Drawing.FontStyle.Strikeout Then
            ink = WordPaneButtons.Accent
        ElseIf style = System.Drawing.FontStyle.Underline Then
            ink = System.Drawing.Color.Blue
        End If
        box.Append(value, style, ink)
    End Sub

    ' Writes use character offsets and native formatting. Cards and Preview compare
    ' whole words independently. Never feed these display spans into an editor.
    Private Shared ReadOnly ReviewTokens As New System.Text.RegularExpressions.Regex(
        "[\p{L}\p{N}_][\p{L}\p{M}\p{N}_]*(?:['\u2019\u2010\u2011-][\p{L}\p{N}_][\p{L}\p{M}\p{N}_]*)*|[^\s\p{L}\p{N}_]+",
        System.Text.RegularExpressions.RegexOptions.CultureInvariant)

    Private Shared Function ReviewChanges(before As System.String, after As System.String) As System.Collections.Generic.List(Of (Offset As System.Int32, OldText As System.String, NewText As System.String))
        Dim changes As New System.Collections.Generic.List(Of (Offset As System.Int32, OldText As System.String, NewText As System.String))()
        If System.String.Equals(before, after, System.StringComparison.Ordinal) Then Return changes
        Dim left = ReviewTokens.Matches(before).Cast(Of System.Text.RegularExpressions.Match)().ToArray()
        Dim right = ReviewTokens.Matches(after).Cast(Of System.Text.RegularExpressions.Match)().ToArray()
        ' Ordinary review suggestions are at most one sentence. Bound memory even
        ' for a larger external preview and show both complete versions on overflow.
        If CLng(left.Length + 1) * (right.Length + 1) > 250000 Then
            System.Diagnostics.Trace.WriteLine("InkyAuto.Markup: large comparison, showing both versions.")
            changes.Add((0, before, after))
            Return changes
        End If
        ' Weighted longest common subsequence. Prefer a shared word over incidental
        ' punctuation. Spaces are recovered from the gaps, never used as anchors.
        Dim scores(left.Length, right.Length) As System.Int32
        Dim weights(left.Length) As System.Int32
        For a As System.Int32 = left.Length - 1 To 0 Step -1
            Dim token As System.String = left(a).Value
            weights(a) = If(System.Char.IsLetterOrDigit(token(0)), 3 + System.Math.Min(12, token.Length), 1)
            For b As System.Int32 = right.Length - 1 To 0 Step -1
                scores(a, b) = If(System.String.Equals(token, right(b).Value, System.StringComparison.Ordinal),
                    weights(a) + scores(a + 1, b + 1), System.Math.Max(scores(a + 1, b), scores(a, b + 1)))
            Next
        Next
        Dim i, j, first, second As System.Int32
        Do
            While i < left.Length AndAlso j < right.Length AndAlso
                  Not System.String.Equals(left(i).Value, right(j).Value, System.StringComparison.Ordinal)
                If scores(i + 1, j) >= scores(i, j + 1) Then
                    i += 1
                Else
                    j += 1
                End If
            End While
            Dim tail As System.Boolean = i = left.Length OrElse j = right.Length
            Dim last As System.Int32 = If(tail, before.Length, left(i).Index)
            Dim finish As System.Int32 = If(tail, after.Length, right(j).Index)
            While first < last AndAlso second < finish AndAlso System.Char.IsWhiteSpace(before(first)) AndAlso before(first) = after(second)
                first += 1
                second += 1
            End While
            While first < last AndAlso second < finish AndAlso System.Char.IsWhiteSpace(before(last - 1)) AndAlso before(last - 1) = after(finish - 1)
                last -= 1
                finish -= 1
            End While
            If first < last OrElse second < finish Then changes.Add((first, before.Substring(first, last - first), after.Substring(second, finish - second)))
            If tail Then Exit Do
            first = left(i).Index + left(i).Length
            second = right(j).Index + right(j).Length
            i += 1
            j += 1
        Loop
        Return changes
    End Function

    Private Shared Sub ReviewMarkup(box As HintHeading, original As System.String, proposal As System.String)
        Dim changes = ReviewChanges(original, proposal)
        Dim extent As System.Int32 = changes.Sum(Function(item) item.OldText.Length + item.NewText.Length)
        box.Comparison = changes.Count >= 3 OrElse (extent >= 44 AndAlso
            (extent * 3 >= original.Length + proposal.Length OrElse extent >= 100))
        ' Small edits stay inline. Rewrites get two continuous readings with only
        ' the differing words highlighted. Both views receive these same runs.
        For pass As System.Int32 = 0 To If(box.Comparison, 1, 0)
            If box.Comparison Then AddRun(box, If(pass = 0, "Original", vbLf & "Suggestion") & vbLf, System.Drawing.FontStyle.Bold)
            Dim cursor As System.Int32 = 0
            For Each change In changes
                AddRun(box, original.Substring(cursor, change.Offset - cursor))
                Dim oldPart As System.String = change.OldText
                Dim newPart As System.String = change.NewText
                If Not box.Comparison AndAlso System.String.IsNullOrWhiteSpace(oldPart) AndAlso System.String.IsNullOrWhiteSpace(newPart) Then
                    oldPart = VisibleSpacing(oldPart)
                    newPart = VisibleSpacing(newPart)
                End If
                If pass = 0 Then AddRun(box, oldPart, System.Drawing.FontStyle.Strikeout)
                If Not box.Comparison AndAlso oldPart.Length > 0 AndAlso newPart.Length > 0 Then AddRun(box, " ")
                If Not box.Comparison OrElse pass = 1 Then AddRun(box, newPart, System.Drawing.FontStyle.Underline)
                cursor = change.Offset + change.OldText.Length
            Next
            AddRun(box, original.Substring(cursor))
        Next
    End Sub

    Private Shared Function VisibleSpacing(value As System.String) As System.String
        Return value.Replace(vbTab, "⇥").Replace(vbCrLf, "↵").Replace(vbCr, "↵").Replace(vbLf, "↵").
            Replace(Microsoft.VisualBasic.ChrW(160), "⍽"c).Replace(" "c, "·"c)
    End Function

    Private Function MarkupHeading(h As AutoSuggestion) As System.Windows.Forms.Control
        Dim box As New HintHeading With {.Font = Me.Font, .AutoSize = False, .UseMnemonic = False,
            .Margin = New System.Windows.Forms.Padding(3, 1, 3, 0),
            .ForeColor = If(System.Windows.Forms.SystemInformation.HighContrast, System.Drawing.SystemColors.WindowText, System.Drawing.Color.Black)}
        AddRun(box, h.Kind.ToUpperInvariant() & " · ", System.Drawing.FontStyle.Bold)
        If h.Replacement.Length = 0 Then
            AddRun(box, h.Message)
        Else
            Try
                ReviewMarkup(box, h.Quote, h.Replacement)
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine("InkyAuto.Markup: plain comparison fallback. " & ex.GetType().Name)
                box.Dispose()
                Dim plain = Caption(h.Kind.ToUpperInvariant() & "  " & h.Quote & " → " & h.Replacement)
                If Not System.Windows.Forms.SystemInformation.HighContrast Then plain.ForeColor = System.Drawing.Color.Black
                Return plain
            End Try
        End If
        Return box
    End Function

    Private NotInheritable Class HintList
        Inherits System.Windows.Forms.FlowLayoutPanel

        ' Leave room for the vertical scrollbar before WinForms adds it.
        ' ClientSize already excludes a visible bar. Never subtract it twice.
        Friend Function ColumnWidth() As System.Int32
            Dim viewport As System.Int32 = Me.ClientSize.Width
            If Not Me.VerticalScroll.Visible Then
                viewport -= System.Windows.Forms.SystemInformation.VerticalScrollBarWidth
            End If
            Return System.Math.Max(1, viewport - Me.Padding.Horizontal)
        End Function

        ' A native relayout can temporarily use the old child widths during a
        ' DPI change. Only a vertical scrollbar belongs to this one-column list.
        Protected Overrides ReadOnly Property CreateParams As System.Windows.Forms.CreateParams
            Get
                Const horizontalBar As System.Int32 = &H100000
                Dim parameters As System.Windows.Forms.CreateParams = MyBase.CreateParams
                parameters.Style = parameters.Style And Not horizontalBar
                Return parameters
            End Get
        End Property

        Protected Overrides Function ScrollToControl(activeControl As System.Windows.Forms.Control) As System.Drawing.Point
            If (System.Windows.Forms.Control.MouseButtons And System.Windows.Forms.MouseButtons.Left) <> System.Windows.Forms.MouseButtons.None Then
                Return New System.Drawing.Point(0, Me.DisplayRectangle.Y)
            End If
            Dim target As System.Drawing.Point = MyBase.ScrollToControl(activeControl)
            Return New System.Drawing.Point(0, target.Y)
        End Function
    End Class

    Private Shared Sub KeepActivationClick(ByRef message As System.Windows.Forms.Message)
        Const mouseActivate As System.Int32 = &H21
        If message.Msg <> mouseActivate Then Return
        If message.Result = New System.IntPtr(2) Then message.Result = New System.IntPtr(1)
        If message.Result = New System.IntPtr(4) Then message.Result = New System.IntPtr(3)
    End Sub

    Private NotInheritable Class HintButton
        Inherits System.Windows.Forms.Button

        Protected Overrides Sub WndProc(ByRef message As System.Windows.Forms.Message)
            MyBase.WndProc(message)
            If Me.Enabled Then KeepActivationClick(message)
        End Sub
    End Class

    Private _reviewChat As System.Action(Of AutoSuggestion)
    Private _cardPending As System.Boolean

    Private Function CardInteraction() As System.Boolean
        Return _cardPending OrElse _optionsPending OrElse (System.Windows.Forms.Control.MouseButtons And System.Windows.Forms.MouseButtons.Left) <> System.Windows.Forms.MouseButtons.None AndAlso
            Me.RectangleToScreen(Me.ClientRectangle).Contains(System.Windows.Forms.Cursor.Position)
    End Function

    Private Function CardButton(title As System.String, h As AutoSuggestion, command As System.Action) As System.Windows.Forms.Button
        Dim button As New HintButton With {.Text = title}
        WordPaneButtons.Style(button)
        AddHandler button.Click, Sub() QueueCard(h, command)
        Return button
    End Function

    ' The progress lane may be replaced on the next timer tick. A user
    ' action needs independent, dismissible feedback that does not take focus.
    Private Sub ReportCardIssue(message As System.String)
        If _closing OrElse IsDisposed Then Return
        If _reviewView IsNot Nothing AndAlso _reviewView.Active Then
            _reviewView.Post(New With {.reviewActionIssue = message})
        ElseIf message.Length > 0 Then
            _status.Text = message
        End If
    End Sub

    Private Sub QueueCard(h As AutoSuggestion, command As System.Action)
        If _closing OrElse _acting OrElse _cardPending OrElse IsDisposed Then Return
        _cardPending = True
        Me.BeginInvoke(New System.Action(Sub() RunCard(h, command)))
    End Sub

    Private Sub RunCard(h As AutoSuggestion, command As System.Action)
        _cardPending = False
        If _closing OrElse _acting OrElse _configuring OrElse Not _accepted OrElse IsDisposed OrElse Not Me.Visible Then Return
        Try
            If Not IsTarget() OrElse Not _hints.Contains(h) Then
                ReportCardIssue("This suggestion is no longer active. Check the document and the current card.")
                Return
            End If
            command.Invoke()
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("WordAuto.Card: " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
            _status.Text = "Cannot run this action."
            ReportCardIssue(_status.Text)
        End Try
    End Sub

    Private Shared Function IsWordCorrection(h As AutoSuggestion) As System.Boolean
        Return h.Kind = "spelling" AndAlso Not h.Deep AndAlso h.Other Is Nothing AndAlso h.Replacement.Length > 0 AndAlso
            System.Text.RegularExpressions.Regex.IsMatch(h.Quote, "\A[\p{L}\p{M}]+\z")
    End Function

    Private Function MatchingCorrections(h As AutoSuggestion) As AutoSuggestion()
        If Not IsWordCorrection(h) OrElse Not InReviewScope(h.Source) Then Return System.Array.Empty(Of AutoSuggestion)()
        Return _hints.Where(Function(item) item.Quote = h.Quote AndAlso item.Replacement = h.Replacement AndAlso
            IsWordCorrection(item) AndAlso Live(item.Source) AndAlso InReviewScope(item.Source)).
            OrderBy(Function(item) item.Source.First).ThenBy(Function(item) item.Offset).ToArray()
    End Function

    Private Function OccurrenceText(h As AutoSuggestion, group As AutoSuggestion()) As System.String
        If group.Length < 2 Then Return ""
        Dim first As System.Int32 = System.Math.Max(0, h.Offset - 21)
        Dim last As System.Int32 = System.Math.Min(h.Source.Text.Length, h.Offset + h.Quote.Length + 21)
        Dim context As System.String = h.Source.Text.Substring(first, h.Offset - first) & "«" & h.Quote & "»" &
            h.Source.Text.Substring(h.Offset + h.Quote.Length, last - h.Offset - h.Quote.Length)
        Return (System.Array.IndexOf(group, h) + 1).ToString() & "/" & group.Length.ToString() & " · " &
            System.Text.RegularExpressions.Regex.Replace(context, "[\s\p{Cc}]+", " ").Trim()
    End Function

    Private Sub ApplyMatching(h As AutoSuggestion, shown As AutoSuggestion())
        Dim current = MatchingCorrections(h)
        If Not current.SequenceEqual(shown) Then
            _notice = "The list of matches changed. Review the updated count."
            RequestCardRefresh()
            Return
        End If
        ApplyBatch(current.Reverse().ToArray(), True)
    End Sub

    ' Apply same captures the exact suggestions it displayed. Equal counts
    ' and identical captions do not imply that those objects are still live.
    Private NotInheritable Class SuggestionTile
        Inherits System.Windows.Forms.Panel
        Friend Shown As AutoSuggestion()
    End Class

    Private Function ReuseSuggestion(h As AutoSuggestion, existing As System.Windows.Forms.Control) As System.Boolean
        If Not IsWordCorrection(h) Then Return True
        Dim group = MatchingCorrections(h)
        Dim tile = TryCast(existing, SuggestionTile)
        If tile Is Nothing Then Return False
        If group.Length < 2 Then Return tile.Shown Is Nothing
        Return tile.Shown IsNot Nothing AndAlso group.SequenceEqual(tile.Shown) AndAlso
            System.String.Equals(tile.AccessibleDescription, OccurrenceText(h, group), System.StringComparison.Ordinal)
    End Function

    Private Function Card(h As AutoSuggestion) As System.Windows.Forms.Control
        Dim panel As New SuggestionTile With {.AutoSize = False, .Margin = New System.Windows.Forms.Padding(2)}
        If Not System.Windows.Forms.SystemInformation.HighContrast Then panel.BackColor = System.Drawing.Color.White
        panel.Controls.Add(MarkupHeading(h))
        Dim buttons As New System.Windows.Forms.Panel With {.AutoSize = False}
        If h.Replacement.Length > 0 Then
            buttons.Controls.Add(CardButton("Apply", h, Sub() ApplyOne(h)))
            Dim group = MatchingCorrections(h)
            If group.Length > 1 Then
                panel.Shown = group
                panel.AccessibleDescription = OccurrenceText(h, group)
                Dim context = Caption(panel.AccessibleDescription)
                If Not System.Windows.Forms.SystemInformation.HighContrast Then context.ForeColor = System.Drawing.Color.Black
                panel.Controls.Add(context)
                buttons.Controls.Add(CardButton("Apply same (" & group.Length.ToString() & ")", h, Sub() ApplyMatching(h, group)))
            End If
            If Not h.Direct OrElse h.PreviewContext IsNot Nothing Then buttons.Controls.Add(CardButton("Preview", h, Sub() PreviewOne(h)))
        Else
            Dim detail As System.String = If(h.Reason <> h.Message, h.Reason, "")
            If h.Other IsNot Nothing OrElse detail.Length = 0 OrElse h.Message.IndexOf(h.Quote, System.StringComparison.OrdinalIgnoreCase) < 0 Then
                If detail.Length > 0 Then detail &= System.Environment.NewLine
                detail &= h.Source.Cited(h.Quote) & If(h.Other Is Nothing, "", " / " & h.Other.Cited(h.Evidence))
            End If
            Dim body = Caption(detail.Trim())
            body.Margin = New System.Windows.Forms.Padding(3, 0, 3, 1)
            If Not System.Windows.Forms.SystemInformation.HighContrast Then body.ForeColor = System.Drawing.Color.Black
            panel.Controls.Add(body)
        End If
        buttons.Controls.Add(CardButton(If(h.Other Is Nothing, "Show", "Show 1"), h, Sub() SelectEvidence(h, False)))
        If h.Other IsNot Nothing Then buttons.Controls.Add(CardButton("Show 2", h, Sub() SelectEvidence(h, True)))
        If _reviewChat IsNot Nothing Then buttons.Controls.Add(CardButton("Chat", h, Sub() _reviewChat.Invoke(h)))
        buttons.Controls.Add(CardButton("Ignore", h, Sub() IgnoreHint(h)))
        panel.Controls.Add(buttons)
        For Each item As System.Windows.Forms.Control In buttons.Controls
            Dim button = TryCast(item, System.Windows.Forms.Button)
            If button Is Nothing Then Continue For
            button.AutoSize = False
            button.Padding = System.Windows.Forms.Padding.Empty
            button.Margin = New System.Windows.Forms.Padding(1)
        Next
        Return panel
    End Function

    Private Function MoreHintsAvailable() As System.Boolean
        Return _accepted AndAlso _hints.Count > _cardLimit AndAlso Not _configuring
    End Function

    Private Sub MoreHintsClick(sender As System.Object, e As System.EventArgs)
        If _closing OrElse _acting OrElse Not MoreHintsAvailable() Then Return
        If _views.Count >= _cardLimit Then _cardLimit += CardBatch
        RequestCardRefresh()
    End Sub

    ' A count describes a published set, never the planned page size.
    Private Sub UpdateHintCount()
        Dim total As System.Int32 = _hints.Count
        Dim shown As System.Int32 = _views.Count
        If total = 0 Then _cardLimit = CardBatch
        _moreHints.Visible = MoreHintsAvailable() AndAlso shown >= _cardLimit
        _clearHints.Enabled = CanClearHints()
        Dim caption As System.String = If(shown < total, shown.ToString() & " of ", "") &
            total.ToString() & If(total = 1, " hint", " hints")
        _hintCount.Text = If(_accepted, caption, "")
    End Sub

    Private ReadOnly _views As New System.Collections.Generic.Dictionary(Of AutoSuggestion, System.Windows.Forms.Control)()

    ' Reposition an existing card immediately. No allocation of new tiles,
    ' clearing controls or full sorting during the normal wheel path.
    Private Function AlignCachedHint() As System.Boolean
        Dim targetHint As AutoSuggestion = Nothing
        Dim best As System.Int64 = System.Int64.MaxValue
        For Each item As AutoSuggestion In _hints
            Dim distance As System.Int64 = ViewDistance(HintPosition(item))
            If distance < best OrElse (distance = best AndAlso item.Kind = "contradiction" AndAlso
                targetHint IsNot Nothing AndAlso targetHint.Kind <> "contradiction") Then
                best = distance
                targetHint = item
            End If
        Next
        Dim targetTile As System.Windows.Forms.Control = Nothing
        If targetHint Is Nothing OrElse Not _views.TryGetValue(targetHint, targetTile) Then Return False
        Dim top As System.Int32 = System.Math.Max(0, targetTile.Top - _cards.AutoScrollPosition.Y - targetTile.Margin.Top)
        ScrollCards(top, targetHint)
        _viewHint = targetHint
        _followView = False
        Return True
    End Function

    Private Sub ScrollCards(top As System.Int32, targetHint As AutoSuggestion)
        Dim follow = _documentScrolled AndAlso targetHint IsNot Nothing AndAlso _views.ContainsKey(targetHint)
        SyncReviewSurface(targetHint, follow)
        If follow Then _documentScrolled = False
        If _reviewView IsNot Nothing AndAlso _reviewView.Active Then Return
        If Not follow AndAlso _summaryTile IsNot Nothing AndAlso _summaryTile.Visible Then Return
        ' Let the viewport clamp at the end. A spacer here used to push real cards off screen.
        If -_cards.AutoScrollPosition.Y <> top Then _cards.AutoScrollPosition = New System.Drawing.Point(0, top)
    End Sub

    ' One bounded UI turn. Re-evaluate membership against the latest findings,
    ' including replacements with an unchanged total. No queued control owns a
    ' document reference or a snapshot of a previous page.
    Private Sub BuildCardBatch()
        Dim top As System.Int32 = -_cards.AutoScrollPosition.Y
        Dim anchor As System.Windows.Forms.Control = Nothing
        Dim previousTop As System.Int32 = 0
        Dim nearest = OrderedHints().Take(_cardLimit).ToArray()
        Dim targetHint As AutoSuggestion = nearest.FirstOrDefault()
        Dim active = nearest.OrderBy(Function(h) HintPosition(h)).ToArray()
        Dim keep As New System.Collections.Generic.HashSet(Of AutoSuggestion)(active)
        Dim added As System.Boolean = False
        _cards.SuspendLayout()
        Try
            For Each old As AutoSuggestion In _views.Keys.ToArray()
                Dim existing = _views(old)
                If keep.Contains(old) AndAlso ReuseSuggestion(old, existing) Then
                    If top > 0 AndAlso existing.Bottom > 0 AndAlso (anchor Is Nothing OrElse existing.Top < previousTop) Then
                        anchor = existing
                        previousTop = existing.Top
                    End If
                    Continue For
                End If
                existing.Dispose()
                _views.Remove(old)
            Next
            ' WM_TIMER yields to ordinary UI messages. Even during typing,
            ' build at least one card per turn without waiting for input idle.
            Dim buildTime As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
            For Each missing As AutoSuggestion In nearest.Where(Function(h) Not _views.ContainsKey(h)).Take(4)
                If added AndAlso buildTime.ElapsedMilliseconds >= 5 Then Exit For
                Dim tile As System.Windows.Forms.Control = Card(missing)
                Try
                    _cards.Controls.Add(tile)
                    _views.Add(missing, tile)
                Catch
                    tile.Dispose()
                    Throw
                End Try
                added = True
            Next
            Dim index As System.Int32 = If(_summaryTile Is Nothing, 0, 1)
            For Each h As AutoSuggestion In active
                Dim tile As System.Windows.Forms.Control = Nothing
                If Not _views.TryGetValue(h, tile) Then Continue For
                If _cards.Controls.GetChildIndex(tile) <> index Then _cards.Controls.SetChildIndex(tile, index)
                index += 1
            Next
            If added AndAlso (_reviewView Is Nothing OrElse Not _reviewView.Active) Then FitCards(Me, System.EventArgs.Empty)
            RefreshSpelling()
            UpdateHintCount()
            If _views.Count < active.Length Then _cardsDirty = True
        Finally
            _cards.ResumeLayout(True)
        End Try
        If _followView AndAlso targetHint IsNot Nothing AndAlso _views.ContainsKey(targetHint) Then
            Dim targetTile As System.Windows.Forms.Control = _views(targetHint)
            top = System.Math.Max(0, targetTile.Top - _cards.AutoScrollPosition.Y - targetTile.Margin.Top)
        ElseIf anchor IsNot Nothing Then
            top = System.Math.Max(0, anchor.Top - _cards.AutoScrollPosition.Y - previousTop)
        ElseIf targetHint Is Nothing Then
            top = 0
        End If
        _viewHint = targetHint
        _followView = False
        ScrollCards(top, targetHint)
    End Sub

    ' A new review criterion or a changed read-only context invalidates
    ' substantive judgments only. Keep proof state and verified anchors.
    Private Sub InvalidateContentReview()
        _backgroundDetail = ""
        ' Whole-document Word review is driven by the cleared passage
        ' flags below. Only edit/visit-based scopes need a separate trigger.
        _criteriaPending = Not FullDocumentReview() AndAlso ContentChecks() <> "" AndAlso (_changeRevision > 0 OrElse Not _rest.Checked)
        _deep.ClearRequest()
        ResetComparisons()
        _clearedRevision = -1
        _deep.Unassigned = False
        _deep.InvalidSample = Nothing
        _deep.Notice = ""
        _deep.Failures = 0
        _hints.RemoveAll(Function(h) h.Deep)
        _suppressed.RemoveAll(Function(h) h.Deep)
        TrimAnchors()
        For Each block As Passage In _blocks.Values.Concat(_unplaced.Values.SelectMany(Function(group) group))
            block.ContentRepair = False
            block.ContentDone = False
            block.ComparedSource = Nothing
            block.ContentSkipped = False
            block.ContentBatchLimit = System.Int32.MaxValue
            block.IgnoredContent = False
        Next
        _deep.NextRun = System.DateTime.MinValue
    End Sub

    Private Sub RefreshAfterChange(h As AutoSuggestion, verified As Microsoft.Office.Interop.Word.Range, expected As System.String)
        Dim source As AutoSource = h.Source
        Dim pos As System.Int32 = h.Offset
        Dim updated As New AutoSource(source.First, source.First + verified.End - verified.Start, expected, source.ProofingLanguage, ReviewLinks(verified, expected))
        _changeRevision += 1
        _blocks(source.First).Revision = _changeRevision
        Dim origin As System.String = PriorForAssessment(_blocks(source.First))
        _blocks(source.First).BeforeEdit = If(Not h.Deep AndAlso updated.Links.Key = "" AndAlso MinorCandidate(origin, updated.Text), origin, Nothing)
        _blocks(source.First).Claim = Nothing
        _blocks(source.First).Landmark = False
        _blocks(source.First).MeaningRetained = False
        _blocks(source.First).Sample = updated
        _blocks(source.First).ProofRepair = False
        _blocks(source.First).ContentRepair = False
        _blocks(source.First).ContentDone = False
        If FullDocumentReview() Then
            ' The verified replacement is a new snapshot, even when Word kept
            ' its physical length and the cursor did not move.
            _blocks(source.First).ProofDone = False
            _blocks(source.First).ProofSkipped = False
            _blocks(source.First).ContentSkipped = False
            _blocks(source.First).ProofParts.Clear()
            _blocks(source.First).ProofBatchLimit = System.Int32.MaxValue
            _blocks(source.First).ContentBatchLimit = System.Int32.MaxValue
        End If
        _suppressed.RemoveAll(Function(item) item.Source Is source OrElse item.Other Is source)
        _anchors.Remove(source)
        _anchors(updated) = verified
        _hints.Remove(h)
        For Each pending As AutoSuggestion In _hints.ToArray()
            If pending.Source Is source Then
                Dim shifted As System.Int32 = pending.Offset
                If shifted >= pos + h.Quote.Length Then
                    shifted += h.Replacement.Length - h.Quote.Length
                ElseIf shifted + pending.Quote.Length > pos Then
                    _hints.Remove(pending)
                    Continue For
                End If
                If shifted < 0 OrElse shifted + pending.Quote.Length > expected.Length OrElse
                    System.String.CompareOrdinal(expected, shifted, pending.Quote, 0, pending.Quote.Length) <> 0 Then
                    _hints.Remove(pending)
                    Continue For
                End If
                pending.Offset = shifted
                pending.Source = updated
            End If
            If pending.Other Is source Then
                If WordAutoReview.Locate(expected, pending.Evidence) < 0 Then
                    _hints.Remove(pending)
                    Continue For
                End If
                pending.Other = updated
            End If
        Next
        _probeAfter = System.DateTime.MinValue
    End Sub

    ' Only UI-thread code sees these live anchors. They are never captured by a
    ' worker. Word moves them when preceding text changes. No document markers.
    Private ReadOnly _anchors As New System.Collections.Generic.Dictionary(Of AutoSource, Microsoft.Office.Interop.Word.Range)()

    Private Function SameSource(sample As AutoSource) As System.Boolean
        Dim area = SourceBounds(sample)
        If area Is Nothing OrElse area.Document IsNot Document OrElse area.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory Then Return False
        If ReviewText(area) <> sample.Text OrElse ReviewLinks(area, sample.Text).Key <> sample.Links.Key Then Return False
        If Not _anchors.ContainsKey(sample) Then _anchors.Add(sample, area)
        Return True
    End Function

    Private Sub TrimAnchors()
        Dim cited As New System.Collections.Generic.HashSet(Of AutoSource)()
        For Each item As AutoSuggestion In _hints.Concat(_suppressed)
            cited.Add(item.Source)
            If item.Other IsNot Nothing Then cited.Add(item.Other)
        Next
        ' Concurrent result validation can span several idle ticks. Keep its
        ' live Word ranges until the last citation has been checked.
        For Each runner As Lane In {_proof, _deep}
            If runner.Samples IsNot Nothing Then cited.UnionWith(runner.Samples)
        Next
        For Each sample As AutoSource In _anchors.Keys.ToArray()
            If Not cited.Contains(sample) Then _anchors.Remove(sample)
        Next
    End Sub

    ' After typing, reuse a finding only inside its original live paragraph.
    ' Equal prefixes preserve repeated offsets. Otherwise the surrounding text
    ' must locate a single whole word in both versions.
    Private Shared Function RelocatedOffset(item As AutoSuggestion, current As System.String) As System.Int32
        If Not IsWordCorrection(item) OrElse item.Offset < 0 Then Return -1
        Dim oldText As System.String = item.Source.Text
        Dim wordEnd As System.Int32 = item.Offset + item.Quote.Length
        If wordEnd > oldText.Length Then Return -1
        Dim before As System.Int32 = System.Math.Min(16, item.Offset)
        Dim after As System.Int32 = System.Math.Min(16, oldText.Substring(wordEnd).TrimEnd(Microsoft.VisualBasic.ChrW(13), Microsoft.VisualBasic.ChrW(7)).Length)
        Dim offset As System.Int32 = item.Offset
        If current.Length < wordEnd + after OrElse System.String.CompareOrdinal(current, 0, oldText, 0, wordEnd + after) <> 0 Then
            Dim context As System.String = oldText.Substring(offset - before, before + item.Quote.Length + after)
            Dim at As System.Int32 = current.IndexOf(context, System.StringComparison.Ordinal)
            If at < 0 OrElse at <> current.LastIndexOf(context, System.StringComparison.Ordinal) OrElse
                oldText.IndexOf(context, System.StringComparison.Ordinal) <> oldText.LastIndexOf(context, System.StringComparison.Ordinal) Then Return -1
            offset = at + before
        End If
        If Not WordAutoReview.SpellingPositions(current, item.Quote).Contains(offset) Then Return -1
        Return offset
    End Function

    Private Function RebindProof(h As AutoSuggestion) As System.Boolean
        If Not IsWordCorrection(h) OrElse Not IsTarget() Then Return False
        Dim prior = h.Source
        Dim pin As Microsoft.Office.Interop.Word.Range = Nothing
        If Not _anchors.TryGetValue(prior, pin) OrElse pin.Document IsNot Document Then Return False
        Dim first As System.Int32 = 0
        Dim finish As System.Int32 = PassageEnd()
        If pin.Start >= finish OrElse Not ReviewWindow(pin.Start, first, finish) Then Return False
        Dim area = pin.Paragraphs.First.Range.Duplicate
        area.SetRange(System.Math.Max(first, area.Start), System.Math.Min(finish, area.End))
        If area.Start <> pin.Start OrElse area.End - area.Start > 3000 + WordAutoReview.SentenceLimit Then Return False
        Dim current As System.String = ReviewText(area)
        If RelocatedOffset(h, current) < 0 Then Return False
        Dim block = _blocks(prior.First)
        Dim updated As New AutoSource(prior.First, prior.First + area.End - area.Start, current, prior.ProofingLanguage, ReviewLinks(area, current))
        If prior.Links.Key <> updated.Links.Key Then Return False
        For Each item As AutoSuggestion In _hints.ToArray()
            If item.Other Is prior Then
                _hints.Remove(item)
            ElseIf item.Source Is prior Then
                Dim position As System.Int32 = RelocatedOffset(item, current)
                If position < 0 Then
                    _hints.Remove(item)
                Else
                    item.Offset = position
                    item.Source = updated
                End If
            End If
        Next
        _suppressed.RemoveAll(Function(other) other.Source Is prior OrElse other.Other Is prior)
        _anchors.Remove(prior)
        _anchors(updated) = area
        Dim origin As System.String = PriorForAssessment(block)
        block.BeforeEdit = If(MinorCandidate(origin, updated.Text), origin, Nothing)
        block.Claim = Nothing
        block.Landmark = False
        block.MeaningRetained = False
        block.Sample = updated
        block.ProofRepair = False
        block.ContentRepair = False
        block.ContentDone = False
        block.ProofDone = False
        If FullDocumentReview() Then
            block.ProofSkipped = False
            block.ContentSkipped = False
            block.ProofParts.Clear()
            block.ProofBatchLimit = System.Int32.MaxValue
            block.ContentBatchLimit = System.Int32.MaxValue
        End If
        _changeRevision += 1
        block.Revision = _changeRevision
        RequestCardRefresh()
        System.Diagnostics.Trace.WriteLine("InkyAuto.Rebind: verified spelling in the original paragraph")
        Return h.Source Is updated AndAlso SameSource(updated)
    End Function

    Private Function CheckHint(h As AutoSuggestion) As System.Boolean
        If Not IsTarget() OrElse Not _hints.Contains(h) OrElse Not Live(h.Source) Then Return False
        If Not SameSource(h.Source) AndAlso Not RebindProof(h) Then Return False
        Return h.Other Is Nothing OrElse (Live(h.Other) AndAlso SameSource(h.Other))
    End Function

    Private Sub ChangedNotice(h As AutoSuggestion)
        _notice = "The passage changed or is no longer available. Review it again."
        _status.Text = _notice
        _nearby = h.Source.First
        Forget(h.Source)
        If h.Other IsNot Nothing Then Forget(h.Other)
        TrimAnchors()
        RequestCardRefresh()
    End Sub

    Private Sub IgnoreHint(h As AutoSuggestion)
        If _acting Then Return
        Dim key As System.String = h.IgnoreKey()
        _ignored.Add(key)
        For Each item As AutoSuggestion In _hints.ToArray()
            If item.IgnoreKey() <> key Then Continue For
            MarkIgnored(item)
            _hints.Remove(item)
        Next
        TrimAnchors()
        _freeze = System.DateTime.UtcNow.AddSeconds(3)
        RequestCardRefresh()
    End Sub

    Private _editStep As System.String

    Private Enum Outcome
        Blocked
        Unclear
        Verified
    End Enum

    ' Keep the original selection independent of Preview and the ranges used
    ' for correction. Tracked edits can change Word's positions by a different
    ' amount than the difference between the two visible string lengths.
    Private NotInheritable Class EditorPosition
        Friend ReadOnly Anchor As Microsoft.Office.Interop.Word.Range
        Private ReadOnly _mainStory As System.Boolean
        Private _first As System.Int32
        Private _last As System.Int32

        Friend Sub New(original As Microsoft.Office.Interop.Word.Range)
            Anchor = original.Duplicate
            _mainStory = Anchor.StoryType = Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory
            _first = Anchor.Start
            _last = Anchor.End
        End Sub

        Private Shared Function Shift(position As System.Int32, editStart As System.Int32, editEnd As System.Int32, delta As System.Int32) As System.Int32
            If position <= editStart Then Return position
            If position >= editEnd Then Return position + delta
            Return System.Math.Min(position, editEnd + delta)
        End Function

        Friend Sub Adjust(editStart As System.Int32, editEnd As System.Int32, delta As System.Int32)
            If Not _mainStory Then Return
            _first = Shift(_first, editStart, editEnd, delta)
            _last = Shift(_last, editStart, editEnd, delta)
        End Sub

        Friend Sub Restore(current As Microsoft.Office.Interop.Word.Selection)
            ' Re-selecting an unchanged comment anchor can scroll the editor
            ' back to the comment. Never activate the comments story on Apply.
            If Anchor.StoryType = Microsoft.Office.Interop.Word.WdStoryType.wdCommentsStory Then Return
            If _mainStory Then Anchor.SetRange(_first, _last)
            If current IsNot Nothing AndAlso current.Document Is Anchor.Document AndAlso current.StoryType = Anchor.StoryType AndAlso
               current.Start = Anchor.Start AndAlso current.End = Anchor.End Then Return
            Anchor.Select()
        End Sub
    End Class

    Private Function CapturePosition() As EditorPosition
        Try
            If Not IsTarget() Then Return Nothing
            Dim current = ReviewSelection()
            If current IsNot Nothing AndAlso current.Document Is Document Then Return New EditorPosition(current.Range)
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("InkyAuto.CapturePosition: " & ex.HResult.ToString("X8"))
        End Try
        Return Nothing
    End Function

    Private Sub RestorePosition(saved As EditorPosition)
        ' Apply may have yielded to the message loop since capturing the selection.
        ' Restore only while the original document editor still has focus.
        If saved Is Nothing OrElse _closing OrElse IsDisposed OrElse Not Me.Visible OrElse KeyPending() OrElse YieldLiveReview(editorOnly:=True) Then Return
        Try
            Dim root As System.IntPtr = GetAncestor(_hwnd, 2UI)
            If root = System.IntPtr.Zero OrElse GetForegroundWindow() <> root OrElse Not IsTarget() OrElse
                saved.Anchor.Document IsNot Document OrElse KeyPending() OrElse YieldLiveReview(editorOnly:=True) Then Return
            saved.Restore(ReviewSelection())
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("InkyAuto.RestorePosition: " & ex.HResult.ToString("X8"))
            _status.Text &= " Could not restore the cursor."
        End Try
    End Sub

    Private Sub ApplyOne(h As AutoSuggestion, Optional returnTo As EditorPosition = Nothing)
        If _acting OrElse _closing OrElse Not _accepted OrElse h.Replacement.Length = 0 Then Return
        ApplyBatch(New AutoSuggestion() {h}, returnTo:=returnTo)
    End Sub

    Private Sub PlacePreview(dialog As System.Windows.Forms.Form, mark As System.Drawing.Rectangle, work As System.Drawing.Rectangle)
        ' Run on Load after the dialog's non-client area and DPI are known.
        Dim gap As System.Int32 = System.Math.Max(4, dialog.Font.Height \ 2)
        Dim above As System.Int32 = mark.Top - work.Top - gap
        Dim below As System.Int32 = work.Bottom - mark.Bottom - gap
        If Not mark.IsEmpty AndAlso System.Math.Max(above, below) >= dialog.Font.Height * 6 Then
            Dim placeBelow As System.Boolean = below >= dialog.Height OrElse (above < dialog.Height AndAlso below >= above)
            Dim space As System.Int32 = If(placeBelow, below, above)
            Dim width As System.Int32 = System.Math.Min(work.Width, dialog.Width)
            Dim height As System.Int32 = System.Math.Min(space, dialog.Height)
            Dim x As System.Int32 = System.Math.Max(work.Left, System.Math.Min(work.Right - width, mark.Left + (mark.Width - width) \ 2))
            Dim y As System.Int32 = If(placeBelow, mark.Bottom + gap, mark.Top - gap - height)
            dialog.SetBounds(x, y, width, height)
            Return
        End If
        ' A very tall selection or missing Word coordinates should not put a
        ' centred modal window over the document. Use the Auto pane itself.
        Dim area = Me.RectangleToScreen(Me.ClientRectangle)
        area.Intersect(System.Windows.Forms.Screen.FromControl(Me).WorkingArea)
        If area.Width <= 0 OrElse area.Height <= 0 Then Throw New System.InvalidOperationException("No visible pane for preview.")
        System.Diagnostics.Trace.WriteLine("WordAuto.Preview: using task pane bounds")
        dialog.SetBounds(area.Left, area.Top, System.Math.Min(area.Width, dialog.Width), System.Math.Min(area.Height, dialog.Height))
    End Sub

    Private Sub PreviewOne(h As AutoSuggestion)
        If _acting OrElse Not _accepted OrElse _closing Then Return
        _acting = True
        Dim returnTo As EditorPosition = CapturePosition()
        Try
            Dim hit = SelectEvidence(h, False, True)
            If hit Is Nothing OrElse Not IsTarget() Then Return
            Dim mark = PreviewBounds(hit)
            If Not IsTarget() OrElse _closing OrElse IsDisposed Then Return
            Using scope As System.IDisposable = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(Me)
                Using dialog As New System.Windows.Forms.Form With {
                    .Text = "Inky Auto · Preview", .Font = Me.Font, .ShowInTaskbar = False,
                    .StartPosition = System.Windows.Forms.FormStartPosition.Manual,
                    .FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog,
                    .MinimizeBox = False, .MaximizeBox = False, .AutoScroll = True,
                    .BackColor = System.Drawing.SystemColors.Control, .ForeColor = System.Drawing.SystemColors.ControlText}
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ApplyStandardDialogIcon(dialog)
                    Dim screenArea = If(mark.IsEmpty, System.Windows.Forms.Screen.FromControl(Me), System.Windows.Forms.Screen.FromRectangle(mark)).WorkingArea
                    dialog.Location = screenArea.Location
                    AddHandler dialog.Load, Sub() PlacePreview(dialog, mark, screenArea)
                    Dim gap As System.Int32 = Me.Font.Height
                    Dim wide As System.Int32 = System.Math.Min(gap * 28, screenArea.Width * 3 \ 4)
                    If mark.IsEmpty Then wide = System.Math.Max(gap * 8, System.Math.Min(wide, Me.ClientSize.Width - gap * 5))
                    Dim topOffset As System.Int32 = gap
                    Dim displayHint As AutoSuggestion = If(h.PreviewContext, h)
                    Dim heading = MarkupHeading(displayHint)
                    heading.MaximumSize = New System.Drawing.Size(wide, 0)
                    heading.Location = New System.Drawing.Point(gap, topOffset)
                    dialog.Controls.Add(heading)
                    If TypeOf heading Is HintHeading Then DirectCast(heading, HintHeading).FitWidth(wide)
                    topOffset = heading.Bottom + gap
                    Dim detail As System.String = displayHint.Message
                    If displayHint.Reason.Length > 0 AndAlso displayHint.Reason <> displayHint.Message Then detail &= System.Environment.NewLine & displayHint.Reason
                    If detail.Trim().Length > 0 Then
                        Dim explanation = Caption(detail.Trim())
                        explanation.MaximumSize = New System.Drawing.Size(wide, 0)
                        explanation.Location = New System.Drawing.Point(gap, topOffset)
                        dialog.Controls.Add(explanation)
                        topOffset = explanation.Bottom + gap
                    End If
                    Dim accept As New System.Windows.Forms.Button With {.Text = "Apply", .DialogResult = System.Windows.Forms.DialogResult.OK}
                    Dim reject As New System.Windows.Forms.Button With {.Text = "Cancel", .DialogResult = System.Windows.Forms.DialogResult.Cancel}
                    WordPaneButtons.Style(accept)
                    WordPaneButtons.Style(reject)
                    accept.Location = New System.Drawing.Point(gap, topOffset)
                    dialog.Controls.Add(accept)
                    reject.Location = New System.Drawing.Point(accept.Right + gap, topOffset)
                    dialog.Controls.Add(reject)
                    dialog.CancelButton = reject
                    dialog.ClientSize = New System.Drawing.Size(wide + gap * 2, System.Math.Min(screenArea.Height * 3 \ 4, reject.Bottom + gap))
                    Dim owner = Global.SharedLibrary.SharedLibrary.SharedMethods.ResolveSameThreadDialogOwner()
                    dialog.TopMost = owner Is Nothing
                    If If(owner Is Nothing, dialog.ShowDialog(), dialog.ShowDialog(owner)) <> System.Windows.Forms.DialogResult.OK Then Return
                End Using
            End Using
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("WordAuto.Preview: " & ex.GetType().Name)
            _status.Text = "Preview unavailable."
            Return
        Finally
            _acting = False
        End Try
        If Not _closing AndAlso Not IsDisposed Then Me.BeginInvoke(New System.Action(Sub() ApplyOne(h, returnTo)))
    End Sub

    ' The validated review result is authoritative. Virtualised cards, scrolling
    ' and the one-letter shortcut for individual suggestions are presentation only.
    Private Function SpellingChanges() As AutoSuggestion()
        Return _hints.Where(Function(h) (h.Kind = "spelling" OrElse h.Kind = "grammar") AndAlso Not h.Deep AndAlso h.Other Is Nothing AndAlso
            Not System.String.IsNullOrWhiteSpace(h.Replacement) AndAlso Live(h.Source) AndAlso InReviewScope(h.Source) AndAlso
            h.Offset >= 0 AndAlso Not System.String.IsNullOrEmpty(h.Quote) AndAlso h.Offset <= h.Source.Text.Length - h.Quote.Length AndAlso
            System.String.CompareOrdinal(h.Source.Text, h.Offset, h.Quote, 0, h.Quote.Length) = 0 AndAlso
            Not System.String.Equals(h.Quote, h.Replacement, System.StringComparison.Ordinal)).
            OrderByDescending(Function(h) h.Source.First).ThenByDescending(Function(h) h.Offset).ToArray()
    End Function

    Private Sub RefreshSpelling()
        Dim current = SpellingChanges()
        Dim changed = Not current.SequenceEqual(_shownSpelling)
        If changed Then
            _shownSpelling = current
            _spellingRevision += 1
        End If
        _all.Text = "Accept all spelling and grammar (" & current.Length.ToString() & ")"
        _all.Visible = current.Length > 0
        If changed Then _reviewView?.RefreshView()
    End Sub

    Private Sub ApplyAll(sender As System.Object, e As System.EventArgs)
        Dim current = SpellingChanges()
        If Not current.SequenceEqual(_shownSpelling) Then
            _notice = "Spelling suggestions changed. Check the updated count."
            RequestCardRefresh()
            RefreshSpelling()
            Return
        End If
        ApplyBatch(current, True)
    End Sub

    Private Async Sub ApplyBatch(items As AutoSuggestion(), Optional scoped As System.Boolean = False,
                                 Optional returnTo As EditorPosition = Nothing)
        If _acting OrElse _closing OrElse Not _accepted OrElse items.Length = 0 Then Return
        _acting = True
        _on.Enabled = False
        _pause.Enabled = False
        _settings.Enabled = False
        _rest.Enabled = False
        Dim done As System.Int32 = 0
        Dim suffix As System.String = ""
        Dim warning As System.Boolean = False
        Dim stamp As System.UInt32
        IdleMilliseconds(stamp)
        Try
            If returnTo Is Nothing Then returnTo = CapturePosition()
            For Each h As AutoSuggestion In items
                If _closing OrElse Not _accepted OrElse Not Me.Visible OrElse _configuring Then Exit For
                Dim latest As System.UInt32
                IdleMilliseconds(latest)
                If Globals.ThisAddIn.AutoForegroundBusy() Then
                    returnTo = Nothing
                    suffix = "Another command is running. Wait for it to finish."
                    Exit For
                End If
                If done > 0 AndAlso (latest <> stamp OrElse WaitingInput()) Then
                    returnTo = Nothing
                    suffix = "Stopped for new input."
                    Exit For
                End If
                If scoped AndAlso Not _rest.Checked Then
                    Dim selected = ReviewSelection()
                    Dim bounds = SourceBounds(h.Source)
                    If selected Is Nothing OrElse bounds Is Nothing OrElse selected.Document IsNot Document OrElse
                        selected.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory OrElse
                        bounds.Paragraphs.First.Range.Start <> selected.Range.Paragraphs.First.Range.Start Then
                        suffix = "Stopped outside the current paragraph."
                        Exit For
                    End If
                End If
                ' Apply, Preview, Apply same and Apply all share this final guard.
                If ModelStamp() <> _modelStamp Then
                    suffix = "Review settings changed. Turn review off and on again."
                    System.Diagnostics.Trace.WriteLine("InkyAuto.Apply: review settings changed after validation.")
                    Exit For
                End If
                Dim protectedText As System.String = WordAutoReview.PreserveQuotationMarks(h.Quote, h.Replacement)
                If Not System.String.Equals(protectedText, h.Replacement, System.StringComparison.Ordinal) Then
                    suffix = "Skipped a change to quotation marks."
                    System.Diagnostics.Trace.WriteLine("InkyAuto.Apply: quotation guard blocked a changed proposal.")
                    Exit For
                End If
                Dim outcomeValue As Outcome = ReplaceOnce(h, warning, returnTo)
                If outcomeValue = Outcome.Verified Then
                    done += 1
                Else
                    If outcomeValue = Outcome.Unclear Then
                        returnTo = Nothing
                        _uncertain.Add(h.Identity())
                        Forget(h.Source)
                        suffix = "Result uncertain. Check the passage. No retry."
                    Else
                        suffix = _editStep & "."
                        System.Diagnostics.Trace.WriteLine("WordAuto.Blocked: " & _editStep)
                    End If
                    Exit For
                End If
                If warning OrElse done = items.Length Then Exit For
                Await System.Threading.Tasks.Task.Delay(35)
                Await ThisAddIn.AutoUiThread()
            Next
        Catch ex As System.Exception
            returnTo = Nothing
            suffix = "Stopped. Check the last passage."
        Finally
            _acting = False
            If Not _closing AndAlso Not IsDisposed AndAlso _accepted Then
                _on.Enabled = True
                _pause.Enabled = True
                _settings.Enabled = True
                _rest.Enabled = True
                If warning Then suffix &= " Check Word's Track Changes setting."
                ReportApplied(done, items.Length, suffix)
                _status.Text = _notice
                _freeze = System.DateTime.UtcNow.AddSeconds(3)
                TrimAnchors()
                RequestCardRefresh()
                If done > 0 Then RestorePosition(returnTo)
            End If
        End Try
    End Sub
End Class
