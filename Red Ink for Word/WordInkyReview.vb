' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' File: WordInkyReview.vb
' Purpose: Bridge the review pane and the shared WebView in Word and Outlook.
' Architecture: Project the native review state and route user actions back to
' the same host handlers used by the Classic controls.
Option Strict On
Option Explicit On
Option Infer On

Partial Friend NotInheritable Class WordAutoPane
    Private _reviewView As WordInkySurface
    Private _reviewName As System.String
    Private _floatingReview As System.Boolean
    Private _cardSerial As System.Int64
    Private _cardRevision As System.Int64
    Private _cardKeys As New System.Collections.Generic.Dictionary(Of System.Windows.Forms.Control, System.Int64)()
    Private _cardActions As New System.Collections.Generic.Dictionary(Of System.Int64, System.Windows.Forms.Button)()
    Private _lastOrder As System.String
    Private _lastTarget As System.Int64

    ' Set up the initial visual layer while the pane is still unattached.
    ' Start WebView2 only after the host has created the real Office window.
    Private Sub PrepareReviewSurface()
        Try
            _reviewView = New WordInkySurface(Me, _layout, AddressOf ReviewPresentation, AddressOf ReviewAction, ReviewHostCaption & ".Review", "Loading Inky Auto…")
            AddHandler _reviewView.DisplayChanged, AddressOf ReviewDisplayChanged
            _reviewView.SetClassicDock(If(_floatingReview, "Dock in " & ReviewHostCaption, "Undock"))
            With _reviewView
                BindReviewHost(_reviewView)
                .Bind("rest", _rest)
                .Bind("content", _content)
                For i As System.Int32 = 0 To _types.Count - 1
                    .Bind("type" & i.ToString(System.Globalization.CultureInfo.InvariantCulture), _types(i))
                Next
                .Watch(_status, _hintCount, _clearHints, _reviewAll, _all, _models, _pause, _settings, _resetIgnored)
                .Watch(_openNote, _retryOpen, _retryGroup)
                .CanRebuildFromNative = True
            End With
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker(ReviewHostCaption.ToUpperInvariant() & "_AUTO_CLASSIC_VIEW", ex.ToString())
            If _reviewView IsNot Nothing Then _reviewView.RestoreClassic(ex)
        End Try
    End Sub

    Private _reviewHostReady As System.Boolean

    Private Sub StartReviewSurface()
        If Not _reviewHostReady AndAlso _pane IsNot Nothing Then
            _reviewHostReady = True
            Global.SharedLibrary.SharedLibrary.InkyDisplay.TrackPane(_host, _pane)
            If _reviewWindow Is Nothing AndAlso
               _pane.DockPosition <> Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionFloating AndAlso
               Global.SharedLibrary.SharedLibrary.InkyDisplay.PrefersWindow(ReviewHostCaption & ".Review") Then ToggleReviewHost(False)
        End If
        If _reviewView Is Nothing Then Return
        ReviewDockChanged(Me, System.EventArgs.Empty)
        _reviewView.Start()
        _reviewView.RefreshView()
    End Sub

    Private Sub DetachReviewSurface(pane As Microsoft.Office.Tools.CustomTaskPane)
        _reviewHostReady = False
        ReleaseReviewWindow()
        RemoveHandler pane.DockPositionChanged, AddressOf ReviewDockChanged
    End Sub

    Private Sub DisposeReviewSurface()
        ReleaseReviewWindow()
        _cardKeys.Clear()
        _cardActions.Clear()
    End Sub

    Private Sub SyncReviewSurface(target As AutoSuggestion, follow As System.Boolean)
        UpdateReviewCards(target, follow)
    End Sub

    Private Sub ReviewDisplayChanged(sender As System.Object, e As System.EventArgs)
        If _closing Then Return
        If Not _reviewView.Active Then
            FitCards(Me, System.EventArgs.Empty)
            Return
        End If
        _lastOrder = Nothing
        UpdateReviewCards(_viewHint)
    End Sub

    ' Only Word has a second document tab. Omitted by the compiler in Outlook.
    Partial Private Sub FloatingReviewSize(area As System.Drawing.Rectangle, ByRef widthWanted As System.Int32, ByRef heightWanted As System.Int32)
    End Sub

    Partial Private Sub SizeOfficeReview()
    End Sub

    Partial Private Sub ReviewRedocked()
    End Sub

    Private Sub ReviewDockChanged(sender As System.Object, e As System.EventArgs)
        If _closing OrElse _pane Is Nothing Then Return
        Try
            _floatingReview = _reviewWindow IsNot Nothing OrElse
                _pane.DockPosition = Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionFloating
            If sender Is _pane AndAlso _reviewHostReady AndAlso Not _movingReview AndAlso _reviewWindow Is Nothing AndAlso _pane.Visible Then
                Global.SharedLibrary.SharedLibrary.InkyDisplay.RememberHost(ReviewHostCaption & ".Review", _floatingReview)
                If _floatingReview Then SizeOfficeReview()
                If Not _floatingReview Then
                    _reviewColumn.Restore()
                    ReviewRedocked()
                End If
            End If
            If _floatingReview Then _reviewName = ReviewItemName()
            If _reviewView IsNot Nothing Then
                _reviewView.SetClassicDock(If(_floatingReview, "Dock in " & ReviewHostCaption, "Undock"))
                _reviewView.RefreshView()
            End If
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker(ReviewHostCaption.ToUpperInvariant() & "_AUTO_DOCK", ex.ToString())
        End Try
    End Sub

    Private Sub ShowReviewWindow()
        If _reviewWindow.WindowState = System.Windows.Forms.FormWindowState.Minimized Then
            _reviewWindow.WindowState = System.Windows.Forms.FormWindowState.Normal
        End If
        Global.SharedLibrary.SharedLibrary.SharedMethods.EnsureVisibleOnScreen(_reviewWindow)
        PresentReviewWindow()
        _reviewWindow.Activate()
    End Sub

    Private Sub HideReview()
        If _reviewWindow IsNot Nothing Then
            _reviewWindow.Hide()
        Else
            _pane.Visible = False
        End If
    End Sub

    Private Sub ReviewWindowClosing(sender As System.Object, e As System.Windows.Forms.FormClosingEventArgs)
        If _closing OrElse Globals.ThisAddIn.IsHostModelessClosing OrElse sender IsNot _reviewWindow Then Return
        If e.CloseReason = System.Windows.Forms.CloseReason.UserClosing Then
            e.Cancel = True
            HideReview()
        End If
    End Sub

    Private Sub ReleaseReviewWindow()
        Dim previous = _reviewWindow
        _reviewWindow = Nothing
        If previous Is Nothing OrElse previous.IsDisposed Then Return
        RemoveHandler previous.VisibleChanged, AddressOf ReviewVisibilityChanged
        RemoveHandler previous.Resize, AddressOf ReviewVisibilityChanged
        RemoveHandler previous.FormClosing, AddressOf ReviewWindowClosing
        If Me.Parent Is previous Then previous.Controls.Remove(Me)
        If Not previous.Disposing Then previous.Dispose()
    End Sub

    Private Sub ToggleReviewHost(Optional remember As System.Boolean = True)
        If _movingReview OrElse _closing OrElse _pane Is Nothing OrElse _host Is Nothing Then Return
        _movingReview = True
        Try
            If _reviewWindow IsNot Nothing Then
                _pane.Visible = True
                If Not _pane.Visible Then Throw New System.InvalidOperationException(ReviewHostCaption & " did not show the review pane.")
                _host.Controls.Add(Me)
                ReleaseReviewWindow()
                _reviewColumn.Restore()
            ElseIf _pane.DockPosition = Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionFloating Then
                ' Office also supports floating a task pane manually from its own title bar.
                _pane.DockPosition = Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionRight
                _reviewColumn.Restore()
            Else
                _reviewColumn.Flush()
                Dim area = System.Windows.Forms.Screen.FromControl(Me).WorkingArea
                Dim widthWanted = System.Math.Min(Me.Font.Height * 39, area.Width * 3 \ 4)
                Dim heightWanted = System.Math.Min(Me.Font.Height * 52, area.Height * 4 \ 5)
                FloatingReviewSize(area, widthWanted, heightWanted)
                _reviewWindow = New System.Windows.Forms.Form With {
                    .Text = "Inky Auto", .Font = Me.Font,
                    .StartPosition = System.Windows.Forms.FormStartPosition.Manual,
                    .MinimumSize = New System.Drawing.Size(System.Math.Min(widthWanted, Me.Font.Height * 18), System.Math.Min(heightWanted, Me.Font.Height * 22)),
                    .Bounds = New System.Drawing.Rectangle(area.Right - widthWanted - 16,
                        area.Top + (area.Height - heightWanted) \ 2, widthWanted, heightWanted)}
                Global.SharedLibrary.SharedLibrary.SharedMethods.ApplyStandardDialogIcon(_reviewWindow)
                Global.SharedLibrary.SharedLibrary.InkyDisplay.TrackWindow(_reviewWindow)
                AddHandler _reviewWindow.VisibleChanged, AddressOf ReviewVisibilityChanged
                AddHandler _reviewWindow.Resize, AddressOf ReviewVisibilityChanged
                AddHandler _reviewWindow.FormClosing, AddressOf ReviewWindowClosing
                _reviewWindow.Controls.Add(Me)
                ShowReviewWindow()
                _pane.Visible = False
            End If
            If remember AndAlso _reviewWindow Is Nothing Then ReviewRedocked()
            If remember AndAlso ReviewHostVisible() Then
                Global.SharedLibrary.SharedLibrary.InkyDisplay.RememberHost(ReviewHostCaption & ".Review", _reviewWindow IsNot Nothing)
            End If
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker(ReviewHostCaption.ToUpperInvariant() & "_AUTO_DOCK", ex.ToString())
            Try
                If _reviewWindow IsNot Nothing AndAlso _reviewWindow.Visible AndAlso Me.Parent Is _reviewWindow Then
                    _pane.Visible = False
                Else
                    _host.Controls.Add(Me)
                    ReleaseReviewWindow()
                    _pane.Visible = True
                End If
            Catch restoreError As System.Exception
                Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker(ReviewHostCaption.ToUpperInvariant() & "_AUTO_RESTORE", restoreError.ToString())
            End Try
            _status.Text = ReviewHostCaption & " could not change the review window layout."
        Finally
            _movingReview = False
            ReviewDockChanged(Me, System.EventArgs.Empty)
            ViewChanged(Me, System.EventArgs.Empty)
        End Try
    End Sub

    Private Function ReviewPresentation() As System.Object
        Return New With {
            .mode = "review", .host = ReviewHostCaption, .mail = ReviewHostState(),
            .onLabel = _on.Text, .name = _reviewName, .floating = _floatingReview,
            .status = _status.Text, .count = _hintCount.Text, .moreHints = _moreHints.Visible, .cardRevision = _cardRevision, .settings = _configuring,
            .progress = If(HasProgressCaption(), New With {.first = _progressFirst, .second = _progressSecond,
                .detail = _progressDetail, .attention = _progressAttention}, Nothing),
            .canConfigure = _settings.Enabled, .models = _models.Text,
            .openChecks = If(_openChecks.Length = 0, Nothing, New With {
                .version = _openVersion, .proof = _openProof, .content = _openContent,
                .detail = OpenCheckText(), .count = _openChecks.Length,
                .proofError = CheckFailedIn(False), .contentError = CheckFailedIn(True),
                .technical = _openIndex >= 0 AndAlso (_openWarning <> "" OrElse CheckFailed(_openChecks(_openIndex).Problem)),
                .canRetry = CanRetryChecks(False), .canRetryAll = CanRetryChecks(True)}),
            .canClear = CanClearHints(),
            .canReviewAll = CanReviewAll(), .reviewingAll = _manualScan,
            .pause = _pause.Text, .canPause = _pause.Enabled,
            .apply = _all.Text, .applyTip = _clearTip.GetToolTip(_all), .spellingRevision = _spellingRevision, .canApply = _all.Visible AndAlso _all.Enabled AndAlso Not _acting,
            .reset = _resetIgnored.Text, .canReset = _resetIgnored.Enabled,
            .idle = _idleDelay.Value, .proof = _proofDelay.Value, .deep = _contentDelay.Value,
            .goal = _goal.Text, .guidance = _guidance.Text}
    End Function

    Private Shared Sub ReviewInterval(field As System.Windows.Forms.NumericUpDown, token As Newtonsoft.Json.Linq.JToken)
        If token.Type <> Newtonsoft.Json.Linq.JTokenType.Integer Then Return
        Dim value = CDec(token)
        If value >= field.Minimum AndAlso value <= field.Maximum Then field.Value = value
    End Sub

    Private Sub ReviewAction(key As System.String, data As Newtonsoft.Json.Linq.JObject)
        If _closing OrElse _movingReview OrElse IsDisposed OrElse _pane Is Nothing OrElse Not ReviewHostVisible() Then Return
        Select Case key
            Case "hide"
                HideReview()
            Case "detach"
                If Not _acting Then ToggleReviewHost()
            Case "settings"
                If _settings.Enabled AndAlso Not _acting AndAlso _configuring <> CBool(data("value")) Then _settings.PerformClick()
            Case "showContent", "showSpelling", "previousPassage", "nextPassage", "showPassage", "retryPassage", "retryOpen", "closePassage"
                Dim token = data("version")
                Dim expected As System.Int64
                If token IsNot Nothing AndAlso token.Type = Newtonsoft.Json.Linq.JTokenType.Integer AndAlso
                    System.Int64.TryParse(token.ToString(), expected) AndAlso expected = _openVersion Then QueuePassage(key, expected)
            Case "clearHints"
                ClearHintsClick(Me, System.EventArgs.Empty)
            Case "moreHints"
                MoreHintsClick(Me, System.EventArgs.Empty)
            Case "reviewAll"
                ReviewAllClick(Me, System.EventArgs.Empty)
            Case "pause"
                If _pause.Enabled Then _pause.PerformClick()
            Case "reset"
                If _configuring AndAlso _resetIgnored.Enabled Then _resetIgnored.PerformClick()
            Case "fields"
                If Not _configuring Then Return
                ReviewInterval(_idleDelay, data("idle"))
                ReviewInterval(_proofDelay, data("proof"))
                ReviewInterval(_contentDelay, data("deep"))
                Dim goal As System.String = CStr(data("goal"))
                Dim guidance As System.String = CStr(data("guidance"))
                If goal.Length <= _goal.MaxLength AndAlso guidance.Length <= _guidance.MaxLength Then
                    _goal.Text = goal
                    _guidance.Text = guidance
                End If
            Case "apply", "card"
                If _configuring OrElse _acting OrElse Not _accepted Then Return
                If Not IsTarget() Then
                    ReportCardIssue("Return to the document you were reviewing and try again.")
                    Return
                End If
                If key = "apply" Then
                    If data("spellingRevision") IsNot Nothing AndAlso CLng(data("spellingRevision")) = _spellingRevision AndAlso
                       _all.Visible Then
                        _all.PerformClick()
                    Else
                        _notice = "Suggestions changed. Check the updated correction count."
                        RequestCardRefresh()
                        _reviewView?.RefreshView()
                    End If
                Else
                    Dim button As System.Windows.Forms.Button = Nothing
                    If _cardActions.TryGetValue(CLng(data("id")), button) AndAlso Not button.IsDisposed Then
                        button.PerformClick()
                    Else
                        ReportCardIssue("The suggestions have changed. Choose the current card.")
                    End If
                End If
            Case Else
                ReviewHostAction(key, data)
        End Select
    End Sub

    ' IDs follow actual control instances, never list positions or model text.
    ' Disposal invalidates a queued click. Native actions still validate live ranges,
    ' matching occurrences, scope and the active editor before editing.
    Private Function CardKey(item As System.Windows.Forms.Control, current As System.Collections.Generic.Dictionary(Of System.Windows.Forms.Control, System.Int64)) As System.Int64
        Dim id As System.Int64
        If Not _cardKeys.TryGetValue(item, id) Then
            _cardSerial += 1
            id = _cardSerial
        End If
        current.Add(item, id)
        Return id
    End Function

    Private Sub UpdateReviewCards(target As AutoSuggestion, Optional follow As System.Boolean = False)
        If _reviewView Is Nothing OrElse Not _reviewView.Active OrElse _closing Then Return
        Try
            Dim order As New System.Collections.Generic.List(Of System.Int64)()
            Dim current As New System.Collections.Generic.Dictionary(Of System.Windows.Forms.Control, System.Int64)()
            Dim focus As System.Int64 = 0
            Dim selected As System.Windows.Forms.Control = Nothing
            If target IsNot Nothing Then _views.TryGetValue(target, selected)
            For Each tile As System.Windows.Forms.Control In _cards.Controls
                If tile Is _summaryTile Then Continue For
                Dim id = CardKey(tile, current)
                order.Add(id)
                If tile Is selected Then focus = id
            Next
            Dim stamp As System.String = System.String.Join(",", order) & "|" & _hintCount.Text & "|" & _moreHints.Visible.ToString()
            If _lastOrder IsNot Nothing AndAlso _lastOrder = stamp Then
                If _lastTarget <> focus OrElse follow Then _reviewView.Post(New With {.target = focus, .follow = follow, .revision = _cardRevision})
                _lastTarget = focus
                Return
            End If
            Dim actions As New System.Collections.Generic.Dictionary(Of System.Int64, System.Windows.Forms.Button)()
            Dim cards As New System.Collections.Generic.List(Of System.Object)()
            For Each tile As System.Windows.Forms.Control In _cards.Controls
                If tile Is _summaryTile Then Continue For
                Dim lines As New System.Collections.Generic.List(Of System.Object)()
                Dim buttons As New System.Collections.Generic.List(Of System.Object)()
                For Each child As System.Windows.Forms.Control In tile.Controls
                    If TypeOf child Is HintHeading Then
                        lines.Add(DirectCast(child, HintHeading).DisplayRuns())
                    ElseIf TypeOf child Is System.Windows.Forms.Label Then
                        lines.Add(New System.Object() {New With {.text = child.Text, .style = 0}})
                    Else
                        For Each item As System.Windows.Forms.Control In child.Controls
                            Dim button = TryCast(item, System.Windows.Forms.Button)
                            If button Is Nothing Then Continue For
                            Dim id = CardKey(button, current)
                            actions.Add(id, button)
                            buttons.Add(New With {.id = id, .caption = button.Text})
                        Next
                    End If
                Next
                cards.Add(New With {.id = current(tile), .lines = lines, .buttons = buttons})
            Next
            _cardKeys = current
            _cardActions = actions
            _cardRevision += 1
            _lastOrder = stamp
            _lastTarget = focus
            ' Post content and the matching header in one WebView message.
            _reviewView.Post(New With {.cards = cards, .target = focus, .revision = _cardRevision, .follow = follow,
                .count = _hintCount.Text, .moreHints = _moreHints.Visible})
            _reviewView.RefreshView()
        Catch ex As System.Exception
            _reviewView.RestoreClassic(ex)
        End Try
    End Sub
End Class
