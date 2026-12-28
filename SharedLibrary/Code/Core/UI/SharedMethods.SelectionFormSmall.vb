' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: SharedMethods.SelectionFormSmall.vb
' Purpose:
'   Provides a small modal WinForms selection dialog and a helper API
'   (`SharedMethods.SelectValue`) to let the caller choose an integer value from
'   a list of labeled options.
'
' How it works:
'   - `SelectionItem` is a value/display pair; `ToString()` returns `DisplayText`
'     so a `ListBox` can render the item directly.
'   - `SelectionFormSmall` renders a prompt label and a ListBox showing up to five
'     rows initially, then sizes the form based on the computed list height.
'   - Keyboard/mouse handling:
'       - Enter or double-click accepts the current selection (DialogResult.OK).
'       - Escape cancels and resets the result to 0 (DialogResult.Cancel).
'   - `SelectValue` validates input, shows the dialog, and returns `Result`.
'
' Architecture:
'   - Surface: SharedMethods, SelectionItem (VB implementation).
'   - Entry points/helpers: ToString, AcceptCurrentSelection, OnShown.
' =============================================================================

Option Strict On
Option Explicit On

Namespace SharedLibrary
    Partial Public Class SharedMethods

        ''' <summary>
        ''' Represents an item shown in the selection list, pairing display text with an integer value.
        ''' </summary>
        Public Structure SelectionItem
            ''' <summary>Text shown in the UI list.</summary>
            Public ReadOnly DisplayText As String

            ''' <summary>Integer value returned to the caller when selected.</summary>
            Public ReadOnly Value As Integer

            ''' <summary>
            ''' Initializes a new selection item.
            ''' </summary>
            ''' <param name="text">Display text shown to the user.</param>
            ''' <param name="value">Integer value associated with the item.</param>
            Public Sub New(text As String, value As Integer)
                Me.DisplayText = text
                Me.Value = value
            End Sub

            ''' <summary>
            ''' Returns the display text so the ListBox renders the item as intended.
            ''' </summary>
            Public Overrides Function ToString() As String
                Return DisplayText
            End Function
        End Structure

        ''' <summary>
        ''' Modal selection dialog used by <see cref="SelectValue"/> to capture an integer choice from a list.
        ''' </summary>


        Friend NotInheritable Class SelectionFormSmall
            Inherits System.Windows.Forms.Form

            Private ReadOnly _lst As System.Windows.Forms.ListBox
            Private ReadOnly _lbl As System.Windows.Forms.Label
            Private _result As Integer = 0

            ''' <summary>
            ''' When True, the dialog was shown WITHOUT a resolved owner, so it must
            ''' force itself to the foreground on Shown (Windows' foreground lock can
            ''' otherwise keep an ownerless, background/STA dialog behind the active
            ''' Office window). When it has a real owner, ownership handles Z-order and
            ''' this stays False so no TopMost band is applied. Set by SelectValue.
            ''' </summary>
            Friend Property ForceForegroundOnShow As Boolean

            Friend Sub New(items As IReadOnlyList(Of SelectionItem),
                   defaultValue As Integer,
                   promptText As String,
                   Optional headerText As String = Nothing,
                   Optional actionButtonText As String = Nothing,
                   Optional actionButtonValue As Integer = 0,
                   Optional selectionButtonText As System.String = Nothing)

                Const minWidth As Integer = 400
                Const maxWidth As Integer = 900
                Const sidePadding As Integer = 10
                Const actionPadding As Integer = 12
                Const minVisibleRows As Integer = 5
                Const maxVisibleRows As Integer = 18

                Me.SuspendLayout()

                Dim stdFont As New System.Drawing.Font(
            "Segoe UI",
            9.0F,
            System.Drawing.FontStyle.Regular,
            System.Drawing.GraphicsUnit.Point)
                Me.Font = stdFont
                Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font

                If String.IsNullOrWhiteSpace(headerText) Then headerText = AN
                Me.Text = headerText

                Global.SharedLibrary.SharedLibrary.SharedMethods.ApplyStandardDialogIcon(Me)

                Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen
                Me.KeyPreview = True

                _lbl = New System.Windows.Forms.Label With {
            .AutoSize = True,
            .Text = promptText,
            .Location = New System.Drawing.Point(sidePadding, sidePadding),
            .Anchor = System.Windows.Forms.AnchorStyles.Top Or
                      System.Windows.Forms.AnchorStyles.Left Or
                      System.Windows.Forms.AnchorStyles.Right
        }

                _lst = New System.Windows.Forms.ListBox With {
            .IntegralHeight = False,
            .SelectionMode = System.Windows.Forms.SelectionMode.One,
            .Anchor = System.Windows.Forms.AnchorStyles.Top Or
                      System.Windows.Forms.AnchorStyles.Left Or
                      System.Windows.Forms.AnchorStyles.Right
        }

                For Each it In items
                    _lst.Items.Add(it)
                Next

                Dim measuredContentWidth As Integer = minWidth
                Using g As System.Drawing.Graphics = Me.CreateGraphics()
                    Dim maxItemTextWidth As Integer = 0
                    For Each it As SelectionItem In items
                        Dim w As Integer = System.Windows.Forms.TextRenderer.MeasureText(
                    g,
                    it.DisplayText,
                    stdFont,
                    New System.Drawing.Size(Integer.MaxValue, Integer.MaxValue),
                    System.Windows.Forms.TextFormatFlags.SingleLine).Width
                        If w > maxItemTextWidth Then maxItemTextWidth = w
                    Next

                    Dim promptWidth As Integer = System.Windows.Forms.TextRenderer.MeasureText(
                g,
                promptText,
                stdFont,
                New System.Drawing.Size(Integer.MaxValue, Integer.MaxValue),
                System.Windows.Forms.TextFormatFlags.SingleLine).Width

                    Dim actionButtonWidth As Integer = 0
                    If Not String.IsNullOrWhiteSpace(actionButtonText) Then
                        actionButtonWidth = System.Windows.Forms.TextRenderer.MeasureText(
                    g,
                    actionButtonText,
                    stdFont,
                    New System.Drawing.Size(Integer.MaxValue, Integer.MaxValue),
                    System.Windows.Forms.TextFormatFlags.SingleLine).Width + 30
                    End If

                    Dim listChrome As Integer = 35
                    Dim neededClientWidth As Integer =
                Math.Max(Math.Max(promptWidth, maxItemTextWidth + listChrome), actionButtonWidth) + (2 * sidePadding)
                    measuredContentWidth = Math.Max(minWidth, Math.Min(maxWidth, neededClientWidth))
                End Using

                Dim visibleRows As Integer = Math.Min(maxVisibleRows, Math.Max(minVisibleRows, items.Count))
                _lst.ItemHeight = CInt(stdFont.GetHeight())
                Dim desiredListHeight As Integer = _lst.ItemHeight * visibleRows + 9

                If System.String.IsNullOrWhiteSpace(actionButtonText) Then
                    Controls.Add(_lbl)
                    _lbl.MaximumSize = New System.Drawing.Size(measuredContentWidth - (2 * sidePadding), 0)
                    _lst.Location = New System.Drawing.Point(sidePadding, _lbl.Bottom + 10)
                    _lst.Width = measuredContentWidth - (2 * sidePadding)
                    _lst.Height = desiredListHeight
                    Controls.Add(_lst)
                    Me.ClientSize = New System.Drawing.Size(measuredContentWidth, _lst.Top + desiredListHeight + actionPadding)
                    _lst.Anchor = System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Left Or
                                  System.Windows.Forms.AnchorStyles.Right Or System.Windows.Forms.AnchorStyles.Bottom
                    Me.MinimumSize = New System.Drawing.Size(minWidth, Me.Size.Height)
                    AddHandler Me.Resize, Sub()
                                              _lbl.Width = Me.ClientSize.Width - (2 * sidePadding)
                                              _lst.Width = Me.ClientSize.Width - (2 * sidePadding)
                                              Dim newHeight As System.Int32 = Me.ClientSize.Height - _lst.Top - actionPadding
                                              If newHeight > 40 Then _lst.Height = newHeight
                                          End Sub
                Else
                    LayoutWithAction(actionButtonText, actionButtonValue, selectionButtonText, measuredContentWidth, desiredListHeight)
                End If

                AddHandler _lst.KeyDown,
            Sub(s, e)
                If e.KeyCode = System.Windows.Forms.Keys.Enter Then AcceptCurrentSelection()
            End Sub
                AddHandler _lst.DoubleClick, Sub() AcceptCurrentSelection()

                AddHandler Me.KeyDown,
            Sub(sender, e)
                If e.KeyCode = System.Windows.Forms.Keys.Escape Then
                    _result = 0
                    Me.DialogResult = System.Windows.Forms.DialogResult.Cancel
                    Close()
                End If
            End Sub

                AddHandler Me.FormClosing,
            Sub(s, e)
                If Me.DialogResult <> System.Windows.Forms.DialogResult.OK Then _result = 0
            End Sub

                Dim defIdx As Integer = items.ToList().FindIndex(Function(it) it.Value = defaultValue)
                If defIdx >= 0 Then
                    _lst.SelectedIndex = defIdx
                    _result = items(defIdx).Value
                End If

                Me.ResumeLayout(False)
                Me.PerformLayout()
                _lst.Focus()
            End Sub

            ' Let WinForms reserve the actual font-sized header and footer before
            ' assigning the remaining space to the list. No resize-time positioning.
            Private Sub LayoutWithAction(caption As System.String, value As System.Int32,
                                         selectCaption As System.String, initialWidth As System.Int32, listHeight As System.Int32)
                Dim gap = System.Math.Max(8, Me.Font.Height \ 2)
                Dim layout As New System.Windows.Forms.TableLayoutPanel With {
                    .Dock = System.Windows.Forms.DockStyle.Fill, .ColumnCount = 1, .RowCount = 3,
                    .Padding = New System.Windows.Forms.Padding(gap)}
                layout.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100.0F))
                layout.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.AutoSize))
                layout.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100.0F))
                layout.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.AutoSize))
                _lbl.UseMnemonic = False
                _lbl.Dock = System.Windows.Forms.DockStyle.Fill
                _lbl.Margin = New System.Windows.Forms.Padding(0, 0, 0, gap)
                _lst.Margin = System.Windows.Forms.Padding.Empty
                _lst.Dock = System.Windows.Forms.DockStyle.Fill
                _lst.HorizontalScrollbar = True

                Dim explicitSelection = Not System.String.IsNullOrWhiteSpace(selectCaption)
                Dim footer As New System.Windows.Forms.TableLayoutPanel With {
                    .AutoSize = True, .AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink,
                    .Dock = System.Windows.Forms.DockStyle.Fill, .ColumnCount = If(explicitSelection, 3, 1), .RowCount = 1,
                    .Margin = New System.Windows.Forms.Padding(0, gap, 0, 0)}
                footer.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100.0F))
                Dim action As New System.Windows.Forms.Button With {.Text = caption}
                footer.Controls.Add(action, 0, 0)
                If explicitSelection Then
                    footer.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.AutoSize))
                    footer.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.AutoSize))
                    Dim choose As New System.Windows.Forms.Button With {.Text = selectCaption, .Enabled = False}
                    Dim cancel As New System.Windows.Forms.Button With {.Text = "Cancel", .DialogResult = System.Windows.Forms.DialogResult.Cancel}
                    footer.Controls.Add(choose, 1, 0)
                    footer.Controls.Add(cancel, 2, 0)
                    AddHandler _lst.SelectedIndexChanged, Sub() choose.Enabled = _lst.SelectedIndex >= 0 AndAlso
                        DirectCast(_lst.SelectedItem, SelectionItem).Value <> 0
                    AddHandler choose.Click, Sub() AcceptCurrentSelection()
                    Me.CancelButton = cancel
                End If
                For Each button As System.Windows.Forms.Button In footer.Controls
                    button.AutoSize = True
                    button.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink
                    button.Anchor = If(explicitSelection, System.Windows.Forms.AnchorStyles.Left, System.Windows.Forms.AnchorStyles.Right)
                    button.Padding = New System.Windows.Forms.Padding(gap, gap \ 2, gap, gap \ 2)
                    button.Margin = New System.Windows.Forms.Padding(If(button Is action, 0, gap), 0, 0, 0)
                Next
                AddHandler action.Click, Sub()
                                             _result = value
                                             Me.DialogResult = System.Windows.Forms.DialogResult.OK
                                             Close()
                                         End Sub

                layout.Controls.Add(_lbl, 0, 0)
                layout.Controls.Add(_lst, 0, 1)
                layout.Controls.Add(footer, 0, 2)
                Controls.Add(layout)
                Dim footerWidth = 2 * gap
                Dim footerHeight As System.Int32 = 0
                For Each button As System.Windows.Forms.Button In footer.Controls
                    footerWidth += button.PreferredSize.Width + button.Margin.Horizontal
                    footerHeight = System.Math.Max(footerHeight, button.PreferredSize.Height)
                Next
                Dim widthNeeded = System.Math.Max(initialWidth, footerWidth)
                Dim promptHeight = _lbl.GetPreferredSize(New System.Drawing.Size(widthNeeded - 2 * gap, 0)).Height
                Dim chrome = Me.Size - Me.ClientSize
                Me.ClientSize = New System.Drawing.Size(widthNeeded, promptHeight + listHeight + footerHeight + 4 * gap)
                Dim minClientWidth = System.Math.Max(400, footerWidth)
                Dim wrapped = _lbl.GetPreferredSize(New System.Drawing.Size(minClientWidth - 2 * gap, 0)).Height
                Me.MinimumSize = New System.Drawing.Size(minClientWidth + chrome.Width,
                    wrapped + footerHeight + 4 * gap + 3 * _lst.ItemHeight + chrome.Height)
            End Sub

            Private Sub AcceptCurrentSelection()
                If _lst.SelectedIndex >= 0 Then
                    Dim item As SelectionItem = DirectCast(_lst.SelectedItem, SelectionItem)
                    _result = item.Value
                    Me.DialogResult = System.Windows.Forms.DialogResult.OK
                    Close()
                End If
            End Sub

            ''' <summary>
            ''' Surfaces the dialog only when it was shown ownerless (see
            ''' <see cref="ForceForegroundOnShow"/>); owned dialogs rely on ambient
            ''' ownership for correct Z-order per SharedMethods.DialogOwner.vb.
            ''' </summary>
            Protected Overrides Sub OnShown(e As System.EventArgs)
                MyBase.OnShown(e)
                If ForceForegroundOnShow Then
                    SharedMethods.ForceDialogToForeground(Me)
                    SharedMethods.AttachForeignForegroundWatchdog(Me)
                End If
            End Sub

            Friend ReadOnly Property Result As Integer
                Get
                    Return _result
                End Get
            End Property
        End Class



        ''' <summary>
        ''' Shows a modal selection dialog and returns the chosen integer value.
        ''' </summary>
        Public Shared Function SelectValue(items As IEnumerable(Of SelectionItem),
                                   defaultValue As Integer,
                                   Optional prompt As String = "Please choose …",
                                   Optional header As String = Nothing,
                                   Optional owner As System.Windows.Forms.IWin32Window = Nothing,
                                   Optional actionButtonText As String = Nothing,
                                   Optional actionButtonValue As Integer = 0) As Integer

            Return SelectValueWithButtons(items, defaultValue, prompt, header, owner, actionButtonText, actionButtonValue, Nothing)
        End Function

        ' Preserve the existing SelectValue signature and opt in to extra buttons only when requested.
        Public Shared Function SelectValueWithButtons(items As System.Collections.Generic.IEnumerable(Of SelectionItem),
                defaultValue As System.Int32, prompt As System.String, header As System.String,
                owner As System.Windows.Forms.IWin32Window, actionButtonText As System.String,
                actionButtonValue As System.Int32, selectionButtonText As System.String) As System.Int32
            If items Is Nothing Then
                Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("SelectValue Error: Items collection must not be null.")
                Return 0
            End If

            Dim effectiveOwner As System.Windows.Forms.IWin32Window
            If owner IsNot Nothing Then
                ' Caller-supplied owners must be inspected and same-thread filtered too.
                ' Otherwise a foreign (cross-thread/cross-process) owner would be disabled by
                ' ShowDialog and never re-enabled, deadlocking that host window. InspectDialogOwner
                ' also records the attempt in the crash log; IfOwnerOnCurrentThread rejects a
                ' cross-thread owner and falls back to an ownerless dialog.
                OfficeWindowWatchdog.InspectDialogOwner(owner, "SelectValue", "SelectValue")
                effectiveOwner = SharedMethods.IfOwnerOnCurrentThread(owner)
            Else
                effectiveOwner = SharedMethods.ResolveSameThreadDialogOwner()
            End If

            Using frm As New SelectionFormSmall(items.ToList(), defaultValue, prompt, header, actionButtonText, actionButtonValue, selectionButtonText)
                If effectiveOwner IsNot Nothing Then
                    frm.ShowDialog(effectiveOwner)
                Else
                    ' No resolved owner: force the ownerless dialog to the foreground
                    ' on Shown so it does not stay behind the active Office window.
                    frm.ForceForegroundOnShow = True
                    frm.ShowDialog()
                End If
                Return frm.Result
            End Using
        End Function

    End Class
End Namespace
