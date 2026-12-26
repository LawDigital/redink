' Part of "Red Ink"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
Option Strict On
Option Explicit On
Option Infer On

Namespace My
    Partial Friend NotInheritable Class MySettings
        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("")>
        Public Property InkyWindowHosts As System.String
            Get
                Return CStr(Me(NameOf(InkyWindowHosts)))
            End Get
            Set(value As System.String)
                Me(NameOf(InkyWindowHosts)) = value
            End Set
        End Property

        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("")>
        Public Property InkyClassicViews As System.String
            Get
                Return CStr(Me(NameOf(InkyClassicViews)))
            End Get
            Set(value As System.String)
                Me(NameOf(InkyClassicViews)) = value
            End Set
        End Property

        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("0")>
        Public Property InkyViewPercent As System.Int32
            Get
                Return CInt(Me(NameOf(InkyViewPercent)))
            End Get
            Set(value As System.Int32)
                Me(NameOf(InkyViewPercent)) = value
            End Set
        End Property
    End Class
End Namespace

Namespace SharedLibrary
    ' One preference per Office application and feature, independent of pane/window lifetime.
    Public NotInheritable Class InkyDisplay
        Private Sub New()
        End Sub

        Public Shared Event ScaleChanged As System.EventHandler
        Private Shared _scale As System.Int32 = 95

        Public Shared ReadOnly Property Scale As System.Int32
            Get
                Return _scale
            End Get
        End Property

        Private Shared Function ValidScale(value As System.Int32) As System.Boolean
            Return value >= 80 AndAlso value <= 130 AndAlso value Mod 5 = 0
        End Function

        Public Shared Sub LoadScale(previous As System.Int32)
            Try
                Dim saved As System.Int32 = My.Settings.InkyViewPercent
                If ValidScale(saved) Then
                    _scale = saved
                ElseIf ValidScale(previous) AndAlso previous <> 95 AndAlso _scale <> previous Then
                    ' Existing Word/Outlook installations stored the percentage in the add-in.
                    _scale = previous
                    RaiseEvent ScaleChanged(Nothing, System.EventArgs.Empty)
                End If
            Catch ex As System.Exception
                RiCrashLogger.LogMarker("INKY_SCALE_READ", ex.ToString())
            End Try
        End Sub

        Public Shared Function SetScale(value As System.Int32) As System.Boolean
            If Not ValidScale(value) Then Return False
            If value = _scale Then Return True
            Try
                Dim previous As System.Int32 = My.Settings.InkyViewPercent
                Try
                    My.Settings.InkyViewPercent = value
                    My.Settings.Save()
                Catch
                    My.Settings.InkyViewPercent = previous
                    Throw
                End Try
            Catch ex As System.Exception
                RiCrashLogger.LogMarker("INKY_SCALE_SAVE", ex.ToString())
                Return False
            End Try
            _scale = value
            RaiseEvent ScaleChanged(Nothing, System.EventArgs.Empty)
            Return True
        End Function

        ' Store explicit choices only. A failed transition, Office shutdown, or
        ' temporary unavailability of a task pane must never change the preference.
        Public Shared Function PrefersWindow(feature As System.String, Optional defaultWindow As System.Boolean = False) As System.Boolean
            Try
                For Each item As System.String In If(My.Settings.InkyWindowHosts, "").Split("|"c)
                    If item = feature & "=window" Then Return True
                    If item = feature & "=pane" Then Return False
                Next
            Catch ex As System.Exception
                RiCrashLogger.LogMarker("INKY_HOST_READ", ex.ToString())
            End Try
            Return defaultWindow
        End Function

        <System.ThreadStatic>
        Private Shared _recoveringPane As System.Boolean

        Public Shared Sub RememberHost(feature As System.String, floating As System.Boolean)
            If _recoveringPane Then Return
            Try
                Dim previous As System.String = My.Settings.InkyWindowHosts
                Dim items As New System.Collections.Generic.SortedSet(Of System.String)(
                    If(previous, "").Split(New System.Char() {"|"c}, System.StringSplitOptions.RemoveEmptyEntries),
                    System.StringComparer.Ordinal)
                items.Remove(feature & "=window")
                items.Remove(feature & "=pane")
                items.Add(feature & If(floating, "=window", "=pane"))
                Dim value As System.String = System.String.Join("|", items)
                If value = previous Then Return
                Try
                    My.Settings.InkyWindowHosts = value
                    My.Settings.Save()
                Catch
                    My.Settings.InkyWindowHosts = previous
                    Throw
                End Try
            Catch ex As System.Exception
                RiCrashLogger.LogMarker("INKY_HOST_SAVE", ex.ToString())
                SharedMethods.ShowCustomMessageBox("Could not save the pane or window preference.")
            End Try
        End Sub

        ' The subscription follows the form, not an Office document or the
        ' current monitor. Re-evaluate the working area after Windows settles.
        Public Shared Sub TrackWindow(form As System.Windows.Forms.Form)
            Dim listener As New WindowDisplay(form)
        End Sub

        Public Shared Sub TrackPane(host As System.Windows.Forms.Control, pane As Microsoft.Office.Tools.CustomTaskPane)
            Dim listener As New WindowDisplay(host, pane)
        End Sub

        Private NotInheritable Class WindowDisplay
            Private ReadOnly _control As System.Windows.Forms.Control
            Private ReadOnly _pane As Microsoft.Office.Tools.CustomTaskPane
            Private ReadOnly _form As System.Windows.Forms.Form
            Private ReadOnly _timer As New System.Windows.Forms.Timer With {.Interval = 180}
            Private _minimum As System.Drawing.Size
            Private _lastLimit As System.Drawing.Size
            Private _state As System.Windows.Forms.FormWindowState

            Friend Sub New(control As System.Windows.Forms.Control, Optional pane As Microsoft.Office.Tools.CustomTaskPane = Nothing)
                _control = control
                _pane = pane
                _form = TryCast(control, System.Windows.Forms.Form)
                AddHandler _timer.Tick, AddressOf Fit
                AddHandler control.Disposed, AddressOf Release
                AddHandler control.VisibleChanged, AddressOf Schedule
                If _form IsNot Nothing Then
                    _minimum = _form.MinimumSize
                    _state = _form.WindowState
                    AddHandler _form.ResizeEnd, AddressOf Schedule
                    AddHandler _form.Resize, AddressOf StateChanged
                    AddHandler _form.DpiChanged, AddressOf DpiChanged
                Else
                    AddHandler control.DpiChangedAfterParent, AddressOf Schedule
                End If
                AddHandler Microsoft.Win32.SystemEvents.DisplaySettingsChanged, AddressOf Schedule
                AddHandler Microsoft.Win32.SystemEvents.UserPreferenceChanged, AddressOf PreferencesChanged
                Schedule(control, System.EventArgs.Empty)
            End Sub

            Private Sub StateChanged(sender As System.Object, e As System.EventArgs)
                If _state = _form.WindowState Then Return
                _state = _form.WindowState
                Schedule(sender, e)
            End Sub

            Private Sub PreferencesChanged(sender As System.Object, e As Microsoft.Win32.UserPreferenceChangedEventArgs)
                If e.Category = Microsoft.Win32.UserPreferenceCategory.Desktop OrElse e.Category = Microsoft.Win32.UserPreferenceCategory.Window OrElse
                   e.Category = Microsoft.Win32.UserPreferenceCategory.General Then Schedule(sender, e)
            End Sub

            Private Sub DpiChanged(sender As System.Object, e As System.Windows.Forms.DpiChangedEventArgs)
                If e.DeviceDpiOld > 0 AndAlso e.DeviceDpiNew > 0 Then
                    Dim factor = e.DeviceDpiNew / CDbl(e.DeviceDpiOld)
                    _minimum = New System.Drawing.Size(CInt(_minimum.Width * factor), CInt(_minimum.Height * factor))
                End If
                Schedule(sender, e)
            End Sub

            Private Sub Schedule(sender As System.Object, e As System.EventArgs)
                If _control.IsDisposed OrElse _control.Disposing OrElse Not _control.IsHandleCreated Then Return
                Try
                    If _control.InvokeRequired Then
                        _control.BeginInvoke(New System.Action(AddressOf Restart))
                    Else
                        Restart()
                    End If
                Catch ex As System.InvalidOperationException
                    System.Diagnostics.Trace.WriteLine("Inky display notification: " & ex.Message)
                End Try
            End Sub

            Private Sub Restart()
                If _control.IsDisposed OrElse _control.Disposing Then Return
                _timer.Stop()
                If _control.Visible Then _timer.Start()
            End Sub

            Private Sub Fit(sender As System.Object, e As System.EventArgs)
                _timer.Stop()
                If _control.IsDisposed OrElse _control.Disposing OrElse Not _control.Visible OrElse Not _control.IsHandleCreated Then Return
                Try
                    Using context As System.IDisposable = WebView2DpiHost.MatchWindow(_control)
                        If _pane IsNot Nothing Then
                            FitPane()
                            Return
                        End If
                        If _form.WindowState <> System.Windows.Forms.FormWindowState.Normal Then Return
                        Dim area = System.Windows.Forms.Screen.FromRectangle(_form.Bounds).WorkingArea
                        If area.Width <= 0 OrElse area.Height <= 0 Then Return
                        If _form.MinimumSize <> _lastLimit Then _minimum = _form.MinimumSize
                        _lastLimit = New System.Drawing.Size(System.Math.Min(_minimum.Width, area.Width), System.Math.Min(_minimum.Height, area.Height))
                        If _form.MinimumSize <> _lastLimit Then _form.MinimumSize = _lastLimit
                        SharedMethods.EnsureVisibleOnScreen(_form)
                        _form.PerformLayout()
                    End Using
                Catch ex As System.Exception
                    RiCrashLogger.LogMarker("INKY_DISPLAY_FIT", ex.ToString())
                End Try
            End Sub

            Private Sub FitPane()
                If Not _pane.Visible Then Return
                Dim root As System.IntPtr = NativeMethods.GetAncestor(_control.Handle, 2UI)
                If root = System.IntPtr.Zero OrElse NativeMethods.IsIconic(root) OrElse Not NativeMethods.IsWindowVisible(root) Then Return
                Dim bounds As System.Drawing.Rectangle = _control.RectangleToScreen(_control.ClientRectangle)
                If bounds.Width < 1 OrElse bounds.Height < 1 Then Return
                Dim area As System.Drawing.Rectangle = System.Windows.Forms.Screen.FromRectangle(bounds).WorkingArea
                If area.Width < 100 OrElse area.Height < 100 Then Return
                Select Case _pane.DockPosition
                    Case Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionFloating
                        ' Office owns this HWND. Request a safe dock through its API
                        ' if no monitor can reach the pane after a display change.
                        Dim overlap = System.Drawing.Rectangle.Intersect(bounds, area)
                        If overlap.Width < System.Math.Min(60, bounds.Width) OrElse overlap.Height < System.Math.Min(40, bounds.Height) OrElse bounds.Top < area.Top - 30 Then
                            _recoveringPane = True
                            Try
                                _pane.DockPosition = Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionRight
                                RiCrashLogger.LogMarker("INKY_PANE_RECOVERED", "Floating Office pane outside the available desktop.")
                            Finally
                                _recoveringPane = False
                            End Try
                        Else
                            If _pane.Width > area.Width Then _pane.Width = area.Width * 9 \ 10
                            If _pane.Height > area.Height Then _pane.Height = area.Height * 9 \ 10
                        End If
                    Case Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionLeft, Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionRight
                        If _pane.Width > area.Width * 2 \ 3 Then _pane.Width = area.Width \ 2
                    Case Else
                        If _pane.Height > area.Height * 2 \ 3 Then _pane.Height = area.Height \ 2
                End Select
                _control.PerformLayout()
            End Sub

            Private Sub Release(sender As System.Object, e As System.EventArgs)
                RemoveHandler Microsoft.Win32.SystemEvents.DisplaySettingsChanged, AddressOf Schedule
                RemoveHandler Microsoft.Win32.SystemEvents.UserPreferenceChanged, AddressOf PreferencesChanged
                RemoveHandler _control.VisibleChanged, AddressOf Schedule
                RemoveHandler _control.Disposed, AddressOf Release
                If _form IsNot Nothing Then
                    RemoveHandler _form.ResizeEnd, AddressOf Schedule
                    RemoveHandler _form.Resize, AddressOf StateChanged
                    RemoveHandler _form.DpiChanged, AddressOf DpiChanged
                Else
                    RemoveHandler _control.DpiChangedAfterParent, AddressOf Schedule
                End If
                _timer.Dispose()
            End Sub
        End Class

        Private Shared Function Choices() As System.Collections.Generic.SortedSet(Of System.String)
            Return New System.Collections.Generic.SortedSet(Of System.String)(
                If(My.Settings.InkyClassicViews, "").Split(New System.Char() {"|"c}, System.StringSplitOptions.RemoveEmptyEntries),
                System.StringComparer.Ordinal)
        End Function

        Public Shared Function IsClassic(feature As System.String) As System.Boolean
            Try
                Return Choices().Contains(feature)
            Catch ex As System.Exception
                RiCrashLogger.LogMarker("INKY_VIEW_READ", ex.ToString())
                Return False
            End Try
        End Function

        Public Shared Function Remember(feature As System.String, classic As System.Boolean) As System.Boolean
            Try
                Dim selected = Choices()
                If classic Then
                    If Not selected.Add(feature) Then Return True
                ElseIf Not selected.Remove(feature) Then
                    Return True
                End If
                Dim previous As System.String = My.Settings.InkyClassicViews
                Try
                    My.Settings.InkyClassicViews = System.String.Join("|", selected)
                    My.Settings.Save()
                Catch
                    My.Settings.InkyClassicViews = previous
                    Throw
                End Try
                Return True
            Catch ex As System.Exception
                RiCrashLogger.LogMarker("INKY_VIEW_SAVE", ex.ToString())
                Return False
            End Try
        End Function
    End Class
End Namespace
