' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: WindowPlacement.vb
' Purpose: Keeps desktop windows visible across monitor / DPI / VDI changes.
' Architecture: Native WinForms geometry helper; no server or application policy.
' =============================================================================
Friend NotInheritable Class WindowPlacement
    Private Sub New()
    End Sub

    Private Shared Function PreferredScreen() As System.Windows.Forms.Screen
        Return System.Windows.Forms.Screen.FromPoint(System.Windows.Forms.Cursor.Position)
    End Function

    Private Shared Function ClampToArea(desired As System.Drawing.Point,
                                         size As System.Drawing.Size,
                                         area As System.Drawing.Rectangle) As System.Drawing.Point
        Dim maximumX As Integer = System.Math.Max(area.Left, area.Right - size.Width)
        Dim maximumY As Integer = System.Math.Max(area.Top, area.Bottom - size.Height)
        Return New System.Drawing.Point(System.Math.Clamp(desired.X, area.Left, maximumX),
                                        System.Math.Clamp(desired.Y, area.Top, maximumY))
    End Function

    Private Shared Function ScreenForSavedBounds(bounds As System.Drawing.Rectangle) As System.Windows.Forms.Screen
        For Each monitor As System.Windows.Forms.Screen In System.Windows.Forms.Screen.AllScreens
            Dim visible As System.Drawing.Rectangle = System.Drawing.Rectangle.Intersect(bounds, monitor.WorkingArea)
            If visible.Width >= System.Math.Min(bounds.Width, 100) AndAlso
               visible.Height >= System.Math.Min(bounds.Height, 100) Then Return monitor
        Next
        Return PreferredScreen()
    End Function

    Friend Shared Function IsMeaningfullyVisible(bounds As System.Drawing.Rectangle) As Boolean
        For Each monitor As System.Windows.Forms.Screen In System.Windows.Forms.Screen.AllScreens
            Dim overlap As System.Drawing.Rectangle = System.Drawing.Rectangle.Intersect(bounds, monitor.WorkingArea)
            If overlap.Width >= System.Math.Min(bounds.Width, 100) AndAlso
               overlap.Height >= System.Math.Min(bounds.Height, 100) Then Return True
        Next
        Return False
    End Function

    Friend Shared Sub RestoreAssistant(window As System.Windows.Forms.Form, config As ClientConfig)
        window.StartPosition = System.Windows.Forms.FormStartPosition.Manual
        If config.AssistantLeft.HasValue AndAlso config.AssistantTop.HasValue Then
            Dim saved As New System.Drawing.Point(config.AssistantLeft.Value, config.AssistantTop.Value)
            Dim savedBounds As New System.Drawing.Rectangle(saved, window.Size)
            Dim area As System.Drawing.Rectangle = ScreenForSavedBounds(savedBounds).WorkingArea
            window.Location = ClampToArea(saved, window.Size, area)
        Else
            CenterOnActiveScreen(window)
        End If
    End Sub

    Friend Shared Sub EnsureVisible(window As System.Windows.Forms.Form)
        Dim screen As System.Windows.Forms.Screen = ScreenForSavedBounds(window.Bounds)
        window.Location = ClampToArea(window.Location, window.Size, screen.WorkingArea)
    End Sub

    Friend Shared Sub CenterOnActiveScreen(window As System.Windows.Forms.Form)
        Dim area As System.Drawing.Rectangle = PreferredScreen().WorkingArea
        Dim target As New System.Drawing.Point(area.Left + (area.Width - window.Width) \ 2,
                                               area.Top + (area.Height - window.Height) \ 2)
        window.StartPosition = System.Windows.Forms.FormStartPosition.Manual
        window.Location = ClampToArea(target, window.Size, area)
    End Sub

    ' ---------------------------------------------------------------- 2.1.18 W925 (DARO UID 2258, BUG-14480)
    ' The windows set their sizes in logical pixels (96 DPI) and WinForms did not scale them (no AutoScaleDimensions):
    ' at 200-250 % display scaling the welcome window was a narrow strip with wrapped text and a scroll bar. Every
    ' window now scales its client and minimum size once by the DPI of its monitor (at most 90 % of the work area);
    ' a later monitor change is handled by Windows/WinForms (PerMonitorV2, suggested rectangle).
    Friend Shared Function DpiFactor(dpi As Integer) As Double
        If dpi <= 0 Then Return 1.0
        Return System.Math.Min(4.0, System.Math.Max(1.0, dpi / 96.0))
    End Function

    ' Pure size rule (SelfTest): logical client size -> device client size, capped to 90 % of the work area.
    Friend Shared Function ScaledClientSize(logical As System.Drawing.Size, factor As Double, workArea As System.Drawing.Rectangle,
                                           nonClient As System.Drawing.Size) As System.Drawing.Size
        Dim f As Double = If(Double.IsNaN(factor), 1.0, System.Math.Min(4.0, System.Math.Max(1.0, factor)))
        Dim maxW As Integer = CInt(System.Math.Floor(workArea.Width * 0.9)) - nonClient.Width
        Dim maxH As Integer = CInt(System.Math.Floor(workArea.Height * 0.9)) - nonClient.Height
        Dim w As Integer = System.Math.Min(maxW, CInt(System.Math.Round(logical.Width * f)))
        Dim h As Integer = System.Math.Min(maxH, CInt(System.Math.Round(logical.Height * f)))
        Return New System.Drawing.Size(System.Math.Max(100, w), System.Math.Max(100, h))
    End Function

    ' Call once in OnLoad, before the base OnLoad centres the window. alreadyScaled = the factor WinForms applied
    ' itself (ContainerControl.AutoScaleFactor; 1 when it did not scale): never scale twice.
    Friend Shared Sub ScaleForDpi(window As System.Windows.Forms.Form, alreadyScaled As Double)
        Dim factor As Double = DpiFactor(window.DeviceDpi) / System.Math.Max(1.0, alreadyScaled)
        If factor <= 1.01 Then Return
        Dim area As System.Drawing.Rectangle = System.Windows.Forms.Screen.FromControl(window).WorkingArea
        Dim nonClient As New System.Drawing.Size(window.Width - window.ClientSize.Width, window.Height - window.ClientSize.Height)
        Dim target As System.Drawing.Size = ScaledClientSize(window.ClientSize, factor, area, nonClient)
        Dim minimum As System.Drawing.Size = window.MinimumSize
        Dim maximum As System.Drawing.Size = window.MaximumSize
        window.MinimumSize = System.Drawing.Size.Empty
        If Not maximum.IsEmpty Then window.MaximumSize = System.Drawing.Size.Empty
        window.ClientSize = target
        If Not minimum.IsEmpty Then
            window.MinimumSize = New System.Drawing.Size(System.Math.Min(CInt(System.Math.Round(minimum.Width * factor)), target.Width + nonClient.Width),
                                                         System.Math.Min(CInt(System.Math.Round(minimum.Height * factor)), target.Height + nonClient.Height))
        End If
        If Not maximum.IsEmpty Then window.MaximumSize = New System.Drawing.Size(target.Width + nonClient.Width, target.Height + nonClient.Height)
        If window.StartPosition = System.Windows.Forms.FormStartPosition.Manual Then EnsureVisible(window)
        ClientLog.Write("dialog.dpi." & window.DeviceDpi.ToString(System.Globalization.CultureInfo.InvariantCulture) & ".px" &
                        target.Width.ToString(System.Globalization.CultureInfo.InvariantCulture) & "x" & target.Height.ToString(System.Globalization.CultureInfo.InvariantCulture))
    End Sub

    Friend Shared Sub CenterOverOwner(window As System.Windows.Forms.Form, owner As System.Windows.Forms.Form)
        Dim area As System.Drawing.Rectangle = System.Windows.Forms.Screen.FromControl(owner).WorkingArea
        Dim target As New System.Drawing.Point(owner.Left + (owner.Width - window.Width) \ 2,
                                               owner.Top + (owner.Height - window.Height) \ 2)
        window.StartPosition = System.Windows.Forms.FormStartPosition.Manual
        window.Location = ClampToArea(target, window.Size, area)
    End Sub
End Class
