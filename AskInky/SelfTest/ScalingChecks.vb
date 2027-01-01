' Part of "Red Ink" (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
' 2.1.34 W1040: display scaling of 150, 200 and 250 % (144, 192, 240 DPI) without such a screen. Size and position are
' calculated for several screens; the native progress window is drawn into a picture in memory. No window is shown.
Imports AskInky

Friend Module ScalingChecks
    Friend Sub Run(check As System.Action(Of String, Boolean))
        Dim nonClient As New System.Drawing.Size(16, 39)
        Dim screens = {New System.Drawing.Rectangle(0, 0, 1920, 1040), New System.Drawing.Rectangle(0, 0, 2560, 1400),
                       New System.Drawing.Rectangle(-3840, -300, 3840, 2100)}        ' the last one stands left of and above the main screen
        For Each dpi As Integer In {96, 144, 192, 240}
            Dim factor As Double = WindowPlacement.DpiFactor(dpi)
            Dim sizeOk As Boolean = factor = dpi / 96.0, placeOk As Boolean = True, fitOk As Boolean = True
            For Each area As System.Drawing.Rectangle In screens
                For Each logical In {New System.Drawing.Size(600, 710), New System.Drawing.Size(480, 620), New System.Drawing.Size(760, 580)}
                    Dim client = WindowPlacement.ScaledClientSize(logical, factor, area, nonClient)
                    Dim outer As New System.Drawing.Size(client.Width + nonClient.Width, client.Height + nonClient.Height)
                    Dim wantedW As Integer = CInt(System.Math.Round(logical.Width * factor)), wantedH As Integer = CInt(System.Math.Round(logical.Height * factor))
                    Dim roomW As Integer = CInt(System.Math.Floor(area.Width * 0.9)), roomH As Integer = CInt(System.Math.Floor(area.Height * 0.9))
                    sizeOk = sizeOk AndAlso (client.Width = wantedW OrElse (outer.Width = roomW AndAlso wantedW > client.Width)) AndAlso
                             (client.Height = wantedH OrElse (outer.Height = roomH AndAlso wantedH > client.Height))
                    ' wherever the window was before: afterwards it lies completely on the screen, and it moves only when it must
                    For Each old In {New System.Drawing.Point(area.Left - 500, area.Top - 500), New System.Drawing.Point(area.Right - 60, area.Bottom - 60),
                                     New System.Drawing.Point(area.Left + 10, area.Top + 10)}
                        Dim placed As New System.Drawing.Rectangle(WindowPlacement.ClampToArea(old, outer, area), outer)
                        placeOk = placeOk AndAlso area.Contains(placed) AndAlso (Not area.Contains(New System.Drawing.Rectangle(old, outer)) OrElse placed.Location = old)
                    Next
                Next
                Dim fit = WebDialog.FitClientSize(480, 300, factor, area, nonClient)
                fitOk = fitOk AndAlso fit.Width = System.Math.Min(CInt(480 * factor), CInt(System.Math.Floor(area.Width * 0.9)) - 16) AndAlso
                        fit.Height = System.Math.Min(CInt(300 * factor) + 2, CInt(System.Math.Floor(area.Height * 0.85)) - 39)
            Next
            check("scaling " & dpi & " DPI: windows grow by the factor, at most to 90 % of the screen", sizeOk)
            check("scaling " & dpi & " DPI: a window lies completely on its screen, also left of the main screen", placeOk)
            check("scaling " & dpi & " DPI: a question window takes the size of its content", fitOk)
            Dim drawn = DrawnBounds(factor)
            Dim side As Integer = CInt(120 * factor), ring As Double = 107 * factor      ' 120 - 18 for the ring, 5 for its line
            check("scaling " & dpi & " DPI: progress window drawn in memory, ring grows by the factor and stays inside (" & drawn.ToString() & ")",
                  System.Math.Abs(drawn.Width - ring) <= 4 AndAlso System.Math.Abs(drawn.Height - ring) <= 4 AndAlso drawn.Left > 0 AndAlso drawn.Top > 0 AndAlso
                  drawn.Right < side AndAlso drawn.Bottom < side AndAlso System.Math.Abs(drawn.Left + drawn.Right - side) <= 3 AndAlso System.Math.Abs(drawn.Top + drawn.Bottom - side) <= 3)
        Next
    End Sub

    ' The rectangle of everything in the picture that is not white.
    Private Function DrawnBounds(factor As Double) As System.Drawing.Rectangle
        Using form As New OcrProgressForm()
            form.MinimumSize = System.Drawing.Size.Empty : form.MaximumSize = System.Drawing.Size.Empty
            form.ClientSize = New System.Drawing.Size(CInt(120 * factor), CInt(120 * factor))
            form.MinimumSize = form.Size : form.MaximumSize = form.Size      ' fixed, as ScaleForDpi leaves it; else Windows widens a small window
            GetType(OcrProgressForm).GetField("pixelScale", System.Reflection.BindingFlags.NonPublic Or System.Reflection.BindingFlags.Instance).SetValue(form, CSng(factor))
            Using picture As New System.Drawing.Bitmap(form.Width, form.Height)
                form.DrawToBitmap(picture, New System.Drawing.Rectangle(0, 0, form.Width, form.Height))
                Dim left As Integer = Integer.MaxValue, top As Integer = Integer.MaxValue, right As Integer = -1, bottom As Integer = -1
                For y As Integer = 0 To picture.Height - 1
                    For x As Integer = 0 To picture.Width - 1
                        If picture.GetPixel(x, y).GetBrightness() < 0.97F Then
                            left = System.Math.Min(left, x) : right = System.Math.Max(right, x)
                            top = System.Math.Min(top, y) : bottom = System.Math.Max(bottom, y)
                        End If
                    Next
                Next
                If right < 0 Then Return System.Drawing.Rectangle.Empty
                Return System.Drawing.Rectangle.FromLTRB(left, top, right + 1, bottom + 1)
            End Using
        End Using
    End Function
End Module
