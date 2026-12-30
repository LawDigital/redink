' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
Option Strict On
Option Explicit On
Option Infer On

Partial Public Class ThisAddIn
    Partial Friend NotInheritable Class ChartView
        Private ReadOnly _pages As New System.Collections.Generic.Dictionary(Of System.Int32, System.String)()
        Private _hasParts As System.Boolean

        Friend ReadOnly Property Native As Microsoft.Office.Interop.Excel.Chart
            Get
                Return _item.Chart
            End Get
        End Property

        Friend Shared Function AllSeries(chart As Microsoft.Office.Interop.Excel.Chart) As Microsoft.Office.Interop.Excel.FullSeriesCollection
            Return DirectCast(chart.FullSeriesCollection(), Microsoft.Office.Interop.Excel.FullSeriesCollection)
        End Function

        Friend Shared Function Categories(chart As Microsoft.Office.Interop.Excel.Chart) As Microsoft.Office.Interop.Excel.CategoryCollection
            Dim groups = DirectCast(chart.ChartGroups(), Microsoft.Office.Interop.Excel.ChartGroups)
            If groups.Count <> 1 Then Throw New System.InvalidOperationException("Category filtering requires one chart group.")
            Return DirectCast(groups.Item(1).FullCategoryCollection(), Microsoft.Office.Interop.Excel.CategoryCollection)
        End Function

        Private Function HasFilteredData() As System.Boolean
            Try
                Dim all = AllSeries(Native)
                For i As System.Int32 = 1 To all.Count
                    If all.Item(i).IsFiltered Then Return True
                Next
                Dim groups = DirectCast(Native.ChartGroups(), Microsoft.Office.Interop.Excel.ChartGroups)
                For Each group As Microsoft.Office.Interop.Excel.ChartGroup In groups
                    Dim full = TryCast(group.FullCategoryCollection(), Microsoft.Office.Interop.Excel.CategoryCollection)
                    Dim shown = TryCast(group.CategoryCollection(), Microsoft.Office.Interop.Excel.CategoryCollection)
                    If full IsNot Nothing AndAlso shown IsNot Nothing AndAlso full.Count <> shown.Count Then Return True
                Next
                Return False
            Catch ex As System.Exception When TypeOf ex Is System.Runtime.InteropServices.COMException OrElse TypeOf ex Is System.MissingMemberException
                System.Diagnostics.Trace.WriteLine("ExcelChat.StructureFilters " & ex.HResult.ToString("X8"))
                Return True
            End Try
        End Function

        Private Shared Function SafeName(text As System.String) As System.String
            If System.String.IsNullOrEmpty(text) OrElse text.TrimStart().StartsWith("=", System.StringComparison.Ordinal) Then Return ""
            Return If(text.Length <= 120, text, text.Substring(0, 117) & "...")
        End Function

        Private Shared Function AxisInfo(chart As Microsoft.Office.Interop.Excel.Chart, x As System.Boolean) As System.Object
            Try
                Dim axis = PrimaryAxis(chart, x)
                If axis Is Nothing Then Return Nothing
                Return New With {.grid = axis.HasMajorGridlines, .ticks = axis.TickLabelPosition <> Microsoft.Office.Interop.Excel.XlTickLabelPosition.xlTickLabelPositionNone,
                    .format = axis.TickLabels.NumberFormat,
                    .min = If(x OrElse axis.MinimumScaleIsAuto, "auto", axis.MinimumScale.ToString("R", System.Globalization.CultureInfo.InvariantCulture)),
                    .max = If(x OrElse axis.MaximumScaleIsAuto, "auto", axis.MaximumScale.ToString("R", System.Globalization.CultureInfo.InvariantCulture)),
                    .stepSize = If(x OrElse axis.MajorUnitIsAuto, "auto", axis.MajorUnit.ToString("R", System.Globalization.CultureInfo.InvariantCulture))}
            Catch ex As System.Runtime.InteropServices.COMException
                System.Diagnostics.Trace.WriteLine("ExcelChat.AxisInventory " & ex.HResult.ToString("X8"))
                Return Nothing
            End Try
        End Function

        Friend Shared Function UsesLine(kind As Microsoft.Office.Interop.Excel.XlChartType) As System.Boolean
            Return {Types("line"), Types("linemarkers"), Types("scatter"), Types("scatterlines"), Types("radar")}.Contains(kind)
        End Function

        Private Shared Function RgbText(raw As System.Object) As System.String
            If raw Is Nothing OrElse System.Convert.IsDBNull(raw) Then Throw New System.InvalidOperationException("Excel did not return a color.")
            Dim n = CInt(raw)
            Return System.String.Format(System.Globalization.CultureInfo.InvariantCulture, "#{0:X2}{1:X2}{2:X2}", n And 255, (n >> 8) And 255, (n >> 16) And 255)
        End Function

        Private Shared Function PaintColor(item As System.Object, line As System.Boolean) As System.String
            Dim surface = CommentView.OptionalMember(item, "Format")
            Dim paint = CommentView.OptionalMember(surface, If(line, "Line", "Fill"))
            Dim color = CommentView.OptionalMember(paint, "ForeColor")
            Return RgbText(CommentView.OptionalMember(color, "RGB"))
        End Function

        Private Shared Function SeriesStyle(entry As Microsoft.Office.Interop.Excel.Series) As System.Object
            Try
                Dim line = UsesLine(entry.ChartType)
                Dim rgb = PaintColor(entry, line)
                If Not line Then Return New With {.color = rgb}
                Dim paint = CommentView.OptionalMember(CommentView.OptionalMember(entry, "Format"), "Line")
                Return New With {.color = rgb, .lineWidth = CommentView.OptionalMember(paint, "Weight"), .marker = entry.MarkerStyle.ToString(), .markerSize = entry.MarkerSize}
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine("ExcelChat.SeriesStyle " & ex.HResult.ToString("X8"))
                Return Nothing
            End Try
        End Function

        Private Function Snapshot(first As System.Int32) As System.String
            Dim series As New System.Collections.Generic.List(Of System.Object)()
            Dim categoriesList As New System.Collections.Generic.List(Of System.Object)()
            Dim all = AllSeries(Native)
            For i As System.Int32 = first To System.Math.Min(first + 31, all.Count)
                Dim entry = all.Item(i)
                Dim hidden = entry.IsFiltered
                Dim labels As System.Object = Nothing
                Try
                    If Not hidden Then labels = entry.HasDataLabels
                Catch ex As System.Runtime.InteropServices.COMException
                    System.Diagnostics.Trace.WriteLine("ExcelChat.SeriesLabels " & ex.HResult.ToString("X8"))
                End Try
                series.Add(New System.Object() {i, SafeName(entry.Name), Not hidden, labels, If(hidden, Nothing, SeriesStyle(entry))})
            Next
            Dim total As System.Int32 = 0
            Try
                Dim list = Categories(Native)
                total = list.Count
                For i As System.Int32 = first To System.Math.Min(first + 31, total)
                    Dim item = list.Item(i)
                    categoriesList.Add(New System.Object() {i, SafeName(item.Name), Not item.IsFiltered})
                Next
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine("ExcelChat.CategoryInventory " & ex.HResult.ToString("X8"))
                total = -1
                categoriesList.Clear()
            End Try
            Return Newtonsoft.Json.JsonConvert.SerializeObject(New With {.name = Name, .seriesTotal = all.Count, .series = series,
                .categoryTotal = total, .categories = categoriesList, .x = AxisInfo(Native, True), .y = AxisInfo(Native, False)})
        End Function

        Friend Sub AttachParts(index As System.Text.StringBuilder, selected As System.Boolean)
            Try
                If selected OrElse index.Length < 8192 Then index.AppendLine(ReadParts(1))
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine("ExcelChat.ChartParts " & ex.HResult.ToString("X8"))
                index.AppendLine("Detailed chart information unavailable.")
            End Try
        End Sub

        Friend Function ReadParts(first As System.Int32) As System.String
            If first < 1 OrElse first > 1048576 Then Throw New System.FormatException()
            Dim result = Snapshot(first)
            If _pages.ContainsKey(first) AndAlso _pages(first) <> result Then Throw New System.InvalidOperationException("The chart changed. Read it again.")
            _pages(first) = result
            _hasParts = True
            Return "Chart details [index,name,visible,optional labels/style] " & result
        End Function

        Friend Sub VerifyParts()
            If Not _hasParts Then Throw New System.InvalidOperationException("Select the chart and read its details first.")
            For Each pair In _pages
                If Snapshot(pair.Key) <> pair.Value Then Throw New System.InvalidOperationException("Chart filters or axes changed. It was preserved.")
            Next
        End Sub

        Friend Function Seen(index As System.Int32) As System.Boolean
            Return _pages.Keys.Any(Function(i) i <= index AndAlso index < i + 32)
        End Function

        ' Use the same full-series and filtered-category numbering for both
        ' inspection and editing. A chart parameter never exposes source data.
        Friend Function ResolvePoint(entry As Microsoft.Office.Interop.Excel.Series, index As System.Int32) As Microsoft.Office.Interop.Excel.Point
            If Not Seen(index) Then Throw New System.InvalidOperationException("Read this chart page before changing a point.")
            Dim list = DirectCast(entry.Points(), Microsoft.Office.Interop.Excel.Points)
            Dim items As Microsoft.Office.Interop.Excel.CategoryCollection = Nothing
            Try
                items = ChartView.Categories(Native)
            Catch ex As System.Runtime.InteropServices.COMException
                System.Diagnostics.Trace.WriteLine("ExcelChat.PointCategories " & ex.HResult.ToString("X8"))
            End Try
            If items IsNot Nothing AndAlso items.Count > 0 Then
                If index > items.Count OrElse Not Seen(index) OrElse items.Item(index).IsFiltered Then Throw New System.InvalidOperationException("Read a visible category before editing its point.")
                If list.Count <> items.Count Then
                    If items.Count > 4096 Then Throw New System.InvalidOperationException("Clear category filters before editing a point in a large chart.")
                    Dim position As System.Int32 = 0
                    For j As System.Int32 = 1 To items.Count
                        If items.Item(j).IsFiltered Then Continue For
                        position += 1
                        If j = index Then index = position
                    Next
                    If position <> list.Count Then Throw New System.InvalidOperationException("The point order cannot be verified.")
                End If
            End If
            If index > list.Count Then Throw New System.InvalidOperationException("Point outside this series.")
            Return list.Item(index)
        End Function

        Friend Function Parameter(key As System.String, index As System.Int32, point As System.Int32) As System.Object
            If index = 0 Then
                Select Case key
                    Case "type"
                        Return If(Types.FirstOrDefault(Function(p) p.Value = _kind).Key, _kind.ToString())
                    Case "title"
                        Return _title
                    Case "width"
                        Return _width
                    Case "height"
                        Return _height
                    Case "style"
                        Return CDbl(_style)
                    Case "legend"
                        Return If(Legends.FirstOrDefault(Function(p) p.Value = _legend).Key, "custom")
                    Case "seriescount"
                        Return CDbl(AllSeries(Native).Count)
                    Case "categorycount"
                        Return CDbl(Categories(Native).Count)
                    Case Else
                        Throw New System.FormatException()
                End Select
            End If
            If Not Seen(index) Then Throw New System.InvalidOperationException("Read this chart page first.")
            If point = 0 AndAlso (key = "categoryname" OrElse key = "categoryvisible") Then
                Dim category = Categories(Native).Item(index)
                If key = "categoryvisible" Then Return Not category.IsFiltered
                Return SafeName(category.Name)
            End If
            Dim entry = AllSeries(Native).Item(index)
            If point = 0 Then
                If key = "seriesvisible" Then Return Not entry.IsFiltered
                If key = "seriesname" Then Return SafeName(entry.Name)
                If entry.IsFiltered Then Throw New System.InvalidOperationException("This series is filtered.")
                If key = "seriescolor" Then Return PaintColor(entry, UsesLine(entry.ChartType))
                If key = "pointcount" Then Return CDbl(DirectCast(entry.Points(), Microsoft.Office.Interop.Excel.Points).Count)
            ElseIf key = "pointcolor" AndAlso Not entry.IsFiltered Then
                Dim part = ResolvePoint(entry, point)
                If UsesLine(entry.ChartType) Then Return RgbText(part.MarkerBackgroundColor)
                Return PaintColor(part, False)
            End If
            Throw New System.FormatException()
        End Function

        Friend Function GetAxis(horizontal As System.Boolean) As Microsoft.Office.Interop.Excel.Axis
            Dim result = PrimaryAxis(Native, horizontal)
            If result Is Nothing Then Throw New System.InvalidOperationException("This chart has no requested axis.")
            Return result
        End Function
    End Class

    Partial Friend NotInheritable Class SheetObjects
        Friend Function ChartDetails(name As System.String, first As System.Int32) As System.String
            Dim item As ChartView = Nothing
            If Not Charts.TryGetValue(name, item) OrElse first < 1 OrElse first > 1048576 Then Return "NOT READ: use a granted chart name and 1-based first index."
            item.Verify()
            Return item.ReadParts(first)
        End Function
    End Class

    Partial Friend NotInheritable Class ChatActions
        Partial Private NotInheritable Class ObjectEdit
            Private Const PartFields As System.String = " action name axis series point category visible labels color linewidth marker markersize min max step gridlines ticklabels numberformat "
            Private Shared ReadOnly Markers As New System.Collections.Generic.Dictionary(Of System.String, Microsoft.Office.Interop.Excel.XlMarkerStyle) From {
                {"none", Microsoft.Office.Interop.Excel.XlMarkerStyle.xlMarkerStyleNone}, {"auto", Microsoft.Office.Interop.Excel.XlMarkerStyle.xlMarkerStyleAutomatic},
                {"circle", Microsoft.Office.Interop.Excel.XlMarkerStyle.xlMarkerStyleCircle}, {"square", Microsoft.Office.Interop.Excel.XlMarkerStyle.xlMarkerStyleSquare},
                {"diamond", Microsoft.Office.Interop.Excel.XlMarkerStyle.xlMarkerStyleDiamond}, {"triangle", Microsoft.Office.Interop.Excel.XlMarkerStyle.xlMarkerStyleTriangle},
                {"star", Microsoft.Office.Interop.Excel.XlMarkerStyle.xlMarkerStyleStar}, {"plus", Microsoft.Office.Interop.Excel.XlMarkerStyle.xlMarkerStylePlus}}

            Private Sub ValidatePart()
                If Operation <> "update" OrElse Required("name").Length > 255 Then Throw New System.FormatException()
                If Has("axis") Then
                    Only("name axis gridlines ticklabels numberformat min max step")
                    Word("axis", "x y")
                    For Each key In {"min", "max", "step"}
                        If Not Has(key) Then Continue For
                        If Required("axis") <> "y" Then Throw New System.FormatException()
                        If Fields(key).ToString().Trim().ToLowerInvariant() = "auto" Then
                            Fields(key) = "auto"
                        Else
                            Number(key, If(key = "step", 1.0E-100R, -1.0E+100R), 1.0E+100R, False)
                        End If
                    Next
                    If Has("numberformat") AndAlso Required("numberformat").Length > 255 Then Throw New System.FormatException()
                ElseIf Has("category") Then
                    Only("name category visible")
                    Number("category", 1, 1048576, True)
                Else
                    Only("name series point visible color linewidth marker markersize labels")
                    Number("series", 1, 255, True)
                    If Has("point") Then Number("point", 1, 1048576, True)
                    If Has("linewidth") Then Number("linewidth", 0.25R, 50, False)
                    If Has("markersize") Then Number("markersize", 2, 72, True)
                    If Has("marker") AndAlso Not Markers.ContainsKey(Word("marker", "auto none circle square diamond triangle star plus")) Then Throw New System.FormatException()
                    If Has("labels") Then Word("labels", "none value category series percent")
                    If Has("color") AndAlso Not System.Text.RegularExpressions.Regex.IsMatch(Required("color"), "\A#[a-fA-F0-9]{6}\z") Then Throw New System.FormatException()
                    If Has("visible") AndAlso Not Flag("visible") AndAlso Fields.Count > If(Has("point"), 5, 4) Then Throw New System.FormatException()
                End If
                For Each key In {"visible", "gridlines", "ticklabels"}
                    If Has(key) Then Flag(key)
                Next
                If Fields.Count <= If(Has("point"), 4, 3) Then Throw New System.FormatException()
            End Sub

            Private Function SeriesTarget() As Microsoft.Office.Interop.Excel.Series
                Dim list = ChartView.AllSeries(ChartBefore.Native)
                Dim i = CInt(Fields("series"))
                If i > list.Count OrElse Not ChartBefore.Seen(i) Then Throw New System.InvalidOperationException("Read the series index first.")
                Return list.Item(i)
            End Function

            Private Function CategoryTarget() As Microsoft.Office.Interop.Excel.ChartCategory
                Dim items = ChartView.Categories(ChartBefore.Native)
                Dim i = CInt(Fields("category"))
                If i > items.Count OrElse Not ChartBefore.Seen(i) Then Throw New System.InvalidOperationException("Read the category index first.")
                Return items.Item(i)
            End Function

            Private Function PointTarget(entry As Microsoft.Office.Interop.Excel.Series) As Microsoft.Office.Interop.Excel.Point
                Return ChartBefore.ResolvePoint(entry, CInt(Fields("point")))
            End Function

            Friend Sub CheckPart(before As ChartView, unique As System.Collections.Generic.HashSet(Of System.String))
                Dim target As System.String
                If Has("axis") Then
                    Dim axis = before.GetAxis(Required("axis") = "x")
                    target = "axis" & Required("axis")
                    If Has("min") AndAlso Has("max") AndAlso Fields("min").ToString() <> "auto" AndAlso Fields("max").ToString() <> "auto" AndAlso
                        CDbl(Fields("min")) >= CDbl(Fields("max")) Then Throw New System.InvalidOperationException("The minimum must be smaller than the maximum.")
                ElseIf Has("category") Then
                    Dim item = CategoryTarget()
                    target = "category" & Fields("category").ToString()
                Else
                    Dim entry = SeriesTarget()
                    target = "series" & Fields("series").ToString()
                    If entry.IsFiltered AndAlso (Not Has("visible") OrElse Not Flag("visible") OrElse Has("point")) Then Throw New System.InvalidOperationException("Show the series first.")
                    If Has("point") Then
                        Dim p = PointTarget(entry)
                        target &= ".point" & Fields("point").ToString()
                    End If
                    If Has("labels") AndAlso Required("labels") = "percent" AndAlso Not IsPie(entry.ChartType) Then Throw New System.InvalidOperationException("Percentage labels require a pie or doughnut chart.")
                End If
                If Not unique.Add("part:" & before.Name & "|" & target) Then Throw New System.InvalidOperationException("Combine edits to the same chart element.")
            End Sub

            Friend Function PartOrder() As System.Int32
                If Has("category") Then Return If(Flag("visible"), 3, 5)
                If Has("point") Then Return 2
                If Has("series") AndAlso Has("visible") Then Return If(Flag("visible"), 0, 4)
                Return 1
            End Function

            ' These property names are host constants. No user string selects a
            ' COM member, method, path, executable, worksheet or external object.
            Private Shared Function ReadProp(owner As System.Object, key As System.String) As System.Object
                Return Microsoft.VisualBasic.Interaction.CallByName(owner, key, Microsoft.VisualBasic.CallType.Get)
            End Function

            Private Shared Sub Assign(owner As System.Object, key As System.String, value As System.Object)
                Microsoft.VisualBasic.Interaction.CallByName(owner, key, Microsoft.VisualBasic.CallType.Let, value)
            End Sub

            Private Shared Function SameValue(a As System.Object, b As System.Object) As System.Boolean
                If a Is Nothing OrElse b Is Nothing OrElse System.Convert.IsDBNull(a) OrElse System.Convert.IsDBNull(b) Then Return System.Object.Equals(a, b)
                If TypeOf a Is System.String OrElse TypeOf b Is System.String Then Return System.String.Equals(CStr(a), CStr(b), System.StringComparison.Ordinal)
                Return System.Math.Abs(System.Convert.ToDouble(a, Invariant) - System.Convert.ToDouble(b, Invariant)) < 0.0001R
            End Function

            Private Shared Sub Change(batch As ChatUndoStep, owner As System.Object, key As System.String, value As System.Object,
                                      Optional automatic As System.String = Nothing)
                Dim prior = ReadProp(owner, key)
                If System.Convert.IsDBNull(prior) Then Throw New System.InvalidOperationException("Mixed settings for " & key & " cannot be restored reliably.")
                Dim wasAutomatic = automatic IsNot Nothing AndAlso CBool(ReadProp(owner, automatic))
                If Not wasAutomatic AndAlso SameValue(prior, value) Then Return
                Dim expected As System.Object = Nothing
                If batch IsNot Nothing Then
                    batch.Actions.Push(Sub()
                                           Dim live = ReadProp(owner, key)
                                           If expected IsNot Nothing AndAlso Not SameValue(live, expected) Then Throw New System.InvalidOperationException("The " & key & " setting changed. It was preserved.")
                                           If Not SameValue(live, prior) Then Assign(owner, key, prior)
                                           If wasAutomatic Then Assign(owner, automatic, True)
                                           If Not wasAutomatic AndAlso Not SameValue(ReadProp(owner, key), prior) Then Throw New System.InvalidOperationException("Excel did not restore " & key & ".")
                                       End Sub)
                End If
                Assign(owner, key, value)
                expected = ReadProp(owner, key)
                If Not SameValue(expected, value) Then Throw New System.InvalidOperationException("Excel did not confirm " & key & ".")
            End Sub

            Private Sub AxisChange(batch As ChatUndoStep)
                Dim axis = ChartBefore.GetAxis(Required("axis") = "x")
                If Has("gridlines") Then Change(batch, axis, "HasMajorGridlines", Flag("gridlines"))
                If Has("ticklabels") Then
                    Dim none = Microsoft.Office.Interop.Excel.XlTickLabelPosition.xlTickLabelPositionNone
                    If Not Flag("ticklabels") Then
                        Change(batch, axis, "TickLabelPosition", CInt(none))
                    ElseIf axis.TickLabelPosition = none Then
                        Change(batch, axis, "TickLabelPosition", CInt(Microsoft.Office.Interop.Excel.XlTickLabelPosition.xlTickLabelPositionNextToAxis))
                    End If
                End If
                If Has("numberformat") Then Change(batch, axis.TickLabels, "NumberFormat", Required("numberformat"), "NumberFormatLinked")
                Dim limits = {"min", "max", "step"}
                If Has("min") AndAlso Fields("min").ToString() <> "auto" AndAlso CDbl(Fields("min")) >= axis.MaximumScale Then limits = {"max", "min", "step"}
                For Each key In limits
                    If Not Has(key) Then Continue For
                    Dim prop = If(key = "min", "MinimumScale", If(key = "max", "MaximumScale", "MajorUnit"))
                    If Fields(key).ToString() = "auto" Then
                        If CBool(ReadProp(axis, prop & "IsAuto")) Then Continue For
                        Dim old = ReadProp(axis, prop)
                        Dim member = prop
                        batch.Actions.Push(Sub()
                                               If Not CBool(ReadProp(axis, member & "IsAuto")) Then Throw New System.InvalidOperationException("The axis changed.")
                                               Assign(axis, member, old)
                                           End Sub)
                        Assign(axis, prop & "IsAuto", True)
                        If Not CBool(ReadProp(axis, prop & "IsAuto")) Then Throw New System.InvalidOperationException("Excel did not set the axis to automatic.")
                    Else
                        Change(batch, axis, prop, CDbl(Fields(key)), prop & "IsAuto")
                    End If
                Next
            End Sub

            Private Shared Function IsPie(kind As Microsoft.Office.Interop.Excel.XlChartType) As System.Boolean
                Return kind = ChartView.Types("pie") OrElse kind = ChartView.Types("doughnut")
            End Function

            Private Shared Sub SetLabels(batch As ChatUndoStep, item As System.Object, point As System.Boolean, mode As System.String, pie As System.Boolean)
                Dim prop = If(point, "HasDataLabel", "HasDataLabels")
                Dim prior = CBool(ReadProp(item, prop))
                If Not prior AndAlso mode = "none" Then Return
                If Not prior Then Change(batch, item, prop, True)
                Dim labelSet = If(point, ReadProp(item, "DataLabel"), Microsoft.VisualBasic.Interaction.CallByName(item, "DataLabels", Microsoft.VisualBasic.CallType.Method))
                If CBool(ReadProp(labelSet, "ShowRange")) Then Throw New System.InvalidOperationException("Custom range labels were preserved.")
                Dim options As New System.Collections.Generic.Dictionary(Of System.String, System.String) From {
                    {"value", "ShowValue"}, {"category", "ShowCategoryName"}, {"series", "ShowSeriesName"}}
                If pie Then options.Add("percent", "ShowPercentage")
                If mode <> "none" Then Change(batch, labelSet, options(mode), True)
                For Each optionName In options
                    If optionName.Key <> mode Then Change(batch, labelSet, optionName.Value, False)
                Next
                If mode = "none" Then Change(batch, labelSet, "ShowLegendKey", False)
            End Sub

            Friend Sub ApplyPart(batch As ChatUndoStep)
                If Has("axis") Then
                    AxisChange(batch)
                    Return
                End If
                If Has("category") Then
                    Change(batch, CategoryTarget(), "IsFiltered", Not Flag("visible"))
                    Return
                End If
                Dim entry = SeriesTarget()
                Dim kind = entry.ChartType
                Dim isPoint = Has("point")
                If Not isPoint AndAlso Has("visible") Then Change(batch, entry, "IsFiltered", Not Flag("visible"))
                If Not isPoint AndAlso Fields.Count = 4 AndAlso Has("visible") Then Return
                Dim item As System.Object = If(isPoint, CObj(PointTarget(entry)), CObj(entry))
                Dim lines = ChartView.UsesLine(kind)
                Dim format As System.Object = ReadProp(item, "Format")
                If isPoint AndAlso Has("visible") Then
                    Dim show = Flag("visible")
                    If lines Then
                        If Not show Then
                            Change(batch, item, "MarkerStyle", CInt(Microsoft.Office.Interop.Excel.XlMarkerStyle.xlMarkerStyleNone))
                        ElseIf CInt(ReadProp(item, "MarkerStyle")) = CInt(Microsoft.Office.Interop.Excel.XlMarkerStyle.xlMarkerStyleNone) Then
                            Change(batch, item, "MarkerStyle", CInt(Microsoft.Office.Interop.Excel.XlMarkerStyle.xlMarkerStyleCircle))
                        End If
                    Else
                        If Not IsPie(kind) AndAlso Not {ChartView.Types("column"), ChartView.Types("bar"), ChartView.Types("stackedcolumn"), ChartView.Types("stackedbar")}.Contains(kind) Then Throw New System.InvalidOperationException("Use a category filter on this chart type.")
                        Change(batch, ReadProp(format, "Fill"), "Visible", If(show, -1, 0))
                        Change(batch, ReadProp(format, "Line"), "Visible", If(show, -1, 0))
                    End If
                    If Not show OrElse (Not Has("labels") AndAlso entry.HasDataLabels) Then
                        SetLabels(batch, item, True, If(show, "value", "none"), IsPie(kind))
                    End If
                End If
                If Has("labels") Then SetLabels(batch, item, isPoint, Required("labels"), IsPie(kind))
                If Has("color") Then
                    Dim raw = Required("color")
                    Dim rgb = System.Convert.ToInt32(raw.Substring(5, 2) & raw.Substring(3, 2) & raw.Substring(1, 2), 16)
                    If isPoint AndAlso lines Then
                        Change(batch, item, "MarkerBackgroundColor", rgb)
                        Change(batch, item, "MarkerForegroundColor", rgb)
                    Else
                        Dim paint = ReadProp(format, If(lines, "Line", "Fill"))
                        Change(batch, ReadProp(paint, "ForeColor"), "RGB", rgb)
                    End If
                End If
                If Has("linewidth") Then Change(batch, ReadProp(format, "Line"), "Weight", CSng(Fields("linewidth")))
                If Has("marker") Then Change(batch, item, "MarkerStyle", CInt(Markers(Required("marker"))))
                If Has("markersize") Then Change(batch, item, "MarkerSize", CInt(Fields("markersize")))
            End Sub
        End Class
    End Class
End Class
