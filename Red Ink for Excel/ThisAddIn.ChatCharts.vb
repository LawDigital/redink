' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
Option Strict On
Option Explicit On
Option Infer On

Partial Public Class ThisAddIn
    ' Preserve the live chart, its identity and properties outside the request.
    ' Only Excel's own pre-edit series formulas are ever used for restoration.
    Partial Friend NotInheritable Class ChartView
        Friend Shared ReadOnly Types As New System.Collections.Generic.Dictionary(Of System.String, Microsoft.Office.Interop.Excel.XlChartType)(System.StringComparer.OrdinalIgnoreCase) From {
            {"column", Microsoft.Office.Interop.Excel.XlChartType.xlColumnClustered},
            {"stackedcolumn", Microsoft.Office.Interop.Excel.XlChartType.xlColumnStacked},
            {"bar", Microsoft.Office.Interop.Excel.XlChartType.xlBarClustered},
            {"stackedbar", Microsoft.Office.Interop.Excel.XlChartType.xlBarStacked},
            {"line", Microsoft.Office.Interop.Excel.XlChartType.xlLine},
            {"linemarkers", Microsoft.Office.Interop.Excel.XlChartType.xlLineMarkers},
            {"area", Microsoft.Office.Interop.Excel.XlChartType.xlArea},
            {"stackedarea", Microsoft.Office.Interop.Excel.XlChartType.xlAreaStacked},
            {"pie", Microsoft.Office.Interop.Excel.XlChartType.xlPie},
            {"doughnut", Microsoft.Office.Interop.Excel.XlChartType.xlDoughnut},
            {"scatter", Microsoft.Office.Interop.Excel.XlChartType.xlXYScatter},
            {"scatterlines", Microsoft.Office.Interop.Excel.XlChartType.xlXYScatterLines},
            {"radar", Microsoft.Office.Interop.Excel.XlChartType.xlRadar}}
        Friend Shared ReadOnly Legends As New System.Collections.Generic.Dictionary(Of System.String, Microsoft.Office.Interop.Excel.XlLegendPosition)(System.StringComparer.OrdinalIgnoreCase) From {
            {"none", CType(0, Microsoft.Office.Interop.Excel.XlLegendPosition)},
            {"left", Microsoft.Office.Interop.Excel.XlLegendPosition.xlLegendPositionLeft},
            {"right", Microsoft.Office.Interop.Excel.XlLegendPosition.xlLegendPositionRight},
            {"top", Microsoft.Office.Interop.Excel.XlLegendPosition.xlLegendPositionTop},
            {"bottom", Microsoft.Office.Interop.Excel.XlLegendPosition.xlLegendPositionBottom}}

        Friend ReadOnly Name As System.String
        Private ReadOnly _sheet As Microsoft.Office.Interop.Excel.Worksheet
        Private _item As Microsoft.Office.Interop.Excel.ChartObject
        Private ReadOnly _shapeId As System.Int32
        Private ReadOnly _kind As Microsoft.Office.Interop.Excel.XlChartType
        Private ReadOnly _plot As Microsoft.Office.Interop.Excel.XlRowCol
        Private ReadOnly _legend As Microsoft.Office.Interop.Excel.XlLegendPosition
        Private ReadOnly _style As System.Int32
        Private ReadOnly _left, _top, _width, _height As System.Double
        Private ReadOnly _title, _xTitle, _yTitle As System.String
        Private ReadOnly _series As New System.Collections.Generic.List(Of System.String)()
        Private ReadOnly _complex As System.Boolean
        Private ReadOnly _linked As New System.Collections.Generic.Dictionary(Of System.String, System.String)()

        Private Sub CaptureLink(key As System.String, title As System.Object)
            Dim address = TryCast(CommentView.OptionalMember(title, "Formula"), System.String)
            If System.String.IsNullOrWhiteSpace(address) OrElse Not address.StartsWith("=", System.StringComparison.Ordinal) Then Return
            If address = "=" & Microsoft.VisualBasic.ChrW(34) & CStr(CommentView.OptionalMember(title, "Text")).Replace("""", """""") & Microsoft.VisualBasic.ChrW(34) Then Return
            _linked.Add(key, address)
        End Sub

        Private Shared Function PrimaryAxis(chart As Microsoft.Office.Interop.Excel.Chart, horizontal As System.Boolean) As Microsoft.Office.Interop.Excel.Axis
            If chart.ChartType = Types("pie") OrElse chart.ChartType = Types("doughnut") Then Return Nothing
            Dim kind = If(horizontal, Microsoft.Office.Interop.Excel.XlAxisType.xlCategory, Microsoft.Office.Interop.Excel.XlAxisType.xlValue)
            Dim group = Microsoft.Office.Interop.Excel.XlAxisGroup.xlPrimary
            If Not System.Convert.ToBoolean(chart.HasAxis(kind, group)) Then Return Nothing
            Return DirectCast(chart.Axes(kind, group), Microsoft.Office.Interop.Excel.Axis)
        End Function

        Private Function Caption(chart As Microsoft.Office.Interop.Excel.Chart, horizontal As System.Boolean) As System.String
            Dim axis = PrimaryAxis(chart, horizontal)
            If axis Is Nothing OrElse Not axis.HasTitle Then Return Nothing
            CaptureLink(If(horizontal, "xtitle", "ytitle"), axis.AxisTitle)
            Return axis.AxisTitle.Text
        End Function

        Private Shared Function SeriesList(chart As Microsoft.Office.Interop.Excel.Chart) As Microsoft.Office.Interop.Excel.SeriesCollection
            Return DirectCast(chart.SeriesCollection(), Microsoft.Office.Interop.Excel.SeriesCollection)
        End Function

        Friend Sub New(item As Microsoft.Office.Interop.Excel.ChartObject)
            _item = item
            _shapeId = ShapeIdentity(item)
            _sheet = DirectCast(item.Parent, Microsoft.Office.Interop.Excel.Worksheet)
            Name = item.Name
            _left = item.Left
            _top = item.Top
            _width = item.Width
            _height = item.Height
            Dim chart = item.Chart
            _kind = chart.ChartType
            If chart.HasTitle Then
                _title = chart.ChartTitle.Text
                CaptureLink("title", chart.ChartTitle)
            End If
            _legend = If(chart.HasLegend, chart.Legend.Position, Legends("none"))
            _style = CInt(chart.ChartStyle)
            _xTitle = Caption(chart, True)
            _yTitle = Caption(chart, False)
            Try
                Dim series = SeriesList(chart)
                For Each entry As Microsoft.Office.Interop.Excel.Series In series
                    Dim formula = entry.Formula
                    _series.Add(formula)
                    If System.String.IsNullOrEmpty(formula) OrElse entry.ChartType <> _kind OrElse
                       (_kind <> Types("pie") AndAlso _kind <> Types("doughnut") AndAlso
                        entry.AxisGroup <> Microsoft.Office.Interop.Excel.XlAxisGroup.xlPrimary) Then _complex = True
                Next
                _plot = chart.PlotBy
                If chart.PivotLayout IsNot Nothing Then _complex = True
            Catch ex As System.Runtime.InteropServices.COMException
                _complex = True
                System.Diagnostics.Trace.WriteLine("ExcelChat.ChartStructure " & ex.HResult.ToString("X8"))
            End Try
        End Sub

        Friend Function Describe(selected As System.Boolean, whole As System.Boolean) As System.String
            Dim kind = Types.FirstOrDefault(Function(p) p.Value = _kind).Key
            Dim position = Legends.FirstOrDefault(Function(p) p.Value = _legend).Key
            ' Do not send cached data, external references or arbitrary series formulas.
            Dim links As New System.Collections.Generic.List(Of System.String)()
            If whole Then
                Dim sheetName = System.Text.RegularExpressions.Regex.Escape(_sheet.Name)
                Dim quoted = System.Text.RegularExpressions.Regex.Escape("'" & _sheet.Name.Replace("'", "''") & "'")
                Dim pattern = "(?:\(|,)(?:" & sheetName & "|" & quoted & ")!(?<ref>\$[A-Z]{1,3}\$[0-9]+(?::\$[A-Z]{1,3}\$[0-9]+)?)(?=,|\))"
                For Each formula In _series
                    For Each m As System.Text.RegularExpressions.Match In System.Text.RegularExpressions.Regex.Matches(If(formula, ""), pattern,
                        System.Text.RegularExpressions.RegexOptions.CultureInvariant, System.TimeSpan.FromSeconds(1))
                        links.Add(m.Groups("ref").Value)
                    Next
                Next
            End If
            Return "Embedded chart " & Global.Newtonsoft.Json.JsonConvert.SerializeObject(New With {
                .name = Name, .selected = selected, .title = _title, .type = If(kind, _kind.ToString()), .legend = If(position, "custom"),
                .xTitle = _xTitle, .yTitle = _yTitle, .linkedTitles = _linked.Keys.ToArray(), .style = _style, .anchor = _item.TopLeftCell.Address(False, False),
                .width = _width, .height = _height, .seriesCount = _series.Count, .localReferences = links.Distinct().ToArray(),
                .plotBy = If(_plot = Microsoft.Office.Interop.Excel.XlRowCol.xlRows, "rows", "columns"), .complexSeries = _complex})
        End Function

        Private Shared Function Near(a As System.Double, b As System.Double) As System.Boolean
            Return System.Math.Abs(a - b) < 0.05R
        End Function

        ' ChartObjects enumeration and lookup by name can yield different
        ' automation objects. Pin the drawing ID at capture, scoped to its sheet.
        Private Shared Function ShapeIdentity(item As Microsoft.Office.Interop.Excel.ChartObject) As System.Int32
            Try
                Dim shapes = item.ShapeRange
                If shapes IsNot Nothing AndAlso shapes.Count = 1 Then Return shapes.Item(1).ID
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine("ExcelChat.ChartIdentity " & ex.HResult.ToString("X8"))
            End Try
            Return 0
        End Function

        Friend Shared Function IsActive(item As Microsoft.Office.Interop.Excel.ChartObject, active As Microsoft.Office.Interop.Excel.Chart) As System.Boolean
            If active Is Nothing Then Return False
            If SameExcelObject(item.Chart, active) Then Return True
            Try
                Dim owner = TryCast(active.Parent, Microsoft.Office.Interop.Excel.ChartObject)
                If owner Is Nothing OrElse owner.Name <> item.Name OrElse Not SameExcelObject(owner.Parent, item.Parent) Then Return False
                Dim id = ShapeIdentity(owner)
                Return id > 0 AndAlso id = ShapeIdentity(item)
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine("ExcelChat.ActiveChartIdentity " & ex.HResult.ToString("X8"))
                Return False
            End Try
        End Function

        Friend Sub VerifyIdentity()
            Dim live As Microsoft.Office.Interop.Excel.ChartObject
            Try
                live = TryCast(_sheet.ChartObjects(Name), Microsoft.Office.Interop.Excel.ChartObject)
            Catch ex As System.Runtime.InteropServices.COMException
                Throw New System.InvalidOperationException("The original chart is unavailable. Check the worksheet and retry.", ex)
            End Try
            If live Is Nothing OrElse live.Name <> Name OrElse Not SameExcelObject(live.Parent, _sheet) Then
                Throw New System.InvalidOperationException("The original chart is no longer on this worksheet.")
            End If
            Dim currentId = ShapeIdentity(live)
            If _shapeId > 0 AndAlso currentId > 0 Then
                If currentId <> _shapeId Then Throw New System.InvalidOperationException("The chart was replaced.")
            ElseIf Not SameExcelObject(live, _item) Then
                Throw New System.InvalidOperationException("Excel could not verify the chart identity. Select the chart and retry.")
            End If
            _item = live
        End Sub

        Friend Sub Verify()
            VerifyIdentity()
            Dim live = _item
            Dim actual As New ChartView(live)
            If actual.Name <> Name OrElse actual._kind <> _kind OrElse actual._plot <> _plot OrElse actual._legend <> _legend OrElse
               actual._style <> _style OrElse actual._title <> _title OrElse actual._xTitle <> _xTitle OrElse actual._yTitle <> _yTitle OrElse
               actual._complex <> _complex OrElse Not _series.SequenceEqual(actual._series) OrElse
               _linked.Count <> actual._linked.Count OrElse _linked.Any(Function(p) Not actual._linked.ContainsKey(p.Key) OrElse actual._linked(p.Key) <> p.Value) OrElse
               Not Near(actual._left, _left) OrElse Not Near(actual._top, _top) OrElse Not Near(actual._width, _width) OrElse Not Near(actual._height, _height) Then
                Throw New System.InvalidOperationException("The chart " & Name & " changed. It was preserved.")
            End If
        End Sub

        Private Shared Function Structural(fields As Newtonsoft.Json.Linq.JObject) As System.Boolean
            Return fields("source") IsNot Nothing OrElse fields("type") IsNot Nothing OrElse fields("plotby") IsNot Nothing
        End Function

        Friend Sub Check(fields As Newtonsoft.Json.Linq.JObject)
            Verify()
            If _linked.Keys.Any(Function(key) fields(key) IsNot Nothing OrElse Structural(fields)) Then
                Throw New System.InvalidOperationException("The chart has a linked title. Its cell link was preserved. Change the source cell instead.")
            End If
            If fields("legend") IsNot Nothing AndAlso Not Legends.ContainsValue(_legend) Then
                Throw New System.InvalidOperationException("This legend uses a custom position. It was preserved.")
            End If
            If Structural(fields) AndAlso (_complex OrElse Not Types.ContainsValue(_kind) OrElse HasFilteredData()) Then
                Throw New System.InvalidOperationException("This chart has a special type or series structure. Edit its labels or position separately.")
            End If
        End Sub

        Private Shared Sub PutTitle(chart As Microsoft.Office.Interop.Excel.Chart, key As System.String, value As System.String)
            Dim present = Not System.String.IsNullOrEmpty(value)
            If key = "title" Then
                If chart.HasTitle <> present Then chart.HasTitle = present
                If present AndAlso chart.ChartTitle.Text <> value Then chart.ChartTitle.Text = value
            Else
                Dim axis = PrimaryAxis(chart, key = "xtitle")
                If axis Is Nothing Then
                    If present Then Throw New System.InvalidOperationException("This chart has no requested axis.")
                    Return
                End If
                If axis.HasTitle <> present Then axis.HasTitle = present
                If present AndAlso axis.AxisTitle.Text <> value Then axis.AxisTitle.Text = value
            End If
        End Sub

        Private Shared Sub PutLegend(chart As Microsoft.Office.Interop.Excel.Chart, position As Microsoft.Office.Interop.Excel.XlLegendPosition)
            Dim visible = position <> Legends("none")
            If chart.HasLegend <> visible Then chart.HasLegend = visible
            If visible AndAlso chart.Legend.Position <> position Then chart.Legend.Position = position
        End Sub

        Private Sub Restore(fields As Newtonsoft.Json.Linq.JObject)
            Dim chart = _item.Chart
            If Structural(fields) Then
                If chart.ChartType <> _kind Then chart.ChartType = _kind
                If chart.PlotBy <> _plot Then chart.PlotBy = _plot
                Dim series = SeriesList(chart)
                For i As System.Int32 = series.Count To _series.Count + 1 Step -1
                    series.Item(i).Delete()
                Next
                For i As System.Int32 = 1 To _series.Count
                    Dim entry = If(i <= series.Count, series.Item(i), series.NewSeries())
                    If entry.Formula <> _series(i - 1) Then entry.Formula = _series(i - 1)
                Next
            End If
            If CInt(chart.ChartStyle) <> _style Then chart.ChartStyle = _style
            If Not _linked.ContainsKey("title") Then PutTitle(chart, "title", _title)
            If Not _linked.ContainsKey("xtitle") Then PutTitle(chart, "xtitle", _xTitle)
            If Not _linked.ContainsKey("ytitle") Then PutTitle(chart, "ytitle", _yTitle)
            If Legends.ContainsValue(_legend) Then PutLegend(chart, _legend)
            If Not Near(_item.Left, _left) Then _item.Left = _left
            If Not Near(_item.Top, _top) Then _item.Top = _top
            If Not Near(_item.Width, _width) Then _item.Width = _width
            If Not Near(_item.Height, _height) Then _item.Height = _height
            Verify()
        End Sub

        Private Shared Sub CheckResult(after As ChartView, fields As Newtonsoft.Json.Linq.JObject, anchor As Microsoft.Office.Interop.Excel.Range)
            Dim problem = (fields("type") IsNot Nothing AndAlso after._kind <> Types(CStr(fields("type")))) OrElse
                (fields("title") IsNot Nothing AndAlso after._title <> CStr(fields("title"))) OrElse
                (fields("xtitle") IsNot Nothing AndAlso after._xTitle <> CStr(fields("xtitle"))) OrElse
                (fields("ytitle") IsNot Nothing AndAlso after._yTitle <> CStr(fields("ytitle"))) OrElse
                (fields("style") IsNot Nothing AndAlso after._style <> CInt(fields("style"))) OrElse
                (fields("legend") IsNot Nothing AndAlso after._legend <> Legends(CStr(fields("legend")))) OrElse
                (fields("source") IsNot Nothing AndAlso after._series.Count < 1) OrElse
                (fields("plotby") IsNot Nothing AndAlso after._plot <> PlotDirection(fields)) OrElse
                (fields("width") IsNot Nothing AndAlso System.Math.Abs(after._width - CDbl(fields("width"))) > 1.0R) OrElse
                (fields("height") IsNot Nothing AndAlso System.Math.Abs(after._height - CDbl(fields("height"))) > 1.0R) OrElse
                (anchor IsNot Nothing AndAlso (System.Math.Abs(after._left - CDbl(anchor.Left)) > 1.0R OrElse System.Math.Abs(after._top - CDbl(anchor.Top)) > 1.0R))
            If problem Then Throw New System.InvalidOperationException("Excel could not confirm the requested chart settings.")
        End Sub

        Private Shared Function PlotDirection(fields As Newtonsoft.Json.Linq.JObject) As Microsoft.Office.Interop.Excel.XlRowCol
            Return If(CStr(fields("plotby")) = "rows", Microsoft.Office.Interop.Excel.XlRowCol.xlRows, Microsoft.Office.Interop.Excel.XlRowCol.xlColumns)
        End Function

        Friend Shared Sub Apply(batch As ChatUndoStep, before As ChartView, fields As Newtonsoft.Json.Linq.JObject, source As Microsoft.Office.Interop.Excel.Range)
            Dim sheet = batch.Sheet
            Dim anchor = If(fields("anchor") Is Nothing, Nothing, sheet.Range(CStr(fields("anchor"))))
            Dim item As Microsoft.Office.Interop.Excel.ChartObject
            If source IsNot Nothing AndAlso sheet.Application.WorksheetFunction.CountA(source) = 0 Then Throw New System.InvalidOperationException("The chart data range is empty.")
            If before Is Nothing Then
                Dim collection = DirectCast(sheet.ChartObjects(), Microsoft.Office.Interop.Excel.ChartObjects)
                item = collection.Add(CDbl(anchor.Left), CDbl(anchor.Top), If(fields("width") Is Nothing, 432.0R, CDbl(fields("width"))),
                                      If(fields("height") Is Nothing, 252.0R, CDbl(fields("height"))))
            Else
                before.Verify()
                item = before._item
            End If
            Dim expected As ChartView = Nothing
            batch.Actions.Push(Sub()
                                   If expected IsNot Nothing Then expected.Verify()
                                   If before Is Nothing Then
                                       item.Delete()
                                   Else
                                       before.Restore(fields)
                                   End If
                               End Sub)
            Dim chart = item.Chart
            If fields("type") IsNot Nothing OrElse before Is Nothing Then
                chart.ChartType = Types(If(CStr(fields("type")), "column"))
            End If
            If source IsNot Nothing Then
                If fields("plotby") IsNot Nothing Then
                    chart.SetSourceData(source, PlotDirection(fields))
                ElseIf before IsNot Nothing Then
                    chart.SetSourceData(source, before._plot)
                Else
                    chart.SetSourceData(source)
                End If
            ElseIf fields("plotby") IsNot Nothing Then
                chart.PlotBy = PlotDirection(fields)
            End If
            If fields("style") IsNot Nothing Then chart.ChartStyle = CInt(fields("style"))
            For Each key In {"title", "xtitle", "ytitle"}
                If fields(key) IsNot Nothing Then PutTitle(chart, key, CStr(fields(key)))
            Next
            If fields("legend") IsNot Nothing Then PutLegend(chart, Legends(CStr(fields("legend"))))
            If before IsNot Nothing Then
                If anchor IsNot Nothing Then
                    item.Left = CDbl(anchor.Left)
                    item.Top = CDbl(anchor.Top)
                End If
                If fields("width") IsNot Nothing Then item.Width = CDbl(fields("width"))
                If fields("height") IsNot Nothing Then item.Height = CDbl(fields("height"))
            End If
            expected = New ChartView(item)
            CheckResult(expected, fields, anchor)
        End Sub
    End Class
End Class
