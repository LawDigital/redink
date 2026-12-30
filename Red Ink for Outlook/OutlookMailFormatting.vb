' Part of "Red Ink for Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: OutlookMailFormatting.vb
' Purpose: Plan native multilevel lists and scoped character edits for Inky Chat.
' Architecture: Model data is parsed into plain paragraphs and exact text spans.
' The same map drives review, plain-text output and the bounded WordEditor write.
' Only the UI-thread adapter at the end of this file accesses Office.
' =============================================================================
Option Strict On
Option Explicit On
Option Infer On

Friend NotInheritable Class MailLayoutException
    Inherits System.Exception
    Friend Sub New(reason As System.String)
        MyBase.New(reason)
    End Sub
End Class

Friend NotInheritable Class MailChatLayout
    Friend Const Guidance As System.String =
        "For insert, new, reply, forward, rewrite, selection or replace, supply finished text including all paragraphs in text, separated by newline. " &
        "To convert existing lists or paragraphs or restyle words without rewriting, use action format, empty text, and a unique enclosing quote copied exactly including line breaks. " &
        "With empty outer quote use the selection if present, otherwise the editable draft for explicit lists or formats. In selectionOnly mode keep the outer quote empty. " &
        "Use optional lists and formats arrays together or separately in a SINGLE action. Never output manual markers, HTML or Markdown for formatting. " &
        "For a simple list set style to bullets or numbers. For mixed or nested lists provide lists with ONE entry per text paragraph including ordinary paragraphs, in order. " &
        "Each list entry is {""type"":""numbers"",""level"":1} or {""type"":""bullets"",""level"":2}. Use null for ordinary text, {""type"":""none""} to remove list markers. " &
        "For text lists with typed prefixes use optional marker with the exact prefix including the following space, or empty marker to preserve an initial number belonging to the content. " &
        "Use whole paragraphs, start at level 1, increase by at most one, return to any parent, up to level 9. Existing native labels are absent from text. listContext gives their paragraph numbers and levels. " &
        "For example lists=[{""type"":""numbers"",""level"":1},{""type"":""bullets"",""level"":2},{""type"":""numbers"",""level"":1}]. " &
        "Use formats for one or more complete words or phrases in the resulting text or existing scope. Each needs an exact case-sensitive quote and at least one style property. Use bold, italic, underline, strikethrough, subscript or superscript as booleans. " &
        "Other properties are font_name, font_size_pt (1 to 1638 in half-point steps), font_color (#RRGGBB) and highlight (none, yellow, green, blue, red, turquoise, pink, gray). " &
        "Use false to remove only that attribute. For repeated phrases give occurrence as a 1-based number or ""all"" if explicitly requested. " &
        "Example formats=[{""quote"":""one"",""bold"":true,""italic"":true},{""quote"":""two"",""underline"":true}]. Do not use offsets. " &
        "Alternatively set style to bold, italic, underline, strikethrough or regular for an entire passage. Plain text mail supports lists but not character styles. " &
        "If a required character style cannot be stored in this draft, explain the need for HTML or Rich Text. Do not invent placeholder content."

    Friend NotInheritable Class ListInfo
        Public Property Paragraph As System.Int32
        Public Property Level As System.Int32
        Public Property Type As System.String
    End Class

    Friend NotInheritable Class Row
        Friend Kind As System.String = ""
        Friend Level, Ordinal As System.Int32
        Friend Label, Pattern, Literal As System.String
    End Class

    Friend NotInheritable Class Face
        Friend Quote As System.String = ""
        Friend Occurrence As System.Int32
        Friend Bold, Italic, Underline, Strike, Raised, Lowered As System.Nullable(Of System.Boolean)
        Friend Family As System.String = ""
        Friend Points As System.Single
        Friend Ink, Mark As System.Nullable(Of System.Int32)
        Friend OriginalCount As System.Int32
    End Class

    Friend NotInheritable Class Run
        Friend First, Length As System.Int32
        Friend Style As Face
    End Class

    Friend ReadOnly Rows As New System.Collections.Generic.List(Of Row)()
    Friend ReadOnly Faces As New System.Collections.Generic.List(Of Face)()
    Friend Scope As System.String
    Friend Original As System.String = ""
    Friend Proposed As System.String
    Friend ReadOnly Property OnlyFormatting As System.Boolean
        Get
            Return Scope <> "insert" AndAlso Scope <> "new" AndAlso Scope <> "reply" AndAlso Scope <> "forward" AndAlso
                System.String.Equals(Original, Proposed, System.StringComparison.Ordinal)
        End Get
    End Property
    Private _defaultList As System.String = ""

    Private Shared Function Member(obj As Newtonsoft.Json.Linq.JObject, key As System.String) As Newtonsoft.Json.Linq.JToken
        Return obj.GetValue(key, System.StringComparison.OrdinalIgnoreCase)
    End Function

    Private Shared Function Fields(item As Newtonsoft.Json.Linq.JToken, ParamArray allowed As System.String()) As Newtonsoft.Json.Linq.JObject
        Dim obj = TryCast(item, Newtonsoft.Json.Linq.JObject)
        If obj Is Nothing Then Throw New MailLayoutException("Expected an object for each list level or word style.")
        Dim names As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
        For Each prop As Newtonsoft.Json.Linq.JProperty In obj.Properties()
            If Not names.Add(prop.Name) OrElse System.Array.IndexOf(allowed, prop.Name.ToLowerInvariant()) < 0 Then
                Throw New MailLayoutException("The formatting request contains a duplicate or unsupported attribute.")
            End If
        Next
        Return obj
    End Function

    Private Shared Function Items(obj As Newtonsoft.Json.Linq.JObject, key As System.String) As Newtonsoft.Json.Linq.JArray
        Dim token = Member(obj, key)
        If token Is Nothing OrElse token.Type = Newtonsoft.Json.Linq.JTokenType.Null Then Return New Newtonsoft.Json.Linq.JArray()
        If token.Type <> Newtonsoft.Json.Linq.JTokenType.Array Then Throw New MailLayoutException("The list or word formatting is incomplete.")
        Return DirectCast(token, Newtonsoft.Json.Linq.JArray)
    End Function

    Private Shared Function Positive(token As Newtonsoft.Json.Linq.JToken) As System.Int32
        Dim number As System.Int32
        If (token.Type <> Newtonsoft.Json.Linq.JTokenType.String AndAlso token.Type <> Newtonsoft.Json.Linq.JTokenType.Integer) OrElse
            Not System.Int32.TryParse(token.ToString(), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, number) OrElse number < 1 Then
            Throw New MailLayoutException("Levels and occurrence numbers must be positive integers.")
        End If
        Return number
    End Function

    Private Shared Function ListKind(value As System.String) As System.String
        Select Case value.Trim().ToLowerInvariant()
            Case "bullet", "bullets", "unordered"
                Return "bullets"
            Case "number", "numbered", "numbers", "ordered"
                Return "numbers"
            Case "none"
                Return "none"
            Case Else
                Return ""
        End Select
    End Function

    Private Shared Sub Flag(ByRef current As System.Nullable(Of System.Boolean), value As System.Boolean)
        If current.HasValue AndAlso current.Value <> value Then Throw New MailLayoutException("Conflicting styles refer to the same text.")
        current = value
    End Sub

    Private Shared Sub Typography(obj As Newtonsoft.Json.Linq.JObject, result As Face)
        If Member(obj, "font_name") IsNot Nothing Then
            result.Family = MailChatPlan.Field(obj, "font_name").Trim()
            If result.Family.Length = 0 OrElse result.Family.Length > 128 OrElse
               System.Text.RegularExpressions.Regex.IsMatch(result.Family, "\p{Cc}") Then Throw New MailLayoutException("Choose a valid font name.")
        End If
        Dim size = Member(obj, "font_size_pt")
        If size IsNot Nothing Then
            Dim raw = If(size.Type = Newtonsoft.Json.Linq.JTokenType.String, CStr(size), size.ToString(Newtonsoft.Json.Formatting.None))
            If Not System.Single.TryParse(raw, System.Globalization.NumberStyles.AllowDecimalPoint, System.Globalization.CultureInfo.InvariantCulture, result.Points) OrElse
               System.Single.IsNaN(result.Points) OrElse result.Points < 1 OrElse result.Points > 1638 OrElse result.Points Mod 0.5F <> 0 Then
                Throw New MailLayoutException("Choose a font size from 1 to 1638 points in half-point steps.")
            End If
        End If
        If Member(obj, "font_color") IsNot Nothing Then
            Dim hex = MailChatPlan.Field(obj, "font_color").Trim()
            If Not System.Text.RegularExpressions.Regex.IsMatch(hex, "^#[0-9a-fA-F]{6}$") Then Throw New MailLayoutException("Use a font colour in #RRGGBB format.")
            result.Ink = System.Convert.ToInt32(hex.Substring(1, 2), 16) Or (System.Convert.ToInt32(hex.Substring(3, 2), 16) << 8) Or
                (System.Convert.ToInt32(hex.Substring(5, 2), 16) << 16)
        End If
        Dim mark = Member(obj, "highlight")
        If mark IsNot Nothing Then
            Select Case mark.ToString().Trim().ToLowerInvariant()
                Case "false", "none" : result.Mark = 0
                Case "blue" : result.Mark = 2
                Case "turquoise", "cyan" : result.Mark = 3
                Case "green", "brightgreen" : result.Mark = 4
                Case "pink", "magenta" : result.Mark = 5
                Case "red" : result.Mark = 6
                Case "true", "yellow" : result.Mark = 7
                Case "gray", "grey" : result.Mark = 16
                Case Else : Throw New MailLayoutException("Choose a supported highlight colour.")
            End Select
        End If
    End Sub

    Private Shared Function ReadFace(style As System.String, obj As Newtonsoft.Json.Linq.JObject) As Face
        Dim result As New Face()
        For Each name As System.String In style.ToLowerInvariant().Split(New System.Char() {" "c, ","c, "+"c}, System.StringSplitOptions.RemoveEmptyEntries)
            Select Case name
                Case "bold"
                    Flag(result.Bold, True)
                Case "italic"
                    Flag(result.Italic, True)
                Case "underline"
                    Flag(result.Underline, True)
                Case "strike", "strikethrough"
                    Flag(result.Strike, True)
                Case "regular"
                    Flag(result.Bold, False)
                    Flag(result.Italic, False)
                    Flag(result.Underline, False)
                    Flag(result.Strike, False)
                Case Else
                    Throw New MailLayoutException("Use bold, italic, underline, strikethrough or regular.")
            End Select
        Next
        If obj IsNot Nothing Then
            result.Quote = MailChatPlan.Field(obj, "quote")
            If System.String.IsNullOrWhiteSpace(result.Quote) OrElse result.Quote.Contains(Microsoft.VisualBasic.vbCr) Then
                Throw New MailLayoutException("Identify the exact words to style in each paragraph.")
            End If
            Dim occ = Member(obj, "occurrence")
            If occ IsNot Nothing Then
                result.Occurrence = If(System.String.Equals(occ.ToString(), "all", System.StringComparison.OrdinalIgnoreCase), -1, Positive(occ))
            End If
            Typography(obj, result)
            For Each key As System.String In {"bold", "italic", "underline", "strikethrough", "superscript", "subscript"}
                Dim token = Member(obj, key)
                If token Is Nothing Then Continue For
                Dim value As System.Boolean
                If (token.Type <> Newtonsoft.Json.Linq.JTokenType.Boolean AndAlso token.Type <> Newtonsoft.Json.Linq.JTokenType.String) OrElse
                    Not System.Boolean.TryParse(token.ToString(), value) Then Throw New MailLayoutException("A word style must be on or off.")
                Select Case key
                    Case "bold"
                        Flag(result.Bold, value)
                    Case "italic"
                        Flag(result.Italic, value)
                    Case "underline"
                        Flag(result.Underline, value)
                    Case "superscript"
                        Flag(result.Raised, value)
                        If value Then Flag(result.Lowered, False)
                    Case "subscript"
                        Flag(result.Lowered, value)
                        If value Then Flag(result.Raised, False)
                    Case "strikethrough"
                        Flag(result.Strike, value)
                End Select
            Next
        End If
        If Not (result.Bold.HasValue OrElse result.Italic.HasValue OrElse result.Underline.HasValue OrElse result.Strike.HasValue OrElse
                result.Raised.HasValue OrElse result.Lowered.HasValue OrElse result.Family <> "" OrElse result.Points > 0 OrElse result.Ink.HasValue OrElse result.Mark.HasValue) Then
            Throw New MailLayoutException("No word style was specified.")
        End If
        Return result
    End Function

    Friend Shared Function Parse(obj As Newtonsoft.Json.Linq.JObject, plan As MailChatPlan) As MailChatLayout
        Dim result As New MailChatLayout()
        Dim lines = Items(obj, "lists")
        Dim formats = Items(obj, "formats")
        If lines.Count = 0 AndAlso formats.Count = 0 AndAlso plan.Style = "" Then
            If plan.Kind = "format" Then Throw New MailLayoutException("Please specify a list or character style.")
            Return Nothing
        End If
        If plan.Kind = "subject" OrElse plan.Kind = "answer" Then Throw New System.IO.InvalidDataException()
        result._defaultList = ListKind(plan.Style)
        If plan.Style <> "" AndAlso result._defaultList = "" Then result.Faces.Add(ReadFace(plan.Style, Nothing))
        For Each entry As Newtonsoft.Json.Linq.JToken In formats
            Dim spec = Fields(entry, "quote", "style", "occurrence", "bold", "italic", "underline", "strikethrough",
                              "superscript", "subscript", "font_name", "font_size_pt", "font_color", "highlight")
            result.Faces.Add(ReadFace(MailChatPlan.Field(spec, "style"), spec))
        Next
        For Each entry As Newtonsoft.Json.Linq.JToken In lines
            Dim item As New Row()
            If entry.Type <> Newtonsoft.Json.Linq.JTokenType.Null Then
                Dim level As Newtonsoft.Json.Linq.JToken = Nothing
                If entry.Type = Newtonsoft.Json.Linq.JTokenType.String Then
                    item.Kind = ListKind(CStr(entry))
                Else
                    Dim spec = Fields(entry, "type", "level", "marker")
                    If Member(spec, "marker") IsNot Nothing Then item.Literal = MailChatPlan.Field(spec, "marker")
                    item.Kind = ListKind(MailChatPlan.Field(spec, "type"))
                    If Member(spec, "type") Is Nothing Then item.Kind = result._defaultList
                    level = Member(spec, "level")
                End If
                If item.Kind = "" Then Throw New MailLayoutException("Choose bullets or numbers for each list level.")
                If item.Kind <> "none" Then item.Level = If(level Is Nothing, 1, Positive(level))
            End If
            result.Rows.Add(item)
        Next
        If lines.Count > 0 AndAlso Not result.Rows.Exists(Function(row) row.Kind <> "") Then Throw New MailLayoutException("No list paragraphs were specified.")
        Return result
    End Function

    ' Bind before showing a dialog or changing the document. The original
    ' selection and the mail behind the edit boundary are never broadened.
    Friend Sub Bind(plan As MailChatPlan, target As WordAutoPane.ReplyTarget, selected As System.String,
                    existing As ListInfo(), selectionOnly As System.Boolean)
        Scope = plan.Kind
        Dim draft = If(target Is Nothing, "", target.Before & target.After)
        Dim first As System.Int32 = 0
        If Scope = "format" Then
            If plan.Quote <> "" Then
                Scope = "replace"
            ElseIf selected <> "" Then
                Scope = "selection"
            ElseIf Not selectionOnly AndAlso (Rows.Count > 0 OrElse Faces.Exists(Function(f) f.Quote <> "")) Then
                Scope = "rewrite"
            Else
                Throw New MailLayoutException("Select the text to format or give a unique phrase from the editable mail.")
            End If
        End If
        Select Case Scope
            Case "replace"
                first = MailChatPlan.UniqueOffset(draft, plan.Quote)
                If first < 0 Then Throw New MailLayoutException("The quoted text is missing or ambiguous. Select the exact passage.")
                Original = plan.Quote
            Case "selection"
                Original = selected.TrimEnd(Microsoft.VisualBasic.ChrW(13))
                first = target.Before.Length
                If Original.Length = 0 Then Throw New MailLayoutException("Select text in the editable part of the mail.")
            Case "rewrite"
                Original = draft.TrimEnd(Microsoft.VisualBasic.ChrW(13))
        End Select
        Dim logical = If(plan.Kind = "format", Original, plan.Text)
        If plan.Kind <> "format" AndAlso (_defaultList <> "" OrElse Rows.Count > 0) Then
            If Rows.Count = 0 Then
                logical = logical.Trim(Microsoft.VisualBasic.ChrW(13))
            ElseIf logical.EndsWith(Microsoft.VisualBasic.vbCr, System.StringComparison.Ordinal) AndAlso
                logical.Split(Microsoft.VisualBasic.ChrW(13)).Length = Rows.Count + 1 Then
                logical = logical.Substring(0, logical.Length - 1)
            End If
        End If
        Dim parts = logical.Split(Microsoft.VisualBasic.ChrW(13))
        Dim firstParagraph As System.Int32 = If(selectionOnly, 1, draft.Substring(0, first).Split(Microsoft.VisualBasic.ChrW(13)).Length)
        If Rows.Count > 0 OrElse _defaultList <> "" Then
            If Rows.Count > 0 AndAlso Rows.Count <> parts.Length Then Throw New MailLayoutException("The number of list entries does not match the paragraphs.")
            Dim implicit As System.Boolean = Rows.Count = 0
            Dim prefixes As System.Boolean() = TypedPrefixes(parts)
            Dim nativeRows As New System.Collections.Generic.Dictionary(Of System.Int32, ListInfo)()
            If existing IsNot Nothing Then
                For Each info As ListInfo In existing
                    nativeRows(info.Paragraph) = info
                Next
            End If
            Dim previous As System.Int32 = 0
            Dim depthMap As New System.Collections.Generic.List(Of System.Int32)()
            For i As System.Int32 = 0 To parts.Length - 1
                Dim rowNumber As System.Int32 = i + firstParagraph
                Dim native As ListInfo = Nothing
                nativeRows.TryGetValue(rowNumber, native)
                If implicit Then
                    Dim d As System.Int32 = 1
                    If plan.Kind = "format" AndAlso native IsNot Nothing Then
                        d = native.Level
                    Else
                        Dim spaces As System.Int32 = parts(i).Length - parts(i).TrimStart().Length
                        If spaces > 0 Then
                            If depthMap.Count = 0 Then depthMap.Add(0)
                            While depthMap.Count > 1 AndAlso depthMap(depthMap.Count - 1) > spaces
                                depthMap.RemoveAt(depthMap.Count - 1)
                            End While
                            If spaces > depthMap(depthMap.Count - 1) Then depthMap.Add(spaces)
                            d = depthMap.Count
                        Else
                            depthMap.Clear()
                        End If
                    End If
                    Rows.Add(New Row With {.Kind = _defaultList, .Level = If(_defaultList = "none", 0, d)})
                End If
                Dim item = Rows(i)
                ' A selection may start part-way down a real outline. Retain
                ' that absolute depth when only the marker kind is changing.
                If i = 0 AndAlso implicit AndAlso native IsNot Nothing AndAlso plan.Kind = "format" Then previous = native.Level - 1
                If item.Level > 9 OrElse item.Level > previous + 1 Then Throw New MailLayoutException("Start at level 1 and increase the list depth by one level at a time, up to 9.")
                previous = item.Level
                If item.Kind = "" Then Continue For
                If plan.Kind <> "format" OrElse native Is Nothing Then
                    parts(i) = StripMarker(parts(i), prefixes(i), item.Literal)
                End If
                If System.String.IsNullOrWhiteSpace(parts(i)) Then Throw New MailLayoutException("Each list item must have text.")
            Next
            If Scope = "selection" OrElse Scope = "rewrite" OrElse Scope = "replace" Then
                Dim finish = first + Original.Length
                Dim splitFirst = Rows(0).Kind <> "" AndAlso first > 0 AndAlso draft(first - 1) <> Microsoft.VisualBasic.ChrW(13)
                Dim splitLast = Rows(Rows.Count - 1).Kind <> "" AndAlso finish < draft.Length AndAlso draft(finish) <> Microsoft.VisualBasic.ChrW(13)
                If splitFirst OrElse splitLast Then
                    ' A replacement in the middle of a paragraph needs its own
                    ' paragraph boundaries. Include them in preview and validation.
                    ' Formatting alone must never split the user's paragraph.
                    If plan.Kind <> "selection" OrElse (splitFirst AndAlso Rows(0).Level = 0) OrElse
                       (splitLast AndAlso Rows(Rows.Count - 1).Level = 0) Then
                        Throw New MailLayoutException("Select whole paragraphs to convert them into a list.")
                    End If
                    Dim lines As New System.Collections.Generic.List(Of System.String)(parts)
                    If splitFirst Then
                        Rows.Insert(0, New Row())
                        lines.Insert(0, "")
                    End If
                    If splitLast Then
                        Rows.Add(New Row())
                        lines.Add("")
                    End If
                    parts = lines.ToArray()
                End If
            End If
            NumberRows()
        End If
        Proposed = System.String.Join(Microsoft.VisualBasic.vbCr, parts)
        If System.String.IsNullOrWhiteSpace(Proposed) Then Throw New MailLayoutException("The requested passage is empty.")
        plan.Text = Proposed
        Resolve(Proposed)
    End Sub

    Private Shared ReadOnly Marker As New System.Text.RegularExpressions.Regex(
        "\A(?:[-*•◦▪‣–]|(\d{1,3}(?:\.\d{1,3})*)[.)])[\t ]+", System.Text.RegularExpressions.RegexOptions.CultureInvariant)

    ' Per indentation level, only infer a numeric marker when a neighbouring
    ' sibling confirms the sequence. Lone dates, years and quantities survive.
    Private Shared Function TypedPrefixes(lines As System.String()) As System.Boolean()
        Dim remove(lines.Length - 1) As System.Boolean
        Dim last As New System.Collections.Generic.Dictionary(Of System.String, System.Int32)(System.StringComparer.Ordinal)
        Dim numbers(lines.Length - 1) As System.Int32
        For i As System.Int32 = 0 To lines.Length - 1
            Dim value = lines(i).TrimStart()
            Dim literal = Marker.Match(value)
            If Not literal.Success Then
                last.Clear()
                Continue For
            End If
            Dim number = literal.Groups(1).Value
            Dim cut = number.LastIndexOf("."c) + 1
            Dim key = (lines(i).Length - value.Length).ToString(System.Globalization.CultureInfo.InvariantCulture) & "/" & number.Substring(0, cut)
            Dim prior As System.Int32
            Dim hasPrevious = last.TryGetValue(key, prior)
            last(key) = i
            If number = "" Then
                remove(i) = True
                Continue For
            End If
            If Not System.Int32.TryParse(number.Substring(cut), numbers(i)) Then Continue For
            If (cut > 0 OrElse lines(i).Length > value.Length) AndAlso numbers(i) = 1 AndAlso last.Count > 1 Then remove(i) = True
            If hasPrevious AndAlso (numbers(i) = numbers(prior) + 1 OrElse (numbers(prior) = 0 AndAlso numbers(i) = i + 1)) Then
                remove(prior) = True
                remove(i) = True
            End If
        Next
        Return remove
    End Function

    Private Shared Function StripMarker(value As System.String, inferred As System.Boolean, declared As System.String) As System.String
        Dim text = value.TrimStart(" "c, Microsoft.VisualBasic.ChrW(9))
        Dim literal = Marker.Match(text)
        If declared IsNot Nothing Then
            If declared = "" Then Return text
            If Not literal.Success OrElse Not System.String.Equals(literal.Value, declared.TrimStart(), System.StringComparison.Ordinal) Then
                Throw New MailLayoutException("A list prefix does not match the paragraph. Select the original list and try again.")
            End If
        ElseIf Not inferred Then
            Return text
        End If
        Return text.Substring(literal.Length)
    End Function

    Private Sub NumberRows()
        Dim counts(9) As System.Int32
        Dim kinds(9) As System.String
        For Each item As Row In Rows
            Dim depth = item.Level
            For k As System.Int32 = depth + 1 To 9
                counts(k) = 0
                kinds(k) = ""
            Next
            If depth = 0 Then Continue For
            If kinds(depth) <> item.Kind Then counts(depth) = 0
            kinds(depth) = item.Kind
            counts(depth) += 1
            item.Ordinal = counts(depth)
            If item.Kind = "bullets" Then
                item.Label = If(depth Mod 3 = 1, "•", If(depth Mod 3 = 2, "◦", "▪"))
                item.Pattern = item.Label
            Else
                Dim first As System.Int32 = depth
                While first > 1 AndAlso kinds(first - 1) = "numbers"
                    first -= 1
                End While
                For k As System.Int32 = first To depth
                    item.Label &= counts(k).ToString(System.Globalization.CultureInfo.InvariantCulture) & "."
                    item.Pattern &= "%" & k.ToString(System.Globalization.CultureInfo.InvariantCulture) & "."
                Next
            End If
        Next
    End Sub

    Private Shared Function Conflict(a As System.Nullable(Of System.Boolean), b As System.Nullable(Of System.Boolean)) As System.Boolean
        Return a.HasValue AndAlso b.HasValue AndAlso a.Value <> b.Value
    End Function

    Private Shared Function WordChar(value As System.Char) As System.Boolean
        Return System.Char.IsLetterOrDigit(value) OrElse value = "_"c OrElse
            System.Char.GetUnicodeCategory(value) = System.Globalization.UnicodeCategory.NonSpacingMark
    End Function

    Friend Function Resolve(text As System.String) As System.Collections.Generic.List(Of Run)
        Dim result As New System.Collections.Generic.List(Of Run)()
        If Rows.Count > 0 Then
            Dim lines = text.Split(Microsoft.VisualBasic.ChrW(13))
            If lines.Length <> Rows.Count Then Throw New MailLayoutException("Keep the list paragraphs together or request a revised list.")
            For i As System.Int32 = 0 To lines.Length - 1
                If Rows(i).Kind <> "" AndAlso System.String.IsNullOrWhiteSpace(lines(i)) Then Throw New MailLayoutException("The reviewed list contains an empty item.")
            Next
        End If
        For Each faceItem As Face In Faces
            Dim offsets As New System.Collections.Generic.List(Of System.Int32)()
            If faceItem.Quote = "" Then
                offsets.Add(0)
            Else
                Dim at As System.Int32 = text.IndexOf(faceItem.Quote, System.StringComparison.Ordinal)
                While at >= 0
                    Dim finish = at + faceItem.Quote.Length
                    If (at = 0 OrElse Not WordChar(text(at)) OrElse Not WordChar(text(at - 1))) AndAlso
                        (finish = text.Length OrElse Not WordChar(text(finish - 1)) OrElse Not WordChar(text(finish))) Then
                        offsets.Add(at)
                    End If
                    at = text.IndexOf(faceItem.Quote, finish, System.StringComparison.Ordinal)
                End While
            End If
            If offsets.Count = 0 OrElse faceItem.Occurrence > offsets.Count OrElse (faceItem.Occurrence = 0 AndAlso offsets.Count <> 1) OrElse
                (faceItem.OriginalCount <> 0 AndAlso faceItem.OriginalCount <> offsets.Count) Then
                Throw New MailLayoutException("The words to format are missing or ambiguous. Select the passage or specify which occurrence to change.")
            End If
            faceItem.OriginalCount = offsets.Count
            For i As System.Int32 = 0 To offsets.Count - 1
                If faceItem.Occurrence > 0 AndAlso i + 1 <> faceItem.Occurrence Then Continue For
                Dim span As New Run With {.First = offsets(i), .Length = If(faceItem.Quote = "", text.Length, faceItem.Quote.Length), .Style = faceItem}
                If result.Count >= 2048 Then Throw New MailLayoutException("Select a smaller passage for this many separate word formats.")
                For Each other As Run In result
                    If other.First + other.Length <= span.First OrElse span.First + span.Length <= other.First Then Continue For
                    Dim old = other.Style
                    If Conflict(old.Bold, faceItem.Bold) OrElse Conflict(old.Italic, faceItem.Italic) OrElse
                        Conflict(old.Underline, faceItem.Underline) OrElse Conflict(old.Strike, faceItem.Strike) OrElse
                        Conflict(old.Raised, faceItem.Raised) OrElse Conflict(old.Lowered, faceItem.Lowered) OrElse
                        (old.Family <> "" AndAlso faceItem.Family <> "" AndAlso Not System.String.Equals(old.Family, faceItem.Family, System.StringComparison.OrdinalIgnoreCase)) OrElse
                        (old.Points > 0 AndAlso faceItem.Points > 0 AndAlso old.Points <> faceItem.Points) OrElse
                        (old.Ink.HasValue AndAlso faceItem.Ink.HasValue AndAlso old.Ink.Value <> faceItem.Ink.Value) OrElse
                        (old.Mark.HasValue AndAlso faceItem.Mark.HasValue AndAlso old.Mark.Value <> faceItem.Mark.Value) Then
                        Throw New MailLayoutException("Conflicting styles refer to the same words.")
                    End If
                Next
                result.Add(span)
            Next
        Next
        Return result
    End Function

    ' The returned preview map translates logical positions to positions in
    ' a RichTextBox (one LF per break). List markers never enter a rich draft.
    Friend Function Display(text As System.String, Optional offsets As System.Int32() = Nothing) As System.String
        If Rows.Count = 0 Then
            If offsets IsNot Nothing Then
                For i As System.Int32 = 0 To text.Length
                    offsets(i) = i
                Next
            End If
            Return text
        End If
        Dim lines = text.Split(Microsoft.VisualBasic.ChrW(13))
        If lines.Length <> Rows.Count Then Throw New MailLayoutException("Keep each list item on its own line.")
        Dim first As System.Int32 = 0
        Dim delta As System.Int32 = 0
        For i As System.Int32 = 0 To lines.Length - 1
            Dim item = Rows(i)
            Dim prefix As System.String = If(item.Level > 0, New System.String(" "c, 2 * (item.Level - 1)) & item.Label & " ", "")
            If offsets IsNot Nothing Then
                delta += prefix.Length
                For k As System.Int32 = first To first + lines(i).Length
                    offsets(k) = k + delta
                Next
            End If
            first += lines(i).Length + 1
            lines(i) = prefix & lines(i)
        Next
        Return System.String.Join(Microsoft.VisualBasic.vbCr, lines)
    End Function
End Class

' Apply native bullets directly. Only structured outlines and numbering need
' a document-local template. Never change existing templates or galleries.
Friend NotInheritable Class MailChatRenderer
    Private ReadOnly _layout As MailChatLayout
    Private ReadOnly _plain As System.Boolean
    Private ReadOnly _runs As System.Collections.Generic.List(Of MailChatLayout.Run)
    Private ReadOnly _markerName As System.String
    Private ReadOnly _markerSize As System.Single
    Private ReadOnly _templates As Microsoft.Office.Interop.Word.ListTemplate()
    Friend ReadOnly Body As System.String

    Friend Sub New(plan As MailChatPlan, point As Microsoft.Office.Interop.Word.Range, plain As System.Boolean)
        _layout = plan.Layout
        _plain = plain
        If plain AndAlso _layout IsNot Nothing AndAlso _layout.Faces.Count > 0 Then Throw New MailLayoutException(
            "Plain text mail cannot store word formatting. Switch the message to HTML or Rich Text first.")
        Dim text = plan.Text
        If _layout IsNot Nothing Then
            _runs = _layout.Resolve(text)
            If plain Then text = _layout.Display(text)
        End If
        Body = If(plan.Kind = "format", text, Global.SharedLibrary.SharedLibrary.SharedMethods.TypingQuotes.ForRange(point, mail:=True).FormatProse(text))
        If _layout Is Nothing OrElse plain Then Return
        If Body.Length <> text.Length OrElse Body.Split(Microsoft.VisualBasic.ChrW(13)).Length <> text.Split(Microsoft.VisualBasic.ChrW(13)).Length Then
            Throw New MailLayoutException("The typed punctuation changed the formatting boundaries.")
        End If
        If _layout.Rows.Count = 0 Then Return
        ' Collapsed ranges on blank WordEditor paragraphs can have no readable
        ' character font. The native list can retain its default marker font.
        Try
            _markerName = point.Font.Name
            _markerSize = point.Font.Size
        Catch ex As System.Runtime.InteropServices.COMException
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("OUTLOOK_CHAT_LIST_FONT", ex.HResult.ToString("X8"))
        End Try
        _templates = New Microsoft.Office.Interop.Word.ListTemplate(_layout.Rows.Count - 1) {}
    End Sub

    Private Sub CreateTemplates(doc As Microsoft.Office.Interop.Word.Document)
        ' WordEditor can apply its own bullets even when custom template
        ' creation is unavailable. Keep whole nested outlines on one path.
        Dim flat As System.Boolean = Not _layout.Rows.Exists(Function(row) row.Level > 1)
        Dim active As Microsoft.Office.Interop.Word.ListTemplate = Nothing
        Dim firstLevel As System.Int32 = 0
        Dim definitions(9) As MailChatLayout.Row
        Dim parents(9) As MailChatLayout.Row
        For i As System.Int32 = 0 To _layout.Rows.Count - 1
            Dim item = _layout.Rows(i)
            Dim d = item.Level
            If d = 0 OrElse (flat AndAlso item.Kind = "bullets") Then
                active = Nothing
                Continue For
            End If
            parents(d) = item
            ' A single native template has only one marker format per level.
            ' Split at incompatible branches and seed the new branch counters.
            If active Is Nothing OrElse d < firstLevel OrElse (definitions(d) IsNot Nothing AndAlso definitions(d).Pattern <> item.Pattern) Then
                firstLevel = d
                active = doc.ListTemplates.Add(OutlineNumbered:=True)
                System.Array.Clear(definitions, 0, definitions.Length)
                For k As System.Int32 = 1 To d - 1
                    If parents(k) Is Nothing Then Continue For
                    Configure(active.ListLevels(k), parents(k))
                    definitions(k) = parents(k)
                Next
            End If
            If definitions(d) Is Nothing Then
                Configure(active.ListLevels(d), item)
                definitions(d) = item
            End If
            _templates(i) = active
        Next
    End Sub

    Private Sub Configure(level As Microsoft.Office.Interop.Word.ListLevel, item As MailChatLayout.Row)
        If item.Kind = "bullets" Then
            level.NumberStyle = Microsoft.Office.Interop.Word.WdListNumberStyle.wdListNumberStyleBullet
            level.NumberFormat = item.Pattern
        Else
            level.NumberStyle = Microsoft.Office.Interop.Word.WdListNumberStyle.wdListNumberStyleArabic
            level.NumberFormat = item.Pattern
            level.StartAt = item.Ordinal
        End If
        ' ResetOnHigher controls counters. A bullet has no counter to restart.
        If item.Kind = "numbers" AndAlso item.Level > 1 Then level.ResetOnHigher = item.Level - 1
        Try
            If Not System.String.IsNullOrWhiteSpace(_markerName) Then level.Font.Name = _markerName
            If _markerSize > 0 AndAlso _markerSize < 1000 Then level.Font.Size = _markerSize
        Catch ex As System.Runtime.InteropServices.COMException
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("OUTLOOK_CHAT_LIST_MARKER", ex.HResult.ToString("X8"))
        End Try
        level.NumberPosition = 18.0F * (item.Level - 1)
        level.TextPosition = level.NumberPosition + System.Math.Max(18.0F, 6.0F * item.Label.Length + 6.0F)
        level.TabPosition = level.TextPosition
        level.TrailingCharacter = Microsoft.Office.Interop.Word.WdTrailingCharacter.wdTrailingTab
    End Sub

    Friend Shared Function NativeKind(hit As Microsoft.Office.Interop.Word.Range, ByRef level As System.Int32) As System.String
        Dim form = hit.ListFormat
        level = 0
        If form.ListType = Microsoft.Office.Interop.Word.WdListType.wdListNoNumbering Then Return "none"
        level = form.ListLevelNumber
        If level < 1 OrElse level > 9 Then Throw New MailLayoutException("The paragraph does not have a readable list level.")
        If form.ListType = Microsoft.Office.Interop.Word.WdListType.wdListBullet Then Return "bullets"
        If form.ListType = Microsoft.Office.Interop.Word.WdListType.wdListSimpleNumbering Then Return "numbers"
        Dim template = form.ListTemplate
        If template Is Nothing Then Throw New MailLayoutException("The existing list template is unavailable.")
        Return If(template.ListLevels(level).NumberStyle = Microsoft.Office.Interop.Word.WdListNumberStyle.wdListNumberStyleBullet, "bullets", "numbers")
    End Function

    Private Shared Function Part(area As Microsoft.Office.Interop.Word.Range, text As System.String, first As System.Int32,
                                 length As System.Int32, paragraph As System.Boolean) As Microsoft.Office.Interop.Word.Range
        Dim hit = area.Duplicate
        hit.SetRange(ThisAddIn.MailOffset(area, text, first), ThisAddIn.MailOffset(area, text, first + length))
        If hit.Start < area.Start OrElse hit.End > area.End OrElse hit.End <= hit.Start OrElse
            Not System.String.Equals(hit.Text, text.Substring(first, length), System.StringComparison.Ordinal) OrElse
            hit.Fields.Count > 0 OrElse hit.Hyperlinks.Count > 0 OrElse hit.Tables.Count > 0 OrElse hit.InlineShapes.Count > 0 OrElse
            hit.ContentControls.Count > 0 OrElse hit.ParentContentControl IsNot Nothing OrElse
            CBool(hit.Information(Microsoft.Office.Interop.Word.WdInformation.wdInFieldCode)) OrElse
            CBool(hit.Information(Microsoft.Office.Interop.Word.WdInformation.wdInFieldResult)) Then
            Throw New MailLayoutException("The requested formatting reaches a protected object or an ambiguous text range.")
        End If
        If paragraph AndAlso (hit.Paragraphs.Count <> 1 OrElse hit.Paragraphs.First.Range.Start <> hit.Start OrElse
            hit.Paragraphs.Last.Range.End <> hit.End + 1) Then Throw New MailLayoutException("A list item must occupy one complete editable paragraph.")
        Return hit
    End Function

    Private Shared Function CharacterStyle(hit As Microsoft.Office.Interop.Word.Range, face As MailChatLayout.Face, write As System.Boolean) As System.Boolean
        If face.Family <> "" Then
            If write Then hit.Font.Name = face.Family
            If Not System.String.Equals(hit.Font.Name, face.Family, System.StringComparison.OrdinalIgnoreCase) Then Return False
        End If
        If face.Points > 0 Then
            If write Then hit.Font.Size = face.Points
            If hit.Font.Size <> face.Points Then Return False
        End If
        If face.Ink.HasValue Then
            If write Then hit.Font.Color = CType(face.Ink.Value, Microsoft.Office.Interop.Word.WdColor)
            If CInt(hit.Font.Color) <> face.Ink.Value Then Return False
        End If
        If face.Mark.HasValue Then
            If write Then hit.HighlightColorIndex = CType(face.Mark.Value, Microsoft.Office.Interop.Word.WdColorIndex)
            If CInt(hit.HighlightColorIndex) <> face.Mark.Value Then Return False
        End If
        If face.Raised.HasValue Then
            Dim value As System.Int32 = If(face.Raised.Value, -1, 0)
            If write Then hit.Font.Superscript = value
            If hit.Font.Superscript <> value Then Return False
        End If
        If face.Lowered.HasValue Then
            Dim value As System.Int32 = If(face.Lowered.Value, -1, 0)
            If write Then hit.Font.Subscript = value
            If hit.Font.Subscript <> value Then Return False
        End If
        If face.Bold.HasValue Then
            Dim value As System.Int32 = If(face.Bold.Value, -1, 0)
            If write Then hit.Bold = value
            If hit.Bold <> value Then Return False
        End If
        If face.Italic.HasValue Then
            Dim value As System.Int32 = If(face.Italic.Value, -1, 0)
            If write Then hit.Italic = value
            If hit.Italic <> value Then Return False
        End If
        If face.Underline.HasValue Then
            Dim value = If(face.Underline.Value, Microsoft.Office.Interop.Word.WdUnderline.wdUnderlineSingle, Microsoft.Office.Interop.Word.WdUnderline.wdUnderlineNone)
            If write Then hit.Underline = value
            If hit.Underline <> value Then Return False
        End If
        If face.Strike.HasValue Then
            Dim value As System.Int32 = If(face.Strike.Value, -1, 0)
            If write Then hit.Font.StrikeThrough = value
            If hit.Font.StrikeThrough <> value Then Return False
        End If
        Return True
    End Function

    Private Shared Sub ApplyFlatBullet(hit As Microsoft.Office.Interop.Word.Range)
        ' ApplyBulletDefault toggles existing bullets off. Inspect the actual
        ' paragraph first, including formatting inherited at insertion time.
        Dim form = hit.ListFormat
        If form.ListType <> Microsoft.Office.Interop.Word.WdListType.wdListNoNumbering Then
            Dim level As System.Int32
            If NativeKind(hit, level) = "bullets" AndAlso level = 1 Then Return
            form.RemoveNumbers()
        End If
        Dim behavior As System.Object = Microsoft.Office.Interop.Word.WdDefaultListBehavior.wdWord9ListBehavior
        hit.ListFormat.ApplyBulletDefault(behavior)
    End Sub

    Private _prepared As System.Boolean
    Friend Sub Prepare(doc As Microsoft.Office.Interop.Word.Document)
        If _templates IsNot Nothing AndAlso Not _prepared Then
            CreateTemplates(doc)
            _prepared = True
        End If
    End Sub

    Friend Function Apply(area As Microsoft.Office.Interop.Word.Range, token As System.Threading.CancellationToken,
                          current As System.Func(Of System.Boolean), ByRef attempted As System.Boolean,
                          Optional editable As System.Func(Of Microsoft.Office.Interop.Word.Range, System.Boolean) = Nothing) As System.Boolean
        If _layout Is Nothing OrElse _plain Then Return True
        If Not current() OrElse Not System.String.Equals(area.Text, Body, System.StringComparison.Ordinal) Then Return False
        Dim words As New System.Collections.Generic.List(Of Microsoft.Office.Interop.Word.Range)()
        Dim lines As New System.Collections.Generic.List(Of Microsoft.Office.Interop.Word.Range)()
        ' Resolve ALL requested locations before applying even the first attribute.
        For Each span As MailChatLayout.Run In _runs
            words.Add(Part(area, Body, span.First, span.Length, False))
        Next
        If _templates IsNot Nothing Then
            Dim values = Body.Split(Microsoft.VisualBasic.ChrW(13))
            Dim offset As System.Int32 = 0
            For i As System.Int32 = 0 To values.Length - 1
                lines.Add(If(_layout.Rows(i).Kind = "", Nothing, Part(area, Body, offset, values(i).Length, True)))
                offset += values(i).Length + 1
            Next
        End If
        If editable IsNot Nothing Then
            For Each span As Microsoft.Office.Interop.Word.Range In words
                If Not editable(span) Then Throw New MailLayoutException("The word is part of a protected revision.")
            Next
            For Each span As Microsoft.Office.Interop.Word.Range In lines
                If span IsNot Nothing AndAlso Not editable(span) Then Throw New MailLayoutException("The list contains a protected revision.")
            Next
        End If
        token.ThrowIfCancellationRequested()
        If Not current() Then Return False
        If _templates IsNot Nothing Then Prepare(area.Document)
        For i As System.Int32 = 0 To lines.Count - 1
            Dim hit = lines(i)
            If hit Is Nothing Then Continue For
            token.ThrowIfCancellationRequested()
            Dim item = _layout.Rows(i)
            attempted = True
            ' WordEditor may replace a paragraph's base font with the
            ' list default. Leave heterogeneous runs and unrelated traits alone.
            Dim name As System.String = hit.Font.Name
            Dim size As System.Single = hit.Font.Size
            If item.Kind = "none" Then
                If hit.ListFormat.ListType <> Microsoft.Office.Interop.Word.WdListType.wdListNoNumbering Then hit.ListFormat.RemoveNumbers()
            ElseIf item.Kind = "bullets" AndAlso item.Level = 1 AndAlso _templates(i) Is Nothing AndAlso _prepared Then
                ApplyFlatBullet(hit)
            Else
                Dim applyLevel As System.Object = item.Level
                Dim carry As System.Boolean = i > 0 AndAlso _templates(i) Is _templates(i - 1)
                hit.ListFormat.ApplyListTemplateWithLevel(ListTemplate:=_templates(i), ContinuePreviousList:=(carry),
                    ApplyTo:=Microsoft.Office.Interop.Word.WdListApplyTo.wdListApplyToSelection,
                    DefaultListBehavior:=Microsoft.Office.Interop.Word.WdDefaultListBehavior.wdWord10ListBehavior, ApplyLevel:=applyLevel)
            End If
            If Not System.String.IsNullOrWhiteSpace(name) AndAlso Not System.String.Equals(hit.Font.Name, name, System.StringComparison.OrdinalIgnoreCase) Then hit.Font.Name = name
            If size > 0 AndAlso size < 1000 AndAlso hit.Font.Size <> size Then hit.Font.Size = size
        Next
        For i As System.Int32 = 0 To words.Count - 1
            token.ThrowIfCancellationRequested()
            attempted = True
            If Not CharacterStyle(words(i), _runs(i).Style, True) Then Return False
        Next
        For i As System.Int32 = 0 To lines.Count - 1
            If lines(i) Is Nothing Then Continue For
            Dim item = _layout.Rows(i)
            Dim level As System.Int32 = 0
            If NativeKind(lines(i), level) <> item.Kind OrElse level <> item.Level Then Return False
            If item.Kind = "numbers" AndAlso lines(i).ListFormat.ListValue <> item.Ordinal Then Return False
        Next
        For i As System.Int32 = 0 To words.Count - 1
            If Not CharacterStyle(words(i), _runs(i).Style, False) Then Return False
        Next
        Return current() AndAlso System.String.Equals(area.Text, Body, System.StringComparison.Ordinal)
    End Function
End Class

Partial Friend NotInheritable Class WordAutoPane
    ' Word omits native labels from Range.Text. Describe only the requested
    ' scope. Never enumerate paragraphs in the signature or quoted thread.
    Friend Function ChatLists(target As ReplyTarget, selectionOnly As System.Boolean) As MailChatLayout.ListInfo()
        Dim info As New System.Collections.Generic.List(Of MailChatLayout.ListInfo)()
        If IsPlainMail() Then Return info.ToArray()
        Try
            Dim area = Document.Range((If(selectionOnly, target.Position, 0)), (If(selectionOnly, target.SelectionEnd, target.Limit)))
            If area.End <= area.Start OrElse area.ListFormat.ListType = Microsoft.Office.Interop.Word.WdListType.wdListNoNumbering Then Return info.ToArray()
            Dim paragraphs = area.Paragraphs
            For index As System.Int32 = 1 To paragraphs.Count
                Dim line = paragraphs(index).Range
                If line.Start >= area.End OrElse line.End <= area.Start Then Continue For
                Dim depth As System.Int32 = 0
                Dim kind = MailChatRenderer.NativeKind(line, depth)
                If kind <> "none" Then info.Add(New MailChatLayout.ListInfo With {.Paragraph = index, .Type = kind, .Level = depth})
            Next
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("OUTLOOK_CHAT_LIST_READ", ex.GetType().Name)
            Return Nothing
        End Try
        Return info.ToArray()
    End Function

    Friend Function SameLists(target As ReplyTarget, selectionOnly As System.Boolean, previous As MailChatLayout.ListInfo()) As System.Boolean
        If previous Is Nothing Then Return False
        Dim live = ChatLists(target, selectionOnly)
        If live Is Nothing OrElse live.Length <> previous.Length Then Return False
        For i As System.Int32 = 0 To live.Length - 1
            If previous(i).Paragraph <> live(i).Paragraph OrElse previous(i).Type <> live(i).Type OrElse previous(i).Level <> live(i).Level Then Return False
        Next
        Return True
    End Function
End Class
