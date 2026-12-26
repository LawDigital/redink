' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: DirectoryBatchBudget.vb
' Purpose: Pack consecutive Analyze TXT records without altering their contents.
' Architecture: The adapters supply the actual prompt, framing and serialized rows.
' This run-local counter owns both limits. It retains no source or API template.
' =============================================================================
Option Strict On
Option Explicit On
Option Infer On

Friend NotInheritable Class DirectoryBatchBudget
    Private Const ReplyPerFile As System.Int64 = 512L
    Private Const FramingTokens As System.Int64 = 256L
    Private Const EndpointCharacters As System.Int64 = 32000L
    Private ReadOnly fileLimit As System.Int32
    Private ReadOnly context As System.Int32
    Private ReadOnly outputLimit As System.Int64
    Private ReadOnly budget As System.Int64
    Private ReadOnly fixedTokens As System.Int64
    Private ReadOnly copies As System.Int64
    Private ReadOnly envelopeLength As System.Int64
    Private ReadOnly separatorLength As System.Int64
    Private ReadOnly endpointBody As System.Boolean
    Private usedTokens As System.Int64
    Private usedChars As System.Int64
    Private files As System.Int32
    Private singleAttempts As System.Int32
    Private groups As System.Int32
    Private splitFiles As System.Int32

    Public Shared Function ParseContext(value As System.String) As System.Int32
        Dim raw = If(value, "").Trim()
        ' K and M are decimal token units. Exact token counts never undergo rounding.
        Dim factor As System.Int32 = 1
        If raw.EndsWith("k", System.StringComparison.OrdinalIgnoreCase) Then
            factor = 1000
        ElseIf raw.EndsWith("m", System.StringComparison.OrdinalIgnoreCase) Then
            factor = 1000000
        End If
        If factor > 1 Then raw = raw.Substring(0, raw.Length - 1).TrimEnd()
        If System.Text.RegularExpressions.Regex.IsMatch(raw, "^[0-9]{1,3}(?:['’ ][0-9]{3})+$") Then
            raw = raw.Replace("'", "").Replace("’", "").Replace(" ", "")
        End If
        Dim number As System.Int32
        If Not System.Int32.TryParse(raw, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, number) OrElse
            (factor > 1 AndAlso number = 0) OrElse number > System.Int32.MaxValue \ factor Then
            Throw New System.ArgumentException("Choose a context or enter whole tokens (e.g. 1048576, 128K or 1M). Use 0 for fixed batches.")
        End If
        Return number * factor
    End Function

    ' Estimate on UTF-8 bytes so that multibyte characters cost more than plain ASCII.
    ' This is a planning heuristic. The provider's tokenizer determines the actual usage.
    Private Shared Function Estimate(value As System.String) As System.Int64
        Return (CLng(System.Text.Encoding.UTF8.GetByteCount(If(value, ""))) + 1L) \ 2L
    End Function

    Private Shared Function Occurrences(template As System.String, marker As System.String) As System.Int64
        Return System.Text.RegularExpressions.Regex.Matches(template, System.Text.RegularExpressions.Regex.Escape(marker)).Count
    End Function

    Public Sub New(maxFiles As System.Int32, contextTokens As System.Int32, maxOutput As System.Int32,
                   systemPrompt As System.String, instruction As System.String, envelope As System.String,
                   commaSeparated As System.Boolean, apiTemplate As System.String, endpoint As System.String)
        If maxFiles < 1 Then Throw New System.ArgumentOutOfRangeException(NameOf(maxFiles))
        If contextTokens < 0 Then Throw New System.ArgumentOutOfRangeException(NameOf(contextTokens))
        fileLimit = maxFiles
        context = contextTokens

        Dim template = If(apiTemplate, "") & If(endpoint, "")
        copies = System.Math.Max(1L, Occurrences(template, "{promptuser}"))
        endpointBody = If(endpoint, "").Contains("{promptuser}")
        If If(endpoint, "").Contains("{promptsystem}") AndAlso systemPrompt.Length > EndpointCharacters Then
            Throw New System.ArgumentException("The system prompt exceeds the endpoint's 32000-character limit. Shorten the prompt or change the model connection.")
        End If
        envelopeLength = envelope.Length
        separatorLength = If(commaSeparated, 1L, 0L)
        budget = CLng(context) * 4L \ 5L
        outputLimit = System.Math.Max(0, maxOutput)
        fixedTokens = FramingTokens + Estimate(template) +
            Estimate(systemPrompt) * System.Math.Max(1L, Occurrences(template, "{promptsystem}")) +
            Estimate(instruction) * Occurrences(template, "{userinstruction}") + Estimate(envelope) * copies
    End Sub

    Private Function ReplyReserve(count As System.Int32) As System.Int64
        Dim needed = ReplyPerFile * count
        Return If(outputLimit > 0, System.Math.Min(outputLimit, needed), needed)
    End Function

    Public ReadOnly Property Adaptive As System.Boolean
        Get
            Return context > 0
        End Get
    End Property

    Public ReadOnly Property MeasuresSize As System.Boolean
        Get
            Return Adaptive OrElse endpointBody
        End Get
    End Property

    Public ReadOnly Property Full As System.Boolean
        Get
            Return files >= fileLimit OrElse Oversized OrElse EndpointOverflow OrElse
                (Adaptive AndAlso outputLimit > 0 AndAlso files >= System.Math.Max(1L, outputLimit \ ReplyPerFile))
        End Get
    End Property

    ' A refusal leaves the counters unchanged. Flush and retry the same record once.
    Public Function TryAdd(record As System.String) As System.Boolean
        If Full Then Return False
        If MeasuresSize Then
            Dim separator = If(files = 0, 0L, separatorLength)
            Dim chars = usedChars + separator + record.Length
            Dim tokens = usedTokens + (Estimate(record) + separator) * copies
            ' Accept a large first row intact and close its group immediately.
            If files > 0 AndAlso ((endpointBody AndAlso envelopeLength + chars > EndpointCharacters) OrElse
                (Adaptive AndAlso fixedTokens + tokens + ReplyReserve(files + 1) > budget)) Then Return False
            usedTokens = tokens
            usedChars = chars
        End If
        files += 1
        Return True
    End Function

    ' Check an optional single-file retry payload without mutating the current batch.
    Public Function FitsIndividual(record As System.String) As System.Boolean
        Return (Not endpointBody OrElse envelopeLength + record.Length <= EndpointCharacters) AndAlso
            (Not Adaptive OrElse fixedTokens + Estimate(record) * copies + ReplyReserve(1) <= budget)
    End Function

    Public ReadOnly Property Oversized As System.Boolean
        Get
            Return Adaptive AndAlso files = 1 AndAlso fixedTokens + usedTokens + ReplyReserve(1) > budget
        End Get
    End Property

    ' The URL placeholder has a real transport limit independent of the token estimate.
    Public ReadOnly Property EndpointOverflow As System.Boolean
        Get
            Return files > 0 AndAlso endpointBody AndAlso envelopeLength + usedChars > EndpointCharacters
        End Get
    End Property

    ' Enter only after a failed full-file attempt, including an impossible URL request.
    ' Count the real section envelope. Never omit a separator, CRLF or UTF-16 pair.
    Public Iterator Function Sections(source As System.String, encode As System.Func(Of System.String, System.String)) As System.Collections.Generic.IEnumerable(Of System.String)
        Dim available = If(Adaptive, (budget - fixedTokens - ReplyReserve(1)) \ copies, System.Int64.MaxValue)
        Dim ceiling = (CLng(source.Length) + 1L) \ 2L
        If Adaptive Then ceiling = System.Math.Min(ceiling, available * 2L)
        If endpointBody Then ceiling = System.Math.Min(ceiling, EndpointCharacters - envelopeLength)
        If source.Length < 2 OrElse ceiling < 1 Then Throw New System.IO.InvalidDataException("No room for sections. Check context, instructions and transport.")
        Dim offset As System.Int32 = 0
        While offset < source.Length
            Dim size = System.Math.Min(CInt(ceiling), source.Length - offset)
            Do While size > 0
                Dim boundary = offset + size
                If boundary < source.Length AndAlso (System.Char.IsHighSurrogate(source(boundary - 1)) OrElse
                   (source(boundary - 1) = ChrW(13) AndAlso source(boundary) = ChrW(10))) Then size -= 1
                If size <= 0 Then Exit Do
                Dim record = encode(source.Substring(offset, size))
                If (Not endpointBody OrElse envelopeLength + record.Length <= EndpointCharacters) AndAlso
                   (Not Adaptive OrElse Estimate(record) <= available) Then Exit Do
                size -= System.Math.Max(1, size \ 4)
            Loop
            If size <= 0 Then Throw New System.IO.InvalidDataException("Section cannot fit with its metadata. Check context and prompt.")
            If offset + size < source.Length Then
                For i As System.Int32 = size - 1 To size - size \ 5 Step -1
                    Dim ch = source(offset + i)
                    If System.Char.IsWhiteSpace(ch) AndAlso ch <> ChrW(13) Then
                        size = i + 1
                        Exit For
                    End If
                Next
            End If
            If offset = 0 Then splitFiles += 1
            Yield source.Substring(offset, size)
            offset += size
        End While
    End Function

    Friend Function ReportSummary(labels As System.Collections.Generic.Dictionary(Of System.String, System.String)) As System.String
        If Not MeasuresSize Then Return ""
        Dim heading = labels("maximum") & " " & labels("files") & " " & fileLimit.ToString()
        If Adaptive Then heading &= " · " & labels("context") & " " & context.ToString() & " · " & labels("budget") & " " & budget.ToString()
        Return heading & " · " & labels("batches") & " " & groups.ToString() & " · " &
            labels("overBudget") & " " & singleAttempts.ToString() & " · " & labels("split") & " " & splitFiles.ToString()
    End Function

    Public ReadOnly Property Summary As System.String
        Get
            If Not MeasuresSize Then Return ""
            Return $" · {groups} batches · {singleAttempts} full attempts over budget · {splitFiles} split"
        End Get
    End Property

    Public Sub Reset()
        If files > 0 Then
            groups += 1
            If Oversized OrElse EndpointOverflow Then singleAttempts += 1
        End If
        files = 0
        usedChars = 0
        usedTokens = 0
    End Sub

    Public ReadOnly Property Description As System.String
        Get
            If Not Adaptive Then Return fileLimit.ToString() & " files"
            Return $"Max {fileLimit} files · context {context} tokens · budget {budget} incl. prompt and reply"
        End Get
    End Property

    Public ReadOnly Property Diagnostic As System.String
        Get
            Return $"files={files} estimatedInput={fixedTokens + usedTokens} replyReserve={ReplyReserve(files)} budget={budget} oversized={Oversized} endpointOverflow={EndpointOverflow}"
        End Get
    End Property
End Class
